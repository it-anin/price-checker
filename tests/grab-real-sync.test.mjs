import { test } from 'node:test'
import assert from 'node:assert/strict'
import fs from 'node:fs'
import path from 'node:path'
import { createRequire } from 'node:module'
import { fileURLToPath } from 'node:url'
import ts from 'typescript'

const requireDependency = createRequire(import.meta.url)
const rootDir = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')

function loadTsModule(relativePath, mocks = {}) {
  const fullPath = path.join(rootDir, relativePath)
  const source = fs.readFileSync(fullPath, 'utf8')
  const transpiled = ts.transpileModule(source, {
    compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 },
  }).outputText
  const mod = { exports: {} }
  const customRequire = specifier => {
    if (specifier in mocks) return mocks[specifier]
    if (specifier.startsWith('.')) {
      const resolved = path.resolve(path.dirname(fullPath), specifier)
      const tsFile = fs.existsSync(`${resolved}.ts`) ? `${resolved}.ts` : resolved
      if (tsFile.endsWith('.ts')) return loadTsModule(path.relative(rootDir, tsFile), mocks)
    }
    return requireDependency(specifier)
  }
  new Function('require', 'exports', 'module', transpiled)(customRequire, mod.exports, mod)
  return mod.exports
}

const syncMod = loadTsModule('lib/grab-real-sync.ts')

const HEADER_ROW = [
  '*ItemID', '*ItemName', '*Price', '*CategoryName', '*GrabCategoryName',
  'AvailabilitySchedule', '*AvailableStatus', 'BarcodeNumber', 'SKUNumber',
  'Description', 'Photo1', 'Photo2', 'Photo3', 'Photo4',
  'NoOfUnitsPerItem', 'SizeOf1Unit', 'ItemSizeVariesSlightly', 'OptionGroup1', 'StoreID',
]
const NOTE_ROW = HEADER_ROW.map((_, i) => `note-${i}`)

function csvCell(value) {
  const s = String(value ?? '')
  return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s
}

function makeGrabCsv(dataRows, options = {}) {
  const header = options.header ?? HEADER_ROW
  const rows = [header, NOTE_ROW, ...dataRows]
  const body = rows.map(row => row.map(csvCell).join(',')).join('\r\n')
  return (options.bom ? '\uFEFF' : '') + body
}

function grabRow({
  id = 'THITE001',
  name = 'สินค้าตัวอย่าง',
  price = '100',
  category = 'ยาสามัญประจำบ้าน',
  status = 'UNAVAILABLE_PERMANENTLY',
  sku = '001234',
  license = '➥ ทะเบียน64-1-3-2-0000115',
  photo = 'https://huawei-food-cms.grab.com/item/1.jpg',
  storeId = '3-C3JVCCKYNU23TA',
} = {}) {
  return [
    id, name, price, category, 'หมวด Grab', 'All opening hours', status, '', sku,
    license, photo, '', '', '', '1', '1 per pack', '', '', storeId,
  ]
}

test('parseGrabRealCsv parses BOM, StoreID auto-detection, leading-zero SKU, zero price, verbatim Col J, inch marks, and ignores Col G', () => {
  const csv = makeGrabCsv([
    grabRow({ name: 'ผ้าพันแผล 2" x 5 ม.', price: '0', sku: '001234', status: 'UNAVAILABLE_PERMANENTLY', license: '➥ ทะเบียน64-1-3-2-0000115', storeId: '3-C3JVCCKYNU23TA' }),
    grabRow({ name: '  Betadine   Gargle  ', price: '238.50', sku: '200047', status: 'AVAILABLE', license: '➥ ทะเบียน1A 50/60 ฆท.208/2561', storeId: '3-C3JVCCKYNU23TA' }),
    grabRow({ name: 'รายการไม่มี SKU', price: '50', sku: '', status: 'AVAILABLE', storeId: '3-C3JVCCKYNU23TA' }),
  ], { bom: true })

  // Preserve unquoted inch mark by writing raw CSV without quoting that cell
  const rawWithInch = csv.replace('"ผ้าพันแผล 2"" x 5 ม."', 'ผ้าพันแผล 2" x 5 ม.')
  const parsed = syncMod.parseGrabRealCsv('src_menu.csv', rawWithInch)

  assert.equal(parsed.branch, 'src')
  assert.equal(parsed.storeId, '3-C3JVCCKYNU23TA')
  assert.equal(parsed.totalRows, 3)
  assert.equal(parsed.skippedBlankSku, 1)
  assert.deepEqual(parsed.blankSkuRowNumbers, [5])
  assert.equal(parsed.duplicates.length, 0)

  const r1 = parsed.rowsBySku.get('001234')
  assert.ok(r1)
  assert.equal(r1.sku, '001234')
  assert.equal(r1.name, 'ผ้าพันแผล 2" x 5 ม.')
  assert.equal(r1.price, 0)
  assert.equal(r1.license, '➥ ทะเบียน64-1-3-2-0000115')

  const r2 = parsed.rowsBySku.get('200047')
  assert.ok(r2)
  assert.equal(r2.name, 'Betadine Gargle')
  assert.equal(r2.price, 238.5)
  assert.equal(r2.license, '➥ ทะเบียน1A 50/60 ฆท.208/2561')

  // SSS and KKL StoreIDs
  const sss = syncMod.parseGrabRealCsv('sss.csv', makeGrabCsv([grabRow({ sku: '100', storeId: '3-C7MKLKLYL8LYAJ' })]))
  assert.equal(sss.branch, 'sss')
  const kkl = syncMod.parseGrabRealCsv('kkl.csv', makeGrabCsv([grabRow({ sku: '100', storeId: '3-C7AAJUMCGAE3RE' })]))
  assert.equal(kkl.branch, 'kkl')
})

test('parseGrabRealCsv rejects stock templates, Promaxx reports, missing headers, unknown StoreID, and mixed StoreIDs', () => {
  const stockTemplate = 'StoreID,StoreName,ITEMNAME,ITEMCODE,CURRENTSTOCK,MAXSTOCK,G,H,I,J,K,L,M,N,O,ITEMSTATUS\r\n3-C3JVCCKYNU23TA,SRC,A,001,1,1,,,,,,,,,,AVAILABLE'
  assert.throws(() => syncMod.parseGrabRealCsv('GRAB_SRC.CSV', stockTemplate), /Template สต็อก/)

  const promaxxReport = 'A,CF_ITEMID,C,D,E,F,CF_QUANTITY\r\n1,001,x,1,5,0,10'
  assert.throws(() => syncMod.parseGrabRealCsv('R05.105.csv', promaxxReport), /Promaxx/)

  const unknownStore = makeGrabCsv([grabRow({ storeId: 'UNKNOWN-999' })])
  assert.throws(() => syncMod.parseGrabRealCsv('bad.csv', unknownStore), /StoreID="UNKNOWN-999"/)

  const mixedStores = makeGrabCsv([
    grabRow({ sku: '100', storeId: '3-C3JVCCKYNU23TA' }),
    grabRow({ sku: '200', storeId: '3-C7MKLKLYL8LYAJ' }),
  ])
  assert.throws(() => syncMod.parseGrabRealCsv('mixed.csv', mixedStores), /หลายสาขาปนกัน/)
})

test('duplicate SKUs are isolated, skipped by default, protected from Full Sync removal, and can be resolved by choosing a row', () => {
  const csv = makeGrabCsv([
    grabRow({ sku: '700409', name: 'Nasic Cleanse', price: '334', storeId: '3-C3JVCCKYNU23TA' }),
    grabRow({ sku: '700409', name: 'Nasic Cleanse', price: '390', storeId: '3-C3JVCCKYNU23TA' }),
    grabRow({ sku: '800021', name: 'Certainty', price: '616', storeId: '3-C3JVCCKYNU23TA' }),
  ])
  const srcFile = syncMod.parseGrabRealCsv('src.csv', csv)
  assert.equal(srcFile.duplicates.length, 1)
  assert.equal(srcFile.duplicates[0].sku, '700409')
  assert.equal(srcFile.duplicates[0].hasPriceDiff, true)
  assert.equal(srcFile.rowsBySku.has('700409'), false)
  assert.equal(srcFile.presentSkus.has('700409'), true)

  const dbProducts = [
    { 'รหัสสินค้า (SKU NUMBER)': '700409', '*ชื่อสินค้า (NAME)': 'Nasic Cleanse', 'หมวดหมู่สินค้า (CATEGORIES)': 'ยาสามัญประจำบ้าน', '*ราคาสินค้า': 334, src_price: 334, branch: 'src', '*เลขที่ใบอนุญาตโฆษณา': '➥ ทะเบียน64-1-3-2-0000115', '*รูปภาพสินค้า': 'https://huawei-food-cms.grab.com/item/1.jpg' },
    { 'รหัสสินค้า (SKU NUMBER)': '999999', '*ชื่อสินค้า (NAME)': 'Absent item', branch: 'src,kkl', src_price: 50, kkl_price: 50 },
  ]

  // Default (skip duplicate): 700409 is neither in diff/matched NOR in absentByBranch
  const planDefault = syncMod.buildGrabRealSyncPlan({ src: srcFile }, dbProducts, {})
  assert.equal(planDefault.newItems.map(i => i.sku).join(','), '800021')
  assert.equal(planDefault.diffItems.length, 0)
  assert.equal(planDefault.matchedItems.length, 0)
  assert.deepEqual(planDefault.absentByBranch.src.map(a => a.sku), ['999999'])

  // User picks row #4 (price 390) for duplicate 700409
  const planResolved = syncMod.buildGrabRealSyncPlan({ src: srcFile }, dbProducts, { 'src:700409': 4 })
  assert.equal(planResolved.diffItems.length, 1)
  assert.equal(planResolved.diffItems[0].sku, '700409')
  assert.equal(planResolved.diffItems[0].diffs.branchPrices[0].grabPrice, 390)
})

test('buildGrabRealSyncPlan and buildGrabRealSyncMutations preserve existing DB photos & DB prices across branches, filling only empty DB fields', () => {
  const srcFile = syncMod.parseGrabRealCsv('src.csv', makeGrabCsv([
    grabRow({ sku: '001', name: 'New Zero Price', price: '0', category: 'ยา', license: '➥ ทะเบียน001', photo: 'https://huawei-food-cms.grab.com/001.jpg', storeId: '3-C3JVCCKYNU23TA' }),
    grabRow({ sku: '002', name: 'Existing Drive Photo', price: '150', category: 'ยา', license: '', photo: 'https://huawei-food-cms.grab.com/src-002.jpg', storeId: '3-C3JVCCKYNU23TA' }),
    grabRow({ sku: '003', name: 'Existing Empty Photo & DB Price', price: '200', category: 'วิตามิน', license: '➥ ทะเบียน003', photo: 'https://huawei-food-cms.grab.com/003.jpg', storeId: '3-C3JVCCKYNU23TA' }),
    grabRow({ sku: '004', name: 'Already Synced Branch Differs From DB Price & Photo', price: '150', category: 'ยา', license: '➥ ทะเบียน004', photo: 'https://huawei-food-cms.grab.com/src-004.jpg', storeId: '3-C3JVCCKYNU23TA' }),
  ]))
  const kklFile = syncMod.parseGrabRealCsv('kkl.csv', makeGrabCsv([
    grabRow({ sku: '001', name: 'New Zero Price', price: '10', category: 'ยา', license: '➥ ทะเบียน001', photo: 'https://huawei-food-cms.grab.com/001.jpg', storeId: '3-C7AAJUMCGAE3RE' }),
    grabRow({ sku: '002', name: 'Existing Drive Photo KKL', price: '160', category: 'ยา', license: '', photo: 'https://huawei-food-cms.grab.com/kkl-002.jpg', storeId: '3-C7AAJUMCGAE3RE' }),
    grabRow({ sku: '004', name: 'Already Synced Branch Differs From DB Price & Photo', price: '165', category: 'ยา', license: '➥ ทะเบียน004', photo: 'https://huawei-food-cms.grab.com/kkl-004.jpg', storeId: '3-C7AAJUMCGAE3RE' }),
  ]))

  const dbProducts = [
    {
      'รหัสสินค้า (SKU NUMBER)': '002',
      '*ชื่อสินค้า (NAME)': 'Existing Drive Photo',
      'หมวดหมู่สินค้า (CATEGORIES)': 'ยา',
      '*ราคาสินค้า': 120,
      '*เลขที่ใบอนุญาตโฆษณา': '1A 50/60',
      '*รูปภาพสินค้า': 'https://drive.google.com/file/d/abc123/view?usp=sharing',
      branch: 'sss',
      sss_price: 120,
      promaxx_price: 115,
    },
    {
      'รหัสสินค้า (SKU NUMBER)': '003',
      '*ชื่อสินค้า (NAME)': 'Existing Empty Photo & DB Price',
      'หมวดหมู่สินค้า (CATEGORIES)': 'ยา',
      '*ราคาสินค้า': null,
      '*เลขที่ใบอนุญาตโฆษณา': '',
      '*รูปภาพสินค้า': '',
      branch: 'src',
      src_price: 200,
    },
    {
      // Branch prices already match SRC (150) & KKL (165), while shared *ราคาสินค้า (99) & Google Drive photo differ -> MUST be matched (zero cross-branch ping-pong!)
      'รหัสสินค้า (SKU NUMBER)': '004',
      '*ชื่อสินค้า (NAME)': 'Already Synced Branch Differs From DB Price & Photo',
      'หมวดหมู่สินค้า (CATEGORIES)': 'ยา',
      '*ราคาสินค้า': 99,
      '*เลขที่ใบอนุญาตโฆษณา': '➥ ทะเบียน004',
      '*รูปภาพสินค้า': 'https://drive.google.com/file/d/existingDrive004/view?usp=sharing',
      branch: 'kkl,src',
      src_price: 150,
      kkl_price: 165,
    },
  ]

  const plan = syncMod.buildGrabRealSyncPlan({ src: srcFile, kkl: kklFile }, dbProducts)
  assert.equal(plan.newItems.length, 1)
  assert.equal(plan.diffItems.length, 2)
  assert.equal(plan.matchedItems.length, 1)
  assert.equal(plan.matchedItems[0].sku, '004')
  assert.equal(plan.fieldCounts.photo, 1)
  assert.equal(plan.fieldCounts.dbPrice, 1)

  const diff002 = plan.diffItems.find(item => item.sku === '002')
  // Empty Col J must NOT wipe existing DB license; existing Drive photo and existing DB price are NEVER flagged as diffs
  assert.equal(diff002.diffs.license, undefined)
  assert.equal(diff002.diffs.photo, undefined)
  assert.equal(diff002.diffs.dbPrice, undefined)
  assert.equal(diff002.diffs.branch.nextBranchValue, 'kkl,src,sss')
  // Cross-branch conflict records name difference only (not per-branch Grab photo URLs)
  assert.deepEqual(diff002.merged.crossBranchConflicts.map(c => c.field), ['name'])

  const diff003 = plan.diffItems.find(item => item.sku === '003')
  assert.equal(diff003.diffs.photo.grabValue, 'https://huawei-food-cms.grab.com/003.jpg')
  assert.equal(diff003.diffs.dbPrice.grabPrice, 200)
  assert.equal(diff003.diffs.license.grabValue, '➥ ทะเบียน003')

  const defaultMutations = syncMod.buildGrabRealSyncMutations(plan, {
    selectedNewSkus: new Set(['001']),
    selectedDiffSkus: new Set(['002', '003']),
    fields: syncMod.DEFAULT_GRAB_REAL_SYNC_FIELD_OPTIONS,
    fullBranchSync: false,
  })

  // New SKU 001 gets both *ราคาสินค้า (0) and branch prices (src_price=0, kkl_price=10)
  assert.equal(defaultMutations.inserts.length, 1)
  assert.equal(defaultMutations.inserts[0]['รหัสสินค้า (SKU NUMBER)'], '001')
  assert.equal(defaultMutations.inserts[0]['*ราคาสินค้า'], 0)
  assert.equal(defaultMutations.inserts[0].src_price, 0)
  assert.equal(defaultMutations.inserts[0].kkl_price, 10)
  assert.equal(defaultMutations.inserts[0].branch, 'kkl,src')

  // Existing 002: updates branch & per-branch prices only, never touches existing Drive photo or existing DB price
  const patch002 = defaultMutations.updates.find(u => u.sku === '002').patch
  assert.equal(patch002['*รูปภาพสินค้า'], undefined)
  assert.equal(patch002['*ราคาสินค้า'], undefined)
  assert.equal(patch002.branch, 'kkl,src,sss')
  assert.equal(patch002.src_price, 150)
  assert.equal(patch002.kkl_price, 160)

  // Existing 003: fills empty photo and empty DB price, updates category and license
  const patch003 = defaultMutations.updates.find(u => u.sku === '003').patch
  assert.equal(patch003['*รูปภาพสินค้า'], 'https://huawei-food-cms.grab.com/003.jpg')
  assert.equal(patch003['*ราคาสินค้า'], 200)
  assert.equal(patch003['หมวดหมู่สินค้า (CATEGORIES)'], 'วิตามิน')
  assert.equal(patch003['*เลขที่ใบอนุญาตโฆษณา'], '➥ ทะเบียน003')

  // Uploading KKL separately after SRC sync never causes ping-pong on SKU 004
  const kklOnlyAfterSync = syncMod.buildGrabRealSyncPlan({ kkl: kklFile }, dbProducts)
  assert.equal(kklOnlyAfterSync.matchedItems.some(i => i.sku === '004'), true)
  assert.equal(kklOnlyAfterSync.diffItems.some(i => i.sku === '004'), false)
  assert.equal(kklOnlyAfterSync.fieldCounts.dbPrice, 0)
  assert.equal(kklOnlyAfterSync.fieldCounts.photo, 0)
})

function loadProductsApi(initialRows, options = {}) {
  const skuColumn = 'รหัสสินค้า (SKU NUMBER)'
  const state = {
    products: new Map(initialRows.map(row => [row[skuColumn], { ...row }])),
    active: 0,
    maxActive: 0,
    rangeCalls: [],
  }
  const supabase = {
    from(table) {
      assert.equal(table, 'products')
      let mode = 'select'
      let payload = null
      let eqSku = null
      let inSkus = null
      let sheetFilter = null
      const chain = {
        select() { return chain },
        insert(row) { mode = 'insert'; payload = row; return chain },
        update(patch) { mode = 'update'; payload = patch; return chain },
        eq(col, val) {
          if (col === `"${skuColumn}"`) eqSku = val
          else if (col === '"หมวดหมู่สินค้า (CATEGORIES)"') sheetFilter = val
          return chain
        },
        in(col, values) {
          assert.equal(col, `"${skuColumn}"`)
          inSkus = values
          if (mode === 'select') {
            return Promise.resolve({
              data: values.flatMap(v => state.products.has(v) ? [{ ...state.products.get(v) }] : []),
              error: null,
            })
          }
          return chain
        },
        order() { return chain },
        async range(from, to) {
          state.rangeCalls.push([from, to])
          let rows = [...state.products.values()]
          if (sheetFilter) rows = rows.filter(r => r['หมวดหมู่สินค้า (CATEGORIES)'] === sheetFilter)
          if (inSkus) rows = rows.filter(r => inSkus.includes(r[skuColumn]))
          return { data: rows.slice(from, to + 1).map(r => ({ ...r })), error: null }
        },
        async maybeSingle() {
          state.active++
          state.maxActive = Math.max(state.maxActive, state.active)
          try {
            await new Promise(resolve => setImmediate(resolve))
            if (mode === 'insert') {
              const skuVal = payload[skuColumn]
              if (skuVal === options.failInsertSku) return { data: null, error: { message: 'duplicate key' } }
              if (state.products.has(skuVal)) return { data: null, error: { code: '23505', message: 'duplicate key' } }
              state.products.set(skuVal, { ...payload })
              return { data: { [skuColumn]: skuVal }, error: null }
            }
            if (mode === 'update') {
              if (eqSku === options.failUpdateSku) return { data: null, error: { message: 'db error' } }
              if (!state.products.has(eqSku) || eqSku === options.zeroRowSku) return { data: null, error: null }
              Object.assign(state.products.get(eqSku), payload)
              return { data: { [skuColumn]: eqSku }, error: null }
            }
            return { data: null, error: null }
          } finally {
            state.active--
          }
        },
      }
      return chain
    },
  }

  const route = loadTsModule('app/api/products/route.ts', {
    '../../../lib/supabase': { supabase },
    'next/server': { NextResponse: { json: (body, opts = {}) => ({ body, status: opts.status ?? 200 }) } },
  })
  return { route, state }
}

test('GET /api/products and GET /api/stats paginate beyond 1,000 rows', async () => {
  const rows = Array.from({ length: 2250 }, (_, index) => ({
    'รหัสสินค้า (SKU NUMBER)': String(index + 1).padStart(6, '0'),
    '*ชื่อสินค้า (NAME)': `สินค้า ${index + 1}`,
    'หมวดหมู่สินค้า (CATEGORIES)': index < 1200 ? 'ยาสามัญประจำบ้าน' : 'เครื่องสำอาง',
    branch: 'src',
    src_price: 100,
    '*ราคาสินค้า': 100,
  }))
  const { route, state } = loadProductsApi(rows)
  const res = await route.GET({ url: 'https://app.test/api/products' })
  assert.equal(res.body.success, true)
  assert.equal(res.body.products.length, 2250)
  assert.deepEqual(state.rangeCalls, [[0, 999], [1000, 1999], [2000, 2999]])

  // Stats pagination
  const statsRangeCalls = []
  const statsSupabase = {
    from() {
      let cols = ''
      let r = null
      const chain = {
        select(c) { cols = c; return chain },
        eq() { return chain },
        not() { return chain },
        order() { return chain },
        range(from, to) { r = [from, to]; statsRangeCalls.push(r); return chain },
        limit() { return chain },
        then(resolve, reject) {
          if (cols.includes('new_promaxx_updated_at')) return Promise.resolve({ data: [], error: null }).then(resolve, reject)
          return Promise.resolve({ data: rows.slice(r[0], r[1] + 1), error: null }).then(resolve, reject)
        },
      }
      return chain
    },
  }
  const statsRoute = loadTsModule('app/api/stats/route.ts', {
    '../../../lib/supabase': { supabase: statsSupabase },
    'next/server': { NextResponse: { json: (body, opts = {}) => ({ body, status: opts.status ?? 200 }) } },
  })
  const statsRes = await statsRoute.GET({ url: 'https://app.test/api/stats' })
  assert.equal(statsRes.body.success, true)
  assert.equal(statsRes.body.totalProducts, 2250)
  assert.deepEqual(statsRangeCalls, [[0, 999], [1000, 1999], [2000, 2999]])
  assert.equal(statsRes.body.sheets.find(s => s.name === 'ยาสามัญประจำบ้าน').count, 1200)
  assert.equal(statsRes.body.sheets.find(s => s.name === 'เครื่องสำอาง').count, 1050)
})

test('POST /api/products syncGrabRealCatalog enforces allowlist, concurrency <= 10, zero-row failures, and safe branch removal', async () => {
  const initial = [
    { 'รหัสสินค้า (SKU NUMBER)': '001', '*ชื่อสินค้า (NAME)': 'Old', branch: 'kkl', kkl_price: 80, promaxx_price: 75, new_promaxx_price: 90, '*ราคาสินค้า': 80 },
    { 'รหัสสินค้า (SKU NUMBER)': '002', '*ชื่อสินค้า (NAME)': 'Absent Multi', branch: 'kkl,src', kkl_price: 50, src_price: 55, promaxx_price: 50 },
    { 'รหัสสินค้า (SKU NUMBER)': '003', '*ชื่อสินค้า (NAME)': 'Absent Only Src', branch: 'src', src_price: 40 },
  ]
  const { route, state } = loadProductsApi(initial, { zeroRowSku: '999' })

  // Disallowed field in patch is rejected with 400
  const badField = await route.POST({
    json: async () => ({ syncGrabRealCatalog: true, updates: [{ sku: '001', patch: { promaxx_price: 1 } }] }),
  })
  assert.equal(badField.status, 400)
  assert.equal(badField.body.success, false)

  // Valid insert + update + removeBranches preserves promaxx_price, new_promaxx_price, and other branches
  const ok = await route.POST({
    json: async () => ({
      syncGrabRealCatalog: true,
      inserts: [{ 'รหัสสินค้า (SKU NUMBER)': '0009', '*ชื่อสินค้า (NAME)': 'New', 'ประเภทสินค้า': '', '*เลขที่ใบอนุญาตโฆษณา': '➥ ทะเบียน9', '*ราคาสินค้า': 0, '*รูปภาพสินค้า': 'https://huawei-food-cms.grab.com/9.jpg', 'หมวดหมู่สินค้า (CATEGORIES)': 'ยา', branch: 'src', src_price: 0 }],
      updates: [{ sku: '001', patch: { '*ชื่อสินค้า (NAME)': 'Updated', branch: 'kkl,src', src_price: 85 } }],
      removeBranches: [{ branch: 'src', skus: ['002', '003'] }],
    }),
  })
  assert.equal(ok.status, 200)
  assert.deepEqual(ok.body, { success: true, inserted: 1, updated: 1, removedBranchCount: 2 })
  assert.ok(state.maxActive <= 10)
  assert.equal(state.products.get('0009').src_price, 0)
  assert.equal(state.products.get('0009')['*ราคาสินค้า'], 0)
  assert.equal(state.products.get('001').promaxx_price, 75)
  assert.equal(state.products.get('001').new_promaxx_price, 90)
  assert.equal(state.products.get('001').kkl_price, 80)
  assert.equal(state.products.get('001').src_price, 85)
  assert.equal(state.products.get('002').branch, 'kkl')
  assert.equal(state.products.get('002').src_price, null)
  assert.equal(state.products.get('002').kkl_price, 50)
  assert.equal(state.products.get('003').branch, null)
  assert.equal(state.products.get('003').src_price, null)

  // Zero-row update fails with 503
  const missing = await route.POST({
    json: async () => ({
      syncGrabRealCatalog: true,
      updates: [{ sku: '999', patch: { src_price: 10 } }],
    }),
  })
  assert.equal(missing.status, 503)
  assert.equal(missing.body.success, false)
  assert.equal(missing.body.failed[0].sku, '999')
})

test('real uploaded SRC CSV sample parses cleanly when present locally', () => {
  const samplePath = '/home/antigravity/upload/749c825e-497a-40ba-bca2-4644f82a1c8f/3-C3JVCCKYNU23TA_20261207_9aebd83daffe42bcaa4ddac207b57ac5.csv'
  if (!fs.existsSync(samplePath)) return
  const buf = fs.readFileSync(samplePath)
  const arrayBuffer = buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength)
  const parsed = syncMod.parseGrabRealCsv(path.basename(samplePath), arrayBuffer)

  assert.equal(parsed.branch, 'src')
  assert.equal(parsed.storeId, '3-C3JVCCKYNU23TA')
  assert.equal(parsed.totalRows, 1196)
  assert.equal(parsed.presentSkus.size, 1191)
  assert.equal(parsed.skippedBlankSku, 0)
  assert.equal(parsed.invalidPriceCount, 0)
  assert.equal(parsed.duplicates.length, 5)
  assert.deepEqual(parsed.duplicates.map(d => d.sku).sort(), ['200374', '400211', '400278', '700409', '700416'])
  assert.equal(parsed.rowsBySku.get('800021').license, '➥ ทะเบียน\n64-1-3-2-0000115')
})
