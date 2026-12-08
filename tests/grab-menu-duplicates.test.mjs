import { test } from 'node:test'
import assert from 'node:assert/strict'
import fs from 'node:fs'
import { createRequire } from 'node:module'
import ts from 'typescript'

const requireDependency = createRequire(import.meta.url)

function loadTsModule(relativePath, mocks = {}) {
  const url = new URL(relativePath, import.meta.url)
  const source = fs.readFileSync(url, 'utf8')
  const { outputText } = ts.transpileModule(source, {
    compilerOptions: { target: ts.ScriptTarget.ES2020, module: ts.ModuleKind.CommonJS },
  })
  const mod = { exports: {} }
  const customRequire = id => (id in mocks ? mocks[id] : requireDependency(id))
  new Function('exports', 'require', 'module', outputText)(mod.exports, customRequire, mod)
  return mod.exports
}

const engine = loadTsModule('../lib/process-engine.ts')
const pendingSku = loadTsModule('../lib/pending-sku.ts', { './process-engine': engine })
const duplicates = loadTsModule('../lib/grab-menu-duplicates.ts', { './process-engine': engine, './pending-sku': pendingSku })

function menuCsv(dataLines, header = [
  'Category,Item Name,Price,D,E,F,G,H,SKU',
  'Instructions,ชื่อสินค้า,ราคา,,,,,,รหัส SKU',
]) {
  return [...header, ...dataLines].join('\r\n')
}

test('clean GRAB Menu CSV reports zero duplicates and counts rows, unique SKUs, and unique names', () => {
  const csv = menuCsv([
    'ยา,พาราเซตามอล 500 มก.,25,d,e,f,g,h,000101',
    'ยา,ทิฟฟี่ แผง 4 เม็ด,15,d,e,f,g,h,000102',
    'ยา,น้ำเกลือ 100 มล.,0,d,e,f,g,h,101',
  ])
  const report = duplicates.analyzeGrabMenuDuplicates('grab_src.csv', csv)
  assert.equal(report.fileName, 'grab_src.csv')
  assert.equal(report.totalRows, 3)
  assert.equal(report.uniqueSkuCount, 3)
  assert.equal(report.uniqueNameCount, 3)
  assert.equal(report.duplicateGroupCount, 0)
  assert.equal(report.duplicateRowCount, 0)
  assert.deepEqual(report.groups, [])
})

test('detects duplicate SKU (col I) while preserving leading zeroes and catching case-insensitive matches', () => {
  const csv = menuCsv([
    'ยา,พารา รุ่นเก่า,25,d,e,f,g,h,000123',
    'ยา,พารา แยก SKU ไม่มีเลขนำหน้า,25,d,e,f,g,h,123',
    'ยา,พารา รุ่นใหม่,30,d,e,f,g,h,000123',
    'ยา,ยาหม่อง สูตร 1,45,d,e,f,g,h,ab-09',
    'ยา,ยาหม่อง สูตร 2,45,d,e,f,g,h,AB-09',
  ])
  const report = duplicates.analyzeGrabMenuDuplicates('src.csv', csv)
  assert.equal(report.totalRows, 5)
  assert.equal(report.duplicateGroupCount, 2)
  assert.equal(report.skuDuplicateGroupCount, 2)
  assert.equal(report.nameDuplicateGroupCount, 0)
  assert.equal(report.priceDiffGroupCount, 1)

  // Price-differing group sorts first
  const [first, second] = report.groups
  assert.equal(first.kind, 'sku')
  assert.equal(first.hasSkuDup, true)
  assert.equal(first.hasNameDup, false)
  assert.equal(first.hasPriceDiff, true)
  assert.deepEqual(first.duplicateSkus, ['000123'])
  assert.deepEqual(first.rows.map(r => r.rowNumber), [3, 5])
  assert.deepEqual(first.rows.map(r => r.price), [25, 30])

  assert.equal(second.kind, 'sku')
  assert.equal(second.hasPriceDiff, false)
  assert.deepEqual(second.rows.map(r => r.sku), ['ab-09', 'AB-09'])
  assert.deepEqual(second.rows.map(r => r.rowNumber), [6, 7])
})

test('detects duplicate product name (col B) across different or blank SKUs with whitespace/case normalization', () => {
  const csv = menuCsv([
    'ยา,Tiffy  4 Tabs,15,d,e,f,g,h,001',
    'ยา,tiffy 4 tabs,15,d,e,f,g,h,002',
    'ยา,แอลกอฮอล์\u00A070%  60 มล.,35,d,e,f,g,h,',
    'ยา,แอลกอฮอล์ 70% 60 มล.,35,d,e,f,g,h,003',
  ])
  const report = duplicates.analyzeGrabMenuDuplicates('kkl.csv', csv)
  assert.equal(report.duplicateGroupCount, 2)
  assert.equal(report.skuDuplicateGroupCount, 0)
  assert.equal(report.nameDuplicateGroupCount, 2)
  assert.ok(report.groups.every(g => g.kind === 'name' && g.hasNameDup && !g.hasSkuDup))
  const alcohol = report.groups.find(g => g.duplicateNames.includes('แอลกอฮอล์ 70% 60 มล.'))
  assert.ok(alcohol)
  assert.deepEqual(alcohol.rows.map(r => r.sku), ['', '003'])
})

test('merges rows matching both SKU and name into one group without double-counting, including chained overlaps', () => {
  const csv = menuCsv([
    'ยา,ยาแก้ไอ 60 มล.,50,d,e,f,g,h,0099',
    'ยา,ยาแก้ไอ 60 มล.,50,d,e,f,g,h,0099',
    'ยา,Item X,20,d,e,f,g,h,SKU-A',
    'ยา,Item Y,20,d,e,f,g,h,SKU-A',
    'ยา,Item Y,25,d,e,f,g,h,SKU-B',
  ])
  const report = duplicates.analyzeGrabMenuDuplicates('sss.csv', csv)
  assert.equal(report.duplicateGroupCount, 2)
  assert.equal(report.bothDuplicateGroupCount, 2)
  assert.equal(report.skuDuplicateGroupCount, 2)
  assert.equal(report.nameDuplicateGroupCount, 2)
  assert.equal(report.duplicateRowCount, 5)

  const chained = report.groups.find(g => g.rows.length === 3)
  assert.ok(chained)
  assert.equal(chained.kind, 'both')
  assert.equal(chained.hasPriceDiff, true)
  assert.deepEqual(chained.duplicateSkus, ['SKU-A'])
  assert.deepEqual(chained.duplicateNames, ['Item Y'])
  assert.deepEqual(chained.rows.map(r => [r.skuDuplicate, r.nameDuplicate]), [
    [true, false],
    [true, true],
    [false, true],
  ])
})

test('preserves valid zero prices, compares rounded cents, and retains duplicate rows with blank prices', () => {
  const csv = menuCsv([
    'ยา,ของแถม A,0,d,e,f,g,h,FREE-1',
    'ยา,ของแถม A,0.00,d,e,f,g,h,FREE-1',
    'ยา,สินค้า B,0,d,e,f,g,h,ZERO-DIFF',
    'ยา,สินค้า B,12,d,e,f,g,h,ZERO-DIFF',
    'ยา,สินค้า C,45.004,d,e,f,g,h,CENT-EQ',
    'ยา,สินค้า C,45.00,d,e,f,g,h,CENT-EQ',
    'ยา,สินค้า D,,d,e,f,g,h,BLANK-P',
    'ยา,สินค้า D,"1,250.50",d,e,f,g,h,BLANK-P',
  ])
  const report = duplicates.analyzeGrabMenuDuplicates('src.csv', csv)
  assert.equal(report.duplicateGroupCount, 4)

  const freeGroup = report.groups.find(g => g.duplicateSkus.includes('FREE-1'))
  assert.equal(freeGroup.hasPriceDiff, false)
  assert.deepEqual(freeGroup.rows.map(r => r.price), [0, 0])

  const zeroDiff = report.groups.find(g => g.duplicateSkus.includes('ZERO-DIFF'))
  assert.equal(zeroDiff.hasPriceDiff, true)
  assert.equal(zeroDiff.minPrice, 0)
  assert.equal(zeroDiff.maxPrice, 12)

  const centEq = report.groups.find(g => g.duplicateSkus.includes('CENT-EQ'))
  assert.equal(centEq.hasPriceDiff, false)

  const blankP = report.groups.find(g => g.duplicateSkus.includes('BLANK-P'))
  assert.equal(blankP.rows.length, 2)
  assert.deepEqual(blankP.rows.map(r => r.price), [null, 1250.5])
  assert.equal(blankP.hasPriceDiff, false)
})

test('handles UTF-8 BOM, TIS-620 bytes, semicolons, quoted multiline names, inch marks, and blank rows', () => {
  const bomAndQuotes = '\uFEFF' + [
    'Cat;Item Name;Price;D;E;F;G;H;SKU',
    'desc;name;price;;;;;;sku',
    'ยา;Gauze 3" x 4";40;d;e;f;g;h;G-01',
    '',
    'ยา;"Gauze 3"" x 4""";45;d;e;f;g;h;G-01',
    'ยา;"ยาแก้แพ้,\nแผง 10 เม็ด";30;d;e;f;g;h;A-01',
    'ยา;"ยาแก้แพ้, แผง 10 เม็ด";30;d;e;f,g;h;A-02',
  ].join('\r\n')
  const report = duplicates.analyzeGrabMenuDuplicates('semi.csv', bomAndQuotes)
  assert.equal(report.duplicateGroupCount, 2)
  const gauze = report.groups.find(g => g.duplicateSkus.includes('G-01'))
  assert.ok(gauze)
  assert.equal(gauze.kind, 'both')
  assert.deepEqual(gauze.rows.map(r => r.rowNumber), [3, 5])

  // TIS-620 / Windows-874 Thai bytes (0xC2 0xD2 = 'ยา')
  const tisBytes = Buffer.concat([
    Buffer.from('Cat,Name,Price,D,E,F,G,H,SKU\r\ndesc,name,price,,,,,,sku\r\nC,'),
    Buffer.from([0xc2, 0xd2]),
    Buffer.from(',20,d,e,f,g,h,T-01\r\nC,'),
    Buffer.from([0xc2, 0xd2]),
    Buffer.from(',20,d,e,f,g,h,T-02\r\n'),
  ])
  const tisReport = duplicates.analyzeGrabMenuDuplicates(
    'tis.csv',
    tisBytes.buffer.slice(tisBytes.byteOffset, tisBytes.byteOffset + tisBytes.byteLength),
  )
  assert.equal(tisReport.encoding, 'TIS-620')
  assert.equal(tisReport.duplicateGroupCount, 1)
  assert.deepEqual(tisReport.groups[0].duplicateNames, ['ยา'])
})

test('rejects stock templates, Promaxx reports, narrow/short CSVs, and invalid quotes', () => {
  const stockTemplate = [
    'STOREID,ITEMID,ITEMNAME,ITEMCODE,CURRENTSTOCK,MAXSTOCK,RESTOCKLOCALTIME,RESTOCKFREQ,ISMONDAYRESTOCK,ISTUESDAYRESTOCK,ISWEDNESDAYRESTOCK,ISTHURSDAYRESTOCK,ISFRIDAYRESTOCK,ISSATURDAYRESTOCK,ISSUNDAYRESTOCK,ITEMSTATUS',
    '3-C3JVCCKYNU23TA,IT-1,ยา,001,5,5,,,,,,,,,,in stock',
    '3-C3JVCCKYNU23TA,IT-2,ยา,001,5,5,,,,,,,,,,in stock',
  ].join('\r\n')
  assert.throws(() => duplicates.analyzeGrabMenuDuplicates('GRAB_SRC.CSV', stockTemplate), /Template สต็อก/)

  const r05105 = 'CF_ITEMS_ORDINARY,CF_ITEMID,CF_ITEMNAME,CF_BASEMULTIPLE,CF_UNITNAME,CF_LEVELNO,CF_ITEMPRICELEVEL_PRICE\n1,001,ยา,1,แผง,0,100\n2,001,ยา,1,แผง,0,100'
  assert.throws(() => duplicates.analyzeGrabMenuDuplicates('R05105.csv', r05105), /Promaxx/)

  const r01102 = 'A,B,C,D,CF_ITEMID_OLD,F,CF_QUANTITY,H,I\n1,2,3,4,001,6,10,8,9\n1,2,3,4,001,6,10,8,9'
  assert.throws(() => duplicates.analyzeGrabMenuDuplicates('src.csv', r01102), /Promaxx/)

  assert.throws(() => duplicates.analyzeGrabMenuDuplicates('short.csv', 'A,B,C,D,E,F,G,H,I\n1,2,3,4,5,6,7,8,9'), /อย่างน้อย 3 แถว/)
  assert.throws(() => duplicates.analyzeGrabMenuDuplicates('narrow.csv', 'A,B,C\n1,2,3\n4,5,6'), /GRAB Menu/)
  assert.throws(() => duplicates.analyzeGrabMenuDuplicates('badquote.csv', menuCsv(['"unterminated,ชื่อ,10,d,e,f,g,h,001'])), /เครื่องหมายคำพูด/)
})

test('filterGrabMenuDuplicateGroups filters by type, priceDiff, and search query (SKU, name, row)', () => {
  const csv = menuCsv([
    'ยา,พารา A,25,d,e,f,g,h,00100',
    'ยา,พารา B,30,d,e,f,g,h,00100',
    'ยา,วิตามินซี,99,d,e,f,g,h,00201',
    'ยา,วิตามินซี,99,d,e,f,g,h,00202',
    'ยา,เกลือแร่,12,d,e,f,g,h,00300',
    'ยา,เกลือแร่,12,d,e,f,g,h,00300',
  ])
  const report = duplicates.analyzeGrabMenuDuplicates('src.csv', csv)
  assert.equal(duplicates.filterGrabMenuDuplicateGroups(report.groups, 'all', '').length, 3)
  assert.equal(duplicates.filterGrabMenuDuplicateGroups(report.groups, 'sku', '').length, 2)
  assert.equal(duplicates.filterGrabMenuDuplicateGroups(report.groups, 'name', '').length, 2)
  assert.equal(duplicates.filterGrabMenuDuplicateGroups(report.groups, 'priceDiff', '').length, 1)
  assert.equal(duplicates.filterGrabMenuDuplicateGroups(report.groups, 'all', '00202').length, 1)
  assert.equal(duplicates.filterGrabMenuDuplicateGroups(report.groups, 'all', 'เกลือแร่').length, 1)
  assert.equal(duplicates.filterGrabMenuDuplicateGroups(report.groups, 'all', '6').length, 1)
})

test('getGrabDuplicateRowPendingStatus classifies manual, auto, both, unsaved auto, closed, missing, and no-sku per branch', () => {
  const entries = pendingSku.normalizePendingEntries([
    { sku: '000100', name: 'Manual Only', branches: ['SRC'], manualBranches: ['SRC'], autoPriceBranches: [] },
    { sku: '000200', name: 'Auto Only', branches: ['SRC', 'KKL'], manualBranches: [], autoPriceBranches: ['SRC', 'KKL'] },
    { sku: '000300', name: 'Both Origins', branches: ['SRC'], manualBranches: ['SRC'], autoPriceBranches: ['SRC'] },
    { sku: '000400', name: 'Legacy Manual', branches: ['SSS'] },
    {
      sku: '000500',
      name: 'Closed SRC',
      branches: [],
      manualBranches: [],
      autoPriceBranches: [],
      resolvedPrices: { src: { grabCents: 2500, promaxxCents: 2500, formulaCents: 2500 } },
    },
    { sku: 'ab-09', name: 'Mixed Case', branches: ['KKL'] },
  ])
  const index = duplicates.indexPendingEntriesBySku(entries)

  assert.deepEqual(duplicates.getGrabDuplicateRowPendingStatus('', 'src', index, true), { state: 'no-sku' })
  assert.deepEqual(duplicates.getGrabDuplicateRowPendingStatus('   ', 'src', index, true), { state: 'no-sku' })
  assert.deepEqual(duplicates.getGrabDuplicateRowPendingStatus('000100', 'src', index, true), { state: 'pending', origin: 'manual', unsavedAuto: false })
  assert.deepEqual(duplicates.getGrabDuplicateRowPendingStatus('000100', 'kkl', index, true), { state: 'missing' })
  assert.deepEqual(duplicates.getGrabDuplicateRowPendingStatus('100', 'src', index, true), { state: 'missing' })
  assert.deepEqual(duplicates.getGrabDuplicateRowPendingStatus('000200', 'src', index, true), { state: 'pending', origin: 'auto', unsavedAuto: false })
  assert.deepEqual(duplicates.getGrabDuplicateRowPendingStatus('000200', 'src', index, false), { state: 'pending', origin: 'auto', unsavedAuto: true })
  assert.deepEqual(duplicates.getGrabDuplicateRowPendingStatus('000300', 'src', index, false), { state: 'pending', origin: 'both', unsavedAuto: false })
  assert.deepEqual(duplicates.getGrabDuplicateRowPendingStatus('000400', 'sss', index, true), { state: 'pending', origin: 'manual', unsavedAuto: false })
  assert.deepEqual(duplicates.getGrabDuplicateRowPendingStatus('000500', 'src', index, true), { state: 'missing' })
  assert.deepEqual(duplicates.getGrabDuplicateRowPendingStatus('AB-09', 'kkl', index, true), { state: 'pending', origin: 'manual', unsavedAuto: false })
})

test('filterGrabMenuDuplicateGroupsByPending and collectMissingPendingSkus handle mixed groups, repeated SKUs, and blank SKUs', () => {
  const csv = menuCsv([
    // Group 1: duplicate SKU 000123 (both rows missing in SRC)
    'ยา,พาราเซตามอล 500 มก.,25,d,e,f,g,h,000123',
    'ยา,พาราเซตามอล 500 มก.,30,d,e,f,g,h,000123',
    // Group 2: duplicate name with 2 different SKUs (000789 already PENDING in SRC, 000790 missing in SRC)
    'เวชภัณฑ์,แอลกอฮอล์ 70% 60 มล.,35,d,e,f,g,h,000789',
    'เวชภัณฑ์,แอลกอฮอล์ 70% 60 มล.,35,d,e,f,g,h,000790',
    // Group 3: duplicate SKU 000999 (already PENDING in SRC)
    'ของแถม,ชุดทดสอบฟรี,0,d,e,f,g,h,000999',
    'ของแถม,ชุดทดสอบฟรี,0,d,e,f,g,h,000999',
    // Group 4: duplicate name with blank SKU on both rows (cannot be added to PENDING)
    'อื่นๆ,สินค้าไม่มีรหัส,10,d,e,f,g,h,',
    'อื่นๆ,สินค้าไม่มีรหัส,10,d,e,f,g,h,',
  ])
  const report = duplicates.analyzeGrabMenuDuplicates('src.csv', csv)
  const index = duplicates.indexPendingEntriesBySku(pendingSku.normalizePendingEntries([
    { sku: '000789', name: 'Alcohol', branches: ['SRC'], manualBranches: ['SRC'], autoPriceBranches: [] },
    { sku: '000999', name: 'Free', branches: ['SRC'], manualBranches: [], autoPriceBranches: ['SRC'] },
  ]))

  assert.equal(duplicates.filterGrabMenuDuplicateGroupsByPending(report.groups, 'all', 'src', index).length, 4)
  // Groups 1 & 2 have at least one missing SKU; Group 3 is all pending; Group 4 has only no-sku rows
  assert.equal(duplicates.filterGrabMenuDuplicateGroupsByPending(report.groups, 'missing', 'src', index).length, 2)
  // Groups 2 & 3 have at least one pending SKU
  assert.equal(duplicates.filterGrabMenuDuplicateGroupsByPending(report.groups, 'pending', 'src', index).length, 2)
  // In KKL, 000123, 000789, 000790, and 000999 are all missing (Groups 1, 2, 3)
  assert.equal(duplicates.filterGrabMenuDuplicateGroupsByPending(report.groups, 'missing', 'kkl', index).length, 3)

  const missingSrc = duplicates.collectMissingPendingSkus(report.groups, 'src', index)
  assert.deepEqual(missingSrc.skus, ['000123', '000790'])
  assert.equal(missingSrc.names.get('000123'), 'พาราเซตามอล 500 มก.')
  assert.equal(missingSrc.names.get('000790'), 'แอลกอฮอล์ 70% 60 มล.')
  assert.equal(missingSrc.names.has('000789'), false)
  assert.equal(missingSrc.names.has('000999'), false)
})

test('price-checking UI exposes GRAB duplicate check only in the Price Checking view with PENDING Add and no Excel export', () => {
  const page = fs.readFileSync(new URL('../app/page.tsx', import.meta.url), 'utf8')
  assert.match(page, /openGrabDuplicateModal/)
  assert.match(page, /handleAddDuplicateSkusToPending/)
  assert.match(page, /ตรวจสินค้าซ้ำ GRAB/)
  const toolGroupsBlock = page.slice(page.indexOf('const toolGroups'), page.indexOf('const normalizeToolText'))
  assert.ok(toolGroupsBlock.length > 0)
  assert.doesNotMatch(toolGroupsBlock, /openGrabDuplicateModal|ตรวจสินค้าซ้ำ/)
  const catalogBlock = page.slice(page.indexOf('{catalogOpen &&'), page.indexOf('{!catalogOpen &&'))
  assert.ok(catalogBlock.length > 0)
  assert.doesNotMatch(catalogBlock, /openGrabDuplicateModal|ตรวจสินค้าซ้ำ/)
  const modalSection = page.slice(page.indexOf('{showGrabDuplicateModal &&'))
  assert.match(modalSection, /สถานะ PENDING/)
  assert.match(modalSection, /Add ทั้งหมดที่ยังไม่ PENDING/)
  assert.doesNotMatch(modalSection, /XLSX|writeFile|Export/)
})
