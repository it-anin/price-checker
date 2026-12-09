import { ENGINE_BRANCHES, ENGINE_STORES, decodeCsv, normalizeStockSku, parseEngineCsv, type EngineBranch } from './process-engine'

export type GrabRealSyncField =
  | 'name'
  | 'category'
  | 'license'
  | 'photo'
  | 'branch'
  | 'branchPrice'
  | 'dbPrice'

export interface GrabRealSyncFieldOptions {
  name: boolean
  category: boolean
  license: boolean
  photoFillEmpty: boolean
  photoOverwrite: boolean
  branch: boolean
  branchPrice: boolean
  dbPrice: boolean
}

export const DEFAULT_GRAB_REAL_SYNC_FIELD_OPTIONS: GrabRealSyncFieldOptions = {
  name: true,
  category: true,
  license: true,
  photoFillEmpty: true,
  photoOverwrite: false,
  branch: true,
  branchPrice: true,
  dbPrice: false,
}

export interface GrabRealParsedRow {
  rowNumber: number
  branch: EngineBranch
  storeId: string
  sku: string
  name: string
  price: number | null
  rawPrice: string
  category: string
  license: string
  photo: string
}

export interface GrabRealDuplicateGroup {
  key: string
  branch: EngineBranch
  sku: string
  rows: GrabRealParsedRow[]
  hasPriceDiff: boolean
  hasDataDiff: boolean
}

export interface GrabRealBranchFile {
  fileName: string
  encoding: string
  branch: EngineBranch
  storeId: string
  totalRows: number
  validRows: number
  skippedBlankSku: number
  blankSkuRowNumbers: number[]
  invalidPriceCount: number
  rowsBySku: Map<string, GrabRealParsedRow>
  duplicates: GrabRealDuplicateGroup[]
  /** All non-empty SKUs present in the file, including duplicates, so Full Sync never removes them. */
  presentSkus: Set<string>
}

export interface GrabRealMergedSku {
  sku: string
  name: string
  category: string
  license: string
  photo: string
  defaultPrice: number | null
  branches: EngineBranch[]
  branchPrices: Partial<Record<EngineBranch, number | null>>
  sourceRows: Partial<Record<EngineBranch, GrabRealParsedRow>>
  crossBranchConflicts: Array<{ field: 'name' | 'category' | 'license' | 'photo'; values: Partial<Record<EngineBranch, string>> }>
}

export interface GrabRealFieldDiff<T = string> {
  dbValue: T
  grabValue: T
}

export interface GrabRealBranchPriceDiff {
  branch: EngineBranch
  dbPrice: number | null
  grabPrice: number
}

export interface GrabRealDiffDetails {
  name?: GrabRealFieldDiff<string>
  category?: GrabRealFieldDiff<string>
  license?: GrabRealFieldDiff<string>
  photo?: GrabRealFieldDiff<string> & { isFillEmpty: boolean; isOverwrite: boolean }
  branch?: { dbBranches: string[]; missingBranches: EngineBranch[]; nextBranchValue: string }
  branchPrices: GrabRealBranchPriceDiff[]
  dbPrice?: { dbPrice: number | null; grabPrice: number }
}

export interface GrabRealPlanItem {
  sku: string
  status: 'new' | 'diff' | 'matched'
  merged: GrabRealMergedSku
  dbProduct: Record<string, unknown> | null
  diffs: GrabRealDiffDetails
  diffFields: GrabRealSyncField[]
  hasExistingPhoto: boolean
}

export interface GrabRealAbsentItem {
  sku: string
  name: string
  currentBranches: string[]
  currentPrice: number | null
}

export interface GrabRealSyncPlan {
  uploadedBranches: EngineBranch[]
  newItems: GrabRealPlanItem[]
  diffItems: GrabRealPlanItem[]
  matchedItems: GrabRealPlanItem[]
  duplicates: GrabRealDuplicateGroup[]
  absentByBranch: Partial<Record<EngineBranch, GrabRealAbsentItem[]>>
  fieldCounts: Record<GrabRealSyncField, number> & { photoFillEmpty: number; photoOverwrite: number }
}

export interface GrabRealInsertRow {
  'รหัสสินค้า (SKU NUMBER)': string
  '*ชื่อสินค้า (NAME)': string
  'ประเภทสินค้า': string
  '*เลขที่ใบอนุญาตโฆษณา': string
  '*ราคาสินค้า': number | null
  '*รูปภาพสินค้า': string
  'หมวดหมู่สินค้า (CATEGORIES)': string
  branch: string
  src_price?: number
  kkl_price?: number
  sss_price?: number
}

export interface GrabRealUpdateEntry {
  sku: string
  patch: Record<string, unknown>
}

export interface GrabRealRemoveBranchEntry {
  branch: EngineBranch
  skus: string[]
}

export interface GrabRealSyncChunkPayload {
  syncGrabRealCatalog: true
  inserts?: GrabRealInsertRow[]
  updates?: GrabRealUpdateEntry[]
  removeBranches?: GrabRealRemoveBranchEntry[]
}

export interface GrabRealMutationSummary {
  inserts: GrabRealInsertRow[]
  updates: GrabRealUpdateEntry[]
  removeBranches: GrabRealRemoveBranchEntry[]
  chunks: GrabRealSyncChunkPayload[]
  skippedNoSelectedFields: number
}

export type GrabRealPriceParser = (value: string) => number | null

const STORE_ID_TO_BRANCH = new Map<string, EngineBranch>(
  ENGINE_BRANCHES.flatMap(branch => [
    [ENGINE_STORES[branch].toUpperCase(), branch] as const,
    [branch.toUpperCase(), branch] as const,
  ]),
)

const headerKey = (value: string) => value.trim().toUpperCase().replace(/[\s_()\-.*]/g, '')
const NAME_HEADERS = new Set(['ITEMNAME', 'NAME', 'ชื่อสินค้า', 'PRODUCTNAME'])
const PRICE_HEADERS = new Set(['PRICE', 'ITEMPRICE', 'ราคาสินค้า', 'ราคา'])
const CATEGORY_HEADERS = new Set(['CATEGORYNAME', 'CATEGORY', 'หมวดหมู่สินค้า', 'หมวดหมู่'])
const SKU_HEADERS = new Set(['SKUNUMBER', 'SKU', 'ITEMCODE', 'รหัสสินค้า', 'รหัสสินค้าSKUNUMBER'])
const LICENSE_HEADERS = new Set(['DESCRIPTION', 'LICENSE', 'ทะเบียนสินค้า', 'เลขที่ใบอนุญาตโฆษณา'])
const PHOTO_HEADERS = new Set(['PHOTO1', 'PHOTO', 'IMAGE', 'รูปสินค้า', 'รูปภาพสินค้า'])
const STORE_HEADERS = new Set(['STOREID', 'STORE', 'BRANCH', 'สาขา'])

export function normalizeGrabRealName(value: unknown): string {
  return String(value ?? '')
    .replace(/\u00A0/g, ' ')
    .replace(/[\u200B-\u200D\uFEFF\r]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
}

export function normalizeGrabRealText(value: unknown): string {
  return String(value ?? '')
    .replace(/\u00A0/g, ' ')
    .replace(/[\u200B-\u200D\uFEFF\r]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
}

/** Keeps Col J registration text verbatim (including "➥ ทะเบียน..."), trimming only outer whitespace/invisible control chars. */
export function normalizeGrabRealVerbatim(value: unknown): string {
  return String(value ?? '')
    .replace(/[\u200B-\u200D\uFEFF\r]/g, '')
    .trim()
}

export function defaultGrabRealPriceParser(str: string): number | null {
  if (!str) return null
  const cleaned = String(str).replace(/[฿$€£¥\s]/g, '').replace(/,/g, '')
  if (!cleaned) return null
  const parsed = parseFloat(cleaned)
  return Number.isFinite(parsed) && parsed >= 0 ? parsed : null
}

function finiteNonNegativePrice(value: unknown, parsePrice: GrabRealPriceParser): number | null {
  if (value === null || value === undefined) return null
  if (typeof value === 'number') return Number.isFinite(value) && value >= 0 ? value : null
  const raw = String(value).trim()
  if (!raw) return null
  const parsed = parsePrice(raw)
  return parsed !== null && Number.isFinite(parsed) && parsed >= 0 ? parsed : null
}

export function pricesDifferInCents(left: number | null | undefined, right: number | null | undefined): boolean {
  if (left === null || left === undefined || right === null || right === undefined) return left !== right
  return Math.round(left * 100) !== Math.round(right * 100)
}

export function resolveGrabStoreBranch(rawStoreId: unknown): EngineBranch | null {
  const key = String(rawStoreId ?? '').trim().toUpperCase()
  return STORE_ID_TO_BRANCH.get(key) ?? null
}

export function parseDbBranches(branchValue: unknown): string[] {
  if (!branchValue) return []
  const seen = new Set<string>()
  const result: string[] = []
  for (const token of String(branchValue).split(',')) {
    const normalized = token.trim().toLowerCase()
    if (normalized && !seen.has(normalized)) {
      seen.add(normalized)
      result.push(normalized)
    }
  }
  return result.sort()
}

function isStockTemplateHeader(rows: string[][]): boolean {
  return rows.slice(0, 5).some(row =>
    headerKey(row[3] ?? '') === 'ITEMCODE' &&
    headerKey(row[4] ?? '') === 'CURRENTSTOCK' &&
    headerKey(row[5] ?? '') === 'MAXSTOCK',
  )
}

function isPromaxxReport(rows: string[][]): boolean {
  return rows.slice(0, 5).some(row => {
    const cells = row.map(cell => cell.trim().toUpperCase())
    return cells.includes('CF_ITEMID') || cells[6] === 'CF_QUANTITY'
  })
}

function validateGrabRealHeader(rows: string[][]): void {
  const header = rows[0] ?? []
  const missing: string[] = []
  if (!NAME_HEADERS.has(headerKey(header[1] ?? ''))) missing.push('B (*ItemName / ชื่อสินค้า)')
  if (!PRICE_HEADERS.has(headerKey(header[2] ?? ''))) missing.push('C (*Price / ราคาสินค้า)')
  if (!CATEGORY_HEADERS.has(headerKey(header[3] ?? ''))) missing.push('D (*CategoryName / หมวดหมู่)')
  if (!SKU_HEADERS.has(headerKey(header[8] ?? ''))) missing.push('I (SKUNumber / SKU)')
  if (!LICENSE_HEADERS.has(headerKey(header[9] ?? ''))) missing.push('J (Description / ทะเบียนสินค้า)')
  if (!PHOTO_HEADERS.has(headerKey(header[10] ?? ''))) missing.push('K (Photo1 / รูปสินค้า)')
  if (!STORE_HEADERS.has(headerKey(header[18] ?? ''))) missing.push('S (StoreID / สาขา)')
  if (missing.length) {
    throw new Error(`หัวคอลัมน์ไฟล์ GRAB จริงไม่ตรงรูปแบบที่กำหนด — ตรวจไม่พบคอลัมน์: ${missing.join(', ')}`)
  }
}

export function parseGrabRealCsv(
  fileName: string,
  input: string | ArrayBuffer,
  parsePrice: GrabRealPriceParser = defaultGrabRealPriceParser,
): GrabRealBranchFile {
  const decoded = typeof input === 'string'
    ? { text: input.replace(/^\uFEFF/, ''), encoding: 'UTF-8' }
    : decodeCsv(input)

  const { rows } = parseEngineCsv(decoded.text)
  if (isStockTemplateHeader(rows)) {
    throw new Error('ไฟล์นี้เป็น Template สต็อก GRAB (A–P) ไม่ใช่ไฟล์เมนู GRAB จริง กรุณาเลือกไฟล์เมนู GRAB ที่มีคอลัมน์ B/C/D/I/J/K/S')
  }
  if (isPromaxxReport(rows)) {
    throw new Error('ไฟล์นี้เป็นรายงาน Promaxx ไม่ใช่ไฟล์เมนู GRAB จริง กรุณาเลือกไฟล์เมนู GRAB ที่มีคอลัมน์ B/C/D/I/J/K/S')
  }
  if (rows.length < 3) {
    throw new Error('ไฟล์เมนู GRAB จริงต้องมีอย่างน้อย 3 แถว (หัวคอลัมน์ 2 แถว และข้อมูลสินค้าตั้งแต่แถวที่ 3)')
  }

  validateGrabRealHeader(rows)

  let detectedBranch: EngineBranch | null = null
  let detectedStoreId = ''
  let totalRows = 0
  let skippedBlankSku = 0
  let invalidPriceCount = 0
  const blankSkuRowNumbers: number[] = []
  const grouped = new Map<string, GrabRealParsedRow[]>()
  const presentSkus = new Set<string>()

  for (let index = 2; index < rows.length; index++) {
    const row = rows[index]
    if (!row || row.every(cell => !cell.trim())) continue
    totalRows++

    const rowNumber = index + 1
    const rawStoreId = String(row[18] ?? '').trim()
    const rowBranch = resolveGrabStoreBranch(rawStoreId)
    if (!rowBranch) {
      throw new Error(`แถวที่ ${rowNumber}: ไม่พบหรือไม่อาจระบุสาขาจากคอลัมน์ S (StoreID="${rawStoreId || 'ว่าง'}") — รองรับเฉพาะ SRC (${ENGINE_STORES.src}), SSS (${ENGINE_STORES.sss}), KKL (${ENGINE_STORES.kkl})`)
    }
    if (detectedBranch && detectedBranch !== rowBranch) {
      throw new Error(`ไฟล์มี StoreID หลายสาขาปนกัน (พบทั้ง ${detectedBranch.toUpperCase()} และ ${rowBranch.toUpperCase()} ที่แถวที่ ${rowNumber}) กรุณาแยกไฟล์ทีละสาขา`)
    }
    detectedBranch = rowBranch
    if (!detectedStoreId) detectedStoreId = rawStoreId

    const sku = normalizeStockSku(row[8])
    if (!sku) {
      skippedBlankSku++
      blankSkuRowNumbers.push(rowNumber)
      continue
    }

    const rawPrice = String(row[2] ?? '').trim()
    const price = finiteNonNegativePrice(rawPrice, parsePrice)
    if (price === null) invalidPriceCount++

    const parsedRow: GrabRealParsedRow = {
      rowNumber,
      branch: rowBranch,
      storeId: rawStoreId,
      sku,
      name: normalizeGrabRealName(row[1]),
      price,
      rawPrice,
      category: normalizeGrabRealText(row[3]),
      license: normalizeGrabRealVerbatim(row[9]),
      photo: normalizeGrabRealVerbatim(row[10]),
    }

    presentSkus.add(sku)
    const bucket = grouped.get(sku)
    if (bucket) bucket.push(parsedRow)
    else grouped.set(sku, [parsedRow])
  }

  if (!detectedBranch || totalRows === 0) {
    throw new Error('ไม่พบรายการสินค้าในไฟล์ (ข้อมูลสินค้าต้องเริ่มตั้งแต่แถวที่ 3)')
  }

  const rowsBySku = new Map<string, GrabRealParsedRow>()
  const duplicates: GrabRealDuplicateGroup[] = []

  for (const [sku, list] of grouped) {
    if (list.length === 1) {
      rowsBySku.set(sku, list[0])
      continue
    }
    const priceCents = new Set(list.map(item => item.price === null ? 'null' : String(Math.round(item.price * 100))))
    const signatures = new Set(list.map(item => `${item.name}\u0001${item.category}\u0001${item.license}\u0001${item.photo}\u0001${item.price ?? 'null'}`))
    duplicates.push({
      key: `${detectedBranch}:${sku}`,
      branch: detectedBranch,
      sku,
      rows: list,
      hasPriceDiff: priceCents.size > 1,
      hasDataDiff: signatures.size > 1,
    })
  }

  duplicates.sort((a, b) => Number(b.hasPriceDiff) - Number(a.hasPriceDiff) || a.sku.localeCompare(b.sku, 'en', { numeric: true }))

  return {
    fileName,
    encoding: decoded.encoding,
    branch: detectedBranch,
    storeId: detectedStoreId,
    totalRows,
    validRows: rowsBySku.size + duplicates.reduce((sum, group) => sum + group.rows.length, 0),
    skippedBlankSku,
    blankSkuRowNumbers,
    invalidPriceCount,
    rowsBySku,
    duplicates,
    presentSkus,
  }
}

export function buildGrabRealSyncPlan(
  branchFiles: Partial<Record<EngineBranch, GrabRealBranchFile>>,
  dbProducts: Record<string, unknown>[],
  duplicateChoices: Record<string, number | 'skip'> = {},
  parsePrice: GrabRealPriceParser = defaultGrabRealPriceParser,
): GrabRealSyncPlan {
  const uploadedBranches = ENGINE_BRANCHES.filter(branch => Boolean(branchFiles[branch]))
  const dbBySku = new Map<string, Record<string, unknown>>()
  for (const product of dbProducts) {
    const sku = normalizeStockSku(product['รหัสสินค้า (SKU NUMBER)'])
    if (sku && !dbBySku.has(sku)) dbBySku.set(sku, product)
  }

  const allDuplicates: GrabRealDuplicateGroup[] = []
  const mergedBySku = new Map<string, GrabRealMergedSku>()

  for (const branch of uploadedBranches) {
    const file = branchFiles[branch]!
    allDuplicates.push(...file.duplicates)

    const effectiveRows: GrabRealParsedRow[] = [...file.rowsBySku.values()]
    for (const dup of file.duplicates) {
      const choice = duplicateChoices[dup.key]
      if (typeof choice === 'number') {
        const picked = dup.rows.find(row => row.rowNumber === choice)
        if (picked) effectiveRows.push(picked)
      }
    }

    for (const row of effectiveRows) {
      let merged = mergedBySku.get(row.sku)
      if (!merged) {
        merged = {
          sku: row.sku,
          name: row.name,
          category: row.category,
          license: row.license,
          photo: row.photo,
          defaultPrice: row.price,
          branches: [branch],
          branchPrices: { [branch]: row.price },
          sourceRows: { [branch]: row },
          crossBranchConflicts: [],
        }
        mergedBySku.set(row.sku, merged)
      } else {
        if (!merged.branches.includes(branch)) merged.branches.push(branch)
        merged.branchPrices[branch] = row.price
        merged.sourceRows[branch] = row
        if (!merged.name && row.name) merged.name = row.name
        if (!merged.category && row.category) merged.category = row.category
        if (!merged.license && row.license) merged.license = row.license
        if (!merged.photo && row.photo) merged.photo = row.photo
        if (merged.defaultPrice === null && row.price !== null) merged.defaultPrice = row.price
      }
    }
  }

  // Record cross-branch metadata conflicts when multiple branch files carry different values for the same SKU.
  for (const merged of mergedBySku.values()) {
    if (merged.branches.length < 2) continue
    const metaFields: Array<'name' | 'category' | 'license' | 'photo'> = ['name', 'category', 'license', 'photo']
    for (const field of metaFields) {
      const values: Partial<Record<EngineBranch, string>> = {}
      const uniqueNonEmpty = new Set<string>()
      for (const branch of merged.branches) {
        const val = merged.sourceRows[branch]?.[field] ?? ''
        values[branch] = val
        if (val) uniqueNonEmpty.add(val)
      }
      if (uniqueNonEmpty.size > 1) {
        merged.crossBranchConflicts.push({ field, values })
      }
    }
  }

  const newItems: GrabRealPlanItem[] = []
  const diffItems: GrabRealPlanItem[] = []
  const matchedItems: GrabRealPlanItem[] = []
  const fieldCounts: GrabRealSyncPlan['fieldCounts'] = {
    name: 0,
    category: 0,
    license: 0,
    photo: 0,
    branch: 0,
    branchPrice: 0,
    dbPrice: 0,
    photoFillEmpty: 0,
    photoOverwrite: 0,
  }

  const sortedSkus = [...mergedBySku.keys()].sort((a, b) => a.localeCompare(b, 'en', { numeric: true }))
  for (const sku of sortedSkus) {
    const merged = mergedBySku.get(sku)!
    const dbProduct = dbBySku.get(sku) ?? null

    if (!dbProduct) {
      newItems.push({
        sku,
        status: 'new',
        merged,
        dbProduct: null,
        diffs: { branchPrices: [] },
        diffFields: [],
        hasExistingPhoto: false,
      })
      continue
    }

    const dbName = normalizeGrabRealName(dbProduct['*ชื่อสินค้า (NAME)'])
    const dbCategory = normalizeGrabRealText(dbProduct['หมวดหมู่สินค้า (CATEGORIES)'])
    const dbLicense = normalizeGrabRealVerbatim(dbProduct['*เลขที่ใบอนุญาตโฆษณา'])
    const dbPhoto = normalizeGrabRealVerbatim(dbProduct['*รูปภาพสินค้า'])
    const dbBranches = parseDbBranches(dbProduct.branch)
    const dbBasePrice = finiteNonNegativePrice(dbProduct['*ราคาสินค้า'], parsePrice)

    const diffs: GrabRealDiffDetails = { branchPrices: [] }
    const diffFields: GrabRealSyncField[] = []

    if (merged.name && merged.name !== dbName) {
      diffs.name = { dbValue: dbName, grabValue: merged.name }
      diffFields.push('name')
      fieldCounts.name++
    }
    if (merged.category && merged.category !== dbCategory) {
      diffs.category = { dbValue: dbCategory, grabValue: merged.category }
      diffFields.push('category')
      fieldCounts.category++
    }
    if (merged.license && merged.license !== dbLicense) {
      diffs.license = { dbValue: dbLicense, grabValue: merged.license }
      diffFields.push('license')
      fieldCounts.license++
    }
    if (merged.photo && merged.photo !== dbPhoto) {
      const isFillEmpty = dbPhoto === ''
      const isOverwrite = dbPhoto !== ''
      diffs.photo = { dbValue: dbPhoto, grabValue: merged.photo, isFillEmpty, isOverwrite }
      diffFields.push('photo')
      fieldCounts.photo++
      if (isFillEmpty) fieldCounts.photoFillEmpty++
      if (isOverwrite) fieldCounts.photoOverwrite++
    }

    const missingBranches = merged.branches.filter(branch => !dbBranches.includes(branch))
    if (missingBranches.length > 0) {
      const nextBranches = [...new Set([...dbBranches, ...missingBranches])].sort()
      diffs.branch = { dbBranches, missingBranches, nextBranchValue: nextBranches.join(',') }
      diffFields.push('branch')
      fieldCounts.branch++
    }

    for (const branch of merged.branches) {
      const grabPrice = merged.branchPrices[branch]
      if (grabPrice === null || grabPrice === undefined) continue
      const dbBranchPrice = finiteNonNegativePrice(dbProduct[`${branch}_price`], parsePrice)
      if (pricesDifferInCents(dbBranchPrice, grabPrice)) {
        diffs.branchPrices.push({ branch, dbPrice: dbBranchPrice, grabPrice })
      }
    }
    if (diffs.branchPrices.length > 0) {
      diffFields.push('branchPrice')
      fieldCounts.branchPrice++
    }

    if (merged.defaultPrice !== null && pricesDifferInCents(dbBasePrice, merged.defaultPrice)) {
      diffs.dbPrice = { dbPrice: dbBasePrice, grabPrice: merged.defaultPrice }
      diffFields.push('dbPrice')
      fieldCounts.dbPrice++
    }

    const item: GrabRealPlanItem = {
      sku,
      status: diffFields.length > 0 ? 'diff' : 'matched',
      merged,
      dbProduct,
      diffs,
      diffFields,
      hasExistingPhoto: dbPhoto !== '',
    }

    if (item.status === 'diff') diffItems.push(item)
    else matchedItems.push(item)
  }

  const absentByBranch: Partial<Record<EngineBranch, GrabRealAbsentItem[]>> = {}
  for (const branch of uploadedBranches) {
    const file = branchFiles[branch]!
    const absent: GrabRealAbsentItem[] = []
    for (const [sku, product] of dbBySku) {
      const dbBranches = parseDbBranches(product.branch)
      if (!dbBranches.includes(branch)) continue
      if (file.presentSkus.has(sku)) continue
      absent.push({
        sku,
        name: normalizeGrabRealName(product['*ชื่อสินค้า (NAME)']),
        currentBranches: dbBranches,
        currentPrice: finiteNonNegativePrice(product[`${branch}_price`], parsePrice),
      })
    }
    absent.sort((a, b) => a.sku.localeCompare(b.sku, 'en', { numeric: true }))
    absentByBranch[branch] = absent
  }

  return {
    uploadedBranches,
    newItems,
    diffItems,
    matchedItems,
    duplicates: allDuplicates,
    absentByBranch,
    fieldCounts,
  }
}

export function buildPatchForDiffItem(
  item: GrabRealPlanItem,
  fields: GrabRealSyncFieldOptions,
): Record<string, unknown> {
  const patch: Record<string, unknown> = {}
  if (fields.name && item.diffs.name) patch['*ชื่อสินค้า (NAME)'] = item.diffs.name.grabValue
  if (fields.category && item.diffs.category) patch['หมวดหมู่สินค้า (CATEGORIES)'] = item.diffs.category.grabValue
  if (fields.license && item.diffs.license) patch['*เลขที่ใบอนุญาตโฆษณา'] = item.diffs.license.grabValue
  if (item.diffs.photo) {
    if (item.diffs.photo.isFillEmpty && fields.photoFillEmpty) patch['*รูปภาพสินค้า'] = item.diffs.photo.grabValue
    else if (item.diffs.photo.isOverwrite && fields.photoOverwrite) patch['*รูปภาพสินค้า'] = item.diffs.photo.grabValue
  }
  if (fields.branch && item.diffs.branch) patch.branch = item.diffs.branch.nextBranchValue
  if (fields.branchPrice && item.diffs.branchPrices.length) {
    for (const bp of item.diffs.branchPrices) {
      patch[`${bp.branch}_price`] = bp.grabPrice
    }
  }
  if (fields.dbPrice && item.diffs.dbPrice) patch['*ราคาสินค้า'] = item.diffs.dbPrice.grabPrice
  return patch
}

export function buildGrabRealSyncMutations(
  plan: GrabRealSyncPlan,
  options: {
    selectedNewSkus: ReadonlySet<string>
    selectedDiffSkus: ReadonlySet<string>
    fields: GrabRealSyncFieldOptions
    fullBranchSync: boolean
    chunkSize?: number
  },
): GrabRealMutationSummary {
  const chunkSize = Math.max(1, Math.min(300, options.chunkSize ?? 300))
  const inserts: GrabRealInsertRow[] = []
  const updates: GrabRealUpdateEntry[] = []
  let skippedNoSelectedFields = 0

  for (const item of plan.newItems) {
    if (!options.selectedNewSkus.has(item.sku)) continue
    const row: GrabRealInsertRow = {
      'รหัสสินค้า (SKU NUMBER)': item.sku,
      '*ชื่อสินค้า (NAME)': item.merged.name,
      'ประเภทสินค้า': '',
      '*เลขที่ใบอนุญาตโฆษณา': item.merged.license,
      '*ราคาสินค้า': item.merged.defaultPrice,
      '*รูปภาพสินค้า': item.merged.photo,
      'หมวดหมู่สินค้า (CATEGORIES)': item.merged.category,
      branch: [...item.merged.branches].sort().join(','),
    }
    for (const branch of item.merged.branches) {
      const price = item.merged.branchPrices[branch]
      if (price !== null && price !== undefined) {
        row[`${branch}_price`] = price
      }
    }
    inserts.push(row)
  }

  for (const item of plan.diffItems) {
    if (!options.selectedDiffSkus.has(item.sku)) continue
    const patch = buildPatchForDiffItem(item, options.fields)
    if (Object.keys(patch).length === 0) {
      skippedNoSelectedFields++
      continue
    }
    updates.push({ sku: item.sku, patch })
  }

  const removeBranches: GrabRealRemoveBranchEntry[] = []
  if (options.fullBranchSync) {
    for (const branch of plan.uploadedBranches) {
      const absent = plan.absentByBranch[branch] ?? []
      if (absent.length > 0) {
        removeBranches.push({ branch, skus: absent.map(item => item.sku) })
      }
    }
  }

  const chunks: GrabRealSyncChunkPayload[] = []
  for (let i = 0; i < inserts.length; i += chunkSize) {
    chunks.push({ syncGrabRealCatalog: true, inserts: inserts.slice(i, i + chunkSize) })
  }
  for (let i = 0; i < updates.length; i += chunkSize) {
    chunks.push({ syncGrabRealCatalog: true, updates: updates.slice(i, i + chunkSize) })
  }
  for (const entry of removeBranches) {
    for (let i = 0; i < entry.skus.length; i += chunkSize) {
      chunks.push({
        syncGrabRealCatalog: true,
        removeBranches: [{ branch: entry.branch, skus: entry.skus.slice(i, i + chunkSize) }],
      })
    }
  }

  return { inserts, updates, removeBranches, chunks, skippedNoSelectedFields }
}
