import { decodeCsv, normalizeStockSku, parseEngineCsv } from './process-engine'
import { pendingManualBranches, type PendingBranch, type PendingSkuEntry } from './pending-sku'

export const GRAB_DUPLICATE_BRANCHES = ['src', 'kkl', 'sss'] as const
export type GrabMenuDuplicateBranch = typeof GRAB_DUPLICATE_BRANCHES[number]
export type GrabMenuDuplicateKind = 'both' | 'sku' | 'name'
export type GrabMenuDuplicateFilter = 'all' | 'sku' | 'name' | 'priceDiff'
export type GrabDuplicatePendingFilter = 'all' | 'missing' | 'pending'
export type GrabDuplicatePendingOrigin = 'manual' | 'auto' | 'both'
export type GrabDuplicateRowPendingStatus =
  | { state: 'no-sku' }
  | { state: 'missing' }
  | { state: 'pending'; origin: GrabDuplicatePendingOrigin; unsavedAuto: boolean }
export type GrabMenuPriceParser = (value: string) => number | null

export interface GrabMenuDuplicateRow {
  rowNumber: number
  sku: string
  skuKey: string
  name: string
  nameKey: string
  price: number | null
  rawPrice: string
  skuDuplicate: boolean
  nameDuplicate: boolean
}

export interface GrabMenuDuplicateGroup {
  id: string
  kind: GrabMenuDuplicateKind
  hasSkuDup: boolean
  hasNameDup: boolean
  duplicateSkus: string[]
  duplicateNames: string[]
  hasPriceDiff: boolean
  minPrice: number | null
  maxPrice: number | null
  rows: GrabMenuDuplicateRow[]
}

export interface GrabMenuDuplicateReport {
  fileName: string
  encoding: string
  totalRows: number
  uniqueSkuCount: number
  uniqueNameCount: number
  duplicateGroupCount: number
  duplicateRowCount: number
  skuDuplicateGroupCount: number
  nameDuplicateGroupCount: number
  bothDuplicateGroupCount: number
  priceDiffGroupCount: number
  groups: GrabMenuDuplicateGroup[]
}

const headerKey = (value: string) => value.trim().toUpperCase().replace(/[\s_()\-.*]/g, '')
const nameHeaders = ['ITEMNAME', 'NAME', 'ชื่อสินค้า', 'PRODUCTNAME']
const priceHeaders = ['PRICE', 'ITEMPRICE', 'ราคาสินค้า', 'ราคา']
const skuHeaders = ['SKU', 'SKUNUMBER', 'ITEMCODE', 'รหัสสินค้า', 'รหัสสินค้าSKUNUMBER']

export function normalizeGrabMenuName(value: unknown): string {
  return String(value ?? '')
    .replace(/\u00A0/g, ' ')
    .replace(/[\u200B-\u200D\uFEFF\r]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
}

export function defaultGrabMenuPriceParser(str: string): number | null {
  if (!str) return null
  const cleaned = str.replace(/[฿$€£¥\s]/g, '').replace(/,/g, '')
  const parsed = parseFloat(cleaned)
  return Number.isFinite(parsed) ? parsed : null
}

function finitePrice(value: string, parsePrice: GrabMenuPriceParser): number | null {
  const parsed = parsePrice(value)
  return parsed !== null && Number.isFinite(parsed) ? parsed : null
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

function hasExplicitGrabMenuHeader(rows: string[][]): boolean {
  return rows.slice(0, 2).some(row =>
    nameHeaders.includes(headerKey(row[1] ?? '')) &&
    priceHeaders.includes(headerKey(row[2] ?? '')) &&
    skuHeaders.includes(headerKey(row[8] ?? '')),
  )
}

const KIND_ORDER: Record<GrabMenuDuplicateKind, number> = { both: 0, sku: 1, name: 2 }

export function analyzeGrabMenuDuplicates(
  fileName: string,
  input: string | ArrayBuffer,
  parsePrice: GrabMenuPriceParser = defaultGrabMenuPriceParser,
): GrabMenuDuplicateReport {
  const decoded = typeof input === 'string'
    ? { text: input.replace(/^\uFEFF/, ''), encoding: 'UTF-8' }
    : decodeCsv(input)

  const { rows } = parseEngineCsv(decoded.text)
  if (isStockTemplateHeader(rows)) {
    throw new Error('ไฟล์นี้เป็น Template สต็อก GRAB (A–P) ไม่ใช่ไฟล์ GRAB Menu กรุณาเลือกไฟล์ GRAB Menu (คอลัมน์ B = ชื่อสินค้า, C = ราคา, I = SKU)')
  }
  if (isPromaxxReport(rows)) {
    throw new Error('ไฟล์นี้เป็นรายงาน Promaxx ไม่ใช่ไฟล์ GRAB Menu กรุณาเลือกไฟล์ GRAB Menu (คอลัมน์ B = ชื่อสินค้า, C = ราคา, I = SKU)')
  }

  const nonBlankDataRows: Array<{ index: number; row: string[] }> = []
  for (let index = 2; index < rows.length; index++) {
    const row = rows[index]
    if (!row || row.every(cell => !cell.trim())) continue
    nonBlankDataRows.push({ index, row })
  }

  const hasWideRow = nonBlankDataRows.some(({ row }) => row.length >= 9)
  const hasSkuCol = nonBlankDataRows.some(({ row }) => Boolean((row[8] ?? '').trim()))
  const hasNameWithMenuHeader = hasExplicitGrabMenuHeader(rows) && nonBlankDataRows.some(({ row }) => Boolean(normalizeGrabMenuName(row[1])))

  if (rows.length < 3 || !hasWideRow || (!hasSkuCol && !hasNameWithMenuHeader)) {
    throw new Error('ไฟล์ไม่ใช่ GRAB Menu CSV ที่ถูกต้อง — ต้องมีอย่างน้อย 3 แถว ถึงคอลัมน์ I (SKU) และมีข้อมูลสินค้า')
  }

  const parsedRows: GrabMenuDuplicateRow[] = []
  const skuBuckets = new Map<string, number[]>()
  const nameBuckets = new Map<string, number[]>()

  for (const { index, row } of nonBlankDataRows) {
    const sku = String(row[8] ?? '')
      .replace(/\u00A0/g, ' ')
      .replace(/[\u200B-\u200D\uFEFF\r]/g, '')
      .trim()
    const skuKey = normalizeStockSku(sku)
    const name = normalizeGrabMenuName(row[1])
    const nameKey = name.toLocaleLowerCase('th')
    const rawPrice = String(row[2] ?? '').trim()
    const price = finitePrice(rawPrice, parsePrice)

    if (!skuKey && !nameKey) continue

    const entryIndex = parsedRows.length
    parsedRows.push({
      rowNumber: index + 1,
      sku,
      skuKey,
      name,
      nameKey,
      price,
      rawPrice,
      skuDuplicate: false,
      nameDuplicate: false,
    })

    if (skuKey) {
      const list = skuBuckets.get(skuKey)
      if (list) list.push(entryIndex)
      else skuBuckets.set(skuKey, [entryIndex])
    }
    if (nameKey) {
      const list = nameBuckets.get(nameKey)
      if (list) list.push(entryIndex)
      else nameBuckets.set(nameKey, [entryIndex])
    }
  }

  if (!parsedRows.length) {
    throw new Error('ไม่พบรายการสินค้าในไฟล์ GRAB Menu กรุณาตรวจสอบข้อมูลตั้งแต่แถวที่ 3 เป็นต้นไป')
  }

  // Group duplicate rows into connected components so a pair that shares both
  // SKU and product name is reported once with both reasons rather than twice.
  const parent = parsedRows.map((_, i) => i)
  const find = (index: number): number => {
    let root = index
    while (parent[root] !== root) root = parent[root]
    let current = index
    while (parent[current] !== root) {
      const next = parent[current]
      parent[current] = root
      current = next
    }
    return root
  }
  const union = (a: number, b: number) => {
    const rootA = find(a)
    const rootB = find(b)
    if (rootA !== rootB) parent[rootB] = rootA
  }

  for (const indices of skuBuckets.values()) {
    if (indices.length < 2) continue
    for (let i = 0; i < indices.length; i++) {
      parsedRows[indices[i]].skuDuplicate = true
      if (i > 0) union(indices[0], indices[i])
    }
  }

  for (const indices of nameBuckets.values()) {
    if (indices.length < 2) continue
    for (let i = 0; i < indices.length; i++) {
      parsedRows[indices[i]].nameDuplicate = true
      if (i > 0) union(indices[0], indices[i])
    }
  }

  const components = new Map<number, GrabMenuDuplicateRow[]>()
  for (let i = 0; i < parsedRows.length; i++) {
    const row = parsedRows[i]
    if (!row.skuDuplicate && !row.nameDuplicate) continue
    const root = find(i)
    const list = components.get(root)
    if (list) list.push(row)
    else components.set(root, [row])
  }

  const groups: GrabMenuDuplicateGroup[] = []
  for (const componentRows of components.values()) {
    componentRows.sort((a, b) => a.rowNumber - b.rowNumber)

    const skuCounts = new Map<string, { display: string; count: number }>()
    const nameCounts = new Map<string, { display: string; count: number }>()
    const distinctCents = new Set<number>()
    const numericPrices: number[] = []

    for (const row of componentRows) {
      if (row.skuKey) {
        const entry = skuCounts.get(row.skuKey)
        if (entry) entry.count++
        else skuCounts.set(row.skuKey, { display: row.sku, count: 1 })
      }
      if (row.nameKey) {
        const entry = nameCounts.get(row.nameKey)
        if (entry) entry.count++
        else nameCounts.set(row.nameKey, { display: row.name, count: 1 })
      }
      if (row.price !== null) {
        distinctCents.add(Math.round(row.price * 100))
        numericPrices.push(row.price)
      }
    }

    const duplicateSkus = [...skuCounts.values()].filter(v => v.count > 1).map(v => v.display)
    const duplicateNames = [...nameCounts.values()].filter(v => v.count > 1).map(v => v.display)
    const hasSkuDup = duplicateSkus.length > 0
    const hasNameDup = duplicateNames.length > 0
    const kind: GrabMenuDuplicateKind = hasSkuDup && hasNameDup ? 'both' : hasSkuDup ? 'sku' : 'name'
    const hasPriceDiff = distinctCents.size > 1
    const minPrice = numericPrices.length ? Math.min(...numericPrices) : null
    const maxPrice = numericPrices.length ? Math.max(...numericPrices) : null

    groups.push({
      id: `${kind}:${componentRows[0].rowNumber}:${duplicateSkus[0] ?? duplicateNames[0] ?? ''}`,
      kind,
      hasSkuDup,
      hasNameDup,
      duplicateSkus,
      duplicateNames,
      hasPriceDiff,
      minPrice,
      maxPrice,
      rows: componentRows,
    })
  }

  groups.sort((a, b) =>
    Number(b.hasPriceDiff) - Number(a.hasPriceDiff) ||
    KIND_ORDER[a.kind] - KIND_ORDER[b.kind] ||
    b.rows.length - a.rows.length ||
    a.rows[0].rowNumber - b.rows[0].rowNumber,
  )

  return {
    fileName,
    encoding: decoded.encoding,
    totalRows: parsedRows.length,
    uniqueSkuCount: skuBuckets.size,
    uniqueNameCount: nameBuckets.size,
    duplicateGroupCount: groups.length,
    duplicateRowCount: groups.reduce((sum, group) => sum + group.rows.length, 0),
    skuDuplicateGroupCount: groups.filter(group => group.hasSkuDup).length,
    nameDuplicateGroupCount: groups.filter(group => group.hasNameDup).length,
    bothDuplicateGroupCount: groups.filter(group => group.kind === 'both').length,
    priceDiffGroupCount: groups.filter(group => group.hasPriceDiff).length,
    groups,
  }
}

export function filterGrabMenuDuplicateGroups(
  groups: GrabMenuDuplicateGroup[],
  filter: GrabMenuDuplicateFilter,
  query: string,
): GrabMenuDuplicateGroup[] {
  const normalizedQuery = query.trim().toLocaleLowerCase('th')
  return groups.filter(group => {
    if (filter === 'sku' && !group.hasSkuDup) return false
    if (filter === 'name' && !group.hasNameDup) return false
    if (filter === 'priceDiff' && !group.hasPriceDiff) return false
    if (!normalizedQuery) return true
    return group.rows.some(row =>
      row.sku.toLocaleLowerCase('th').includes(normalizedQuery) ||
      row.name.toLocaleLowerCase('th').includes(normalizedQuery) ||
      String(row.rowNumber).includes(normalizedQuery),
    )
  })
}

export function indexPendingEntriesBySku(entries: readonly PendingSkuEntry[]): Map<string, PendingSkuEntry> {
  const indexed = new Map<string, PendingSkuEntry>()
  for (const entry of entries) {
    const key = normalizeStockSku(entry.sku)
    if (key) indexed.set(key, entry)
  }
  return indexed
}

export function getGrabDuplicateRowPendingStatus(
  sku: string,
  branch: GrabMenuDuplicateBranch,
  entriesBySku: ReadonlyMap<string, PendingSkuEntry>,
  autoSaved = true,
): GrabDuplicateRowPendingStatus {
  const key = normalizeStockSku(sku)
  if (!key) return { state: 'no-sku' }
  const entry = entriesBySku.get(key)
  const branchCode = branch.toUpperCase() as PendingBranch
  if (!entry || !entry.branches.includes(branchCode)) return { state: 'missing' }
  const manual = pendingManualBranches(entry).includes(branchCode)
  const auto = Boolean(entry.autoPriceBranches?.includes(branchCode))
  const origin: GrabDuplicatePendingOrigin = manual && auto ? 'both' : auto ? 'auto' : 'manual'
  return { state: 'pending', origin, unsavedAuto: !autoSaved && auto && !manual }
}

export function filterGrabMenuDuplicateGroupsByPending(
  groups: GrabMenuDuplicateGroup[],
  pendingFilter: GrabDuplicatePendingFilter,
  branch: GrabMenuDuplicateBranch,
  entriesBySku: ReadonlyMap<string, PendingSkuEntry>,
): GrabMenuDuplicateGroup[] {
  if (pendingFilter === 'all') return groups
  return groups.filter(group =>
    group.rows.some(row => {
      const status = getGrabDuplicateRowPendingStatus(row.sku, branch, entriesBySku)
      return pendingFilter === 'missing' ? status.state === 'missing' : status.state === 'pending'
    }),
  )
}

export function collectMissingPendingSkus(
  groups: GrabMenuDuplicateGroup[],
  branch: GrabMenuDuplicateBranch,
  entriesBySku: ReadonlyMap<string, PendingSkuEntry>,
): { skus: string[]; names: Map<string, string> } {
  const skus: string[] = []
  const seen = new Set<string>()
  const names = new Map<string, string>()
  for (const group of groups) {
    for (const row of group.rows) {
      const status = getGrabDuplicateRowPendingStatus(row.sku, branch, entriesBySku)
      if (status.state !== 'missing') continue
      const key = normalizeStockSku(row.sku)
      if (!key) continue
      if (!seen.has(key)) {
        seen.add(key)
        skus.push(key)
      }
      if (row.name && !names.has(key)) names.set(key, row.name)
    }
  }
  return { skus, names }
}
