import { ENGINE_BRANCHES, ENGINE_STORES, normalizeStockSku, parseEngineCsv, pendingSkuSets, validateGrabTemplate, type EngineBranch } from './process-engine'

export const PENDING_BRANCHES = ['SRC', 'SSS', 'KKL', 'WRD', 'ONN'] as const
export type PendingBranch = typeof PENDING_BRANCHES[number]
export type PendingViewFilter = 'all' | 'formula' | 'promaxx-manual'
// formulaCents is absent in pairs closed before the R05.105 formula was compared. Those match on GRAB alone.
export interface PendingPricePair { grabCents: number | null; promaxxCents: number | null; formulaCents?: number | null }
export interface PendingSkuEntry {
  [key: string]: unknown
  sku: string
  name: string
  branches: PendingBranch[]
  manualBranches?: PendingBranch[]
  autoPriceBranches?: PendingBranch[]
  resolvedPrices?: Partial<Record<EngineBranch, PendingPricePair>>
}
export interface PendingSnapshot { entries: PendingSkuEntry[]; updatedAt: string }
export interface PendingPriceCheck {
  sku: string
  name: string
  prices: Partial<Record<EngineBranch, number>>
  promaxx?: number
  // R05.105 formula price (new_promaxx_price). This is what holds a branch; promaxx is a reference only.
  formula?: number
  states: Record<EngineBranch, 'same' | 'diff' | 'na'>
}
export type PendingMutation =
  | { kind: 'add'; skus: string[]; branches: EngineBranch[] }
  | { kind: 'removeBranch'; sku: string; branch: EngineBranch }
  | { kind: 'resolveBranch'; sku: string; branch: EngineBranch; prices: PendingPricePair }
  | { kind: 'enrichNames'; names: Map<string, string> }
  | { kind: 'syncPrices'; checks: Map<string, PendingPriceCheck> }
export type PendingPriceParser = (value: string) => number | null
export interface PendingPriceFile { name: string; prices: Map<string, number>; names: Map<string, string>; encoding?: string }

export function parsePendingInput(text: string): string[] {
  return [...new Set(text.split(/[\n\r,;|\t]+/).map(normalizeStockSku).filter(Boolean))]
}

function validPricePair(value: unknown): value is PendingPricePair {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return false
  const pair = value as Record<string, unknown>
  return ['grabCents', 'promaxxCents'].every(key => pair[key] === null || Number.isSafeInteger(pair[key]))
    && (pair.formulaCents === undefined || pair.formulaCents === null || Number.isSafeInteger(pair.formulaCents))
}

export function pendingPricePair(check: PendingPriceCheck | undefined, branch: EngineBranch): PendingPricePair {
  return {
    grabCents: check?.prices[branch] === undefined ? null : Math.round(check.prices[branch]! * 100),
    promaxxCents: check?.promaxx === undefined ? null : Math.round(check.promaxx * 100),
    formulaCents: check?.formula === undefined ? null : Math.round(check.formula * 100),
  }
}

// Holds follow GRAB against the R05.105 formula, so closures compare GRAB and the formula. PROMAXX is recorded for
// reference only and never reopens a closure. A legacy pair without formulaCents predates the formula and matches on GRAB alone.
export function pendingPairMatches(resolved: PendingPricePair, pair: PendingPricePair): boolean {
  return resolved.grabCents === pair.grabCents && (!('formulaCents' in resolved) || resolved.formulaCents === pair.formulaCents)
}

export function normalizePendingEntries(value: unknown): PendingSkuEntry[] {
  let raw = value
  if (typeof raw === 'string') {
    try { raw = JSON.parse(raw) } catch { throw new Error('pending_skus ไม่ใช่ JSON ที่ถูกต้อง') }
  }
  if (!Array.isArray(raw)) throw new Error('pending_skus ต้องเป็น JSON array')
  const seen = new Set<string>()
  return raw.map(item => {
    if (!item || typeof item !== 'object' || !['string', 'number'].includes(typeof item.sku)) throw new Error('pending_skus มีรายการ SKU ไม่ถูกต้อง')
    const sku = normalizeStockSku(item.sku)
    if (!sku || seen.has(sku)) throw new Error('pending_skus มี SKU ว่างหรือซ้ำ กรุณาตรวจข้อมูลก่อนบันทึก')
    seen.add(sku)
    if (item.branches !== undefined && !Array.isArray(item.branches)) throw new Error(`branches ของ ${sku} ต้องเป็น array`)
    const resolvedPrices: NonNullable<PendingSkuEntry['resolvedPrices']> = {}
    if (item.resolvedPrices !== undefined) {
      if (!item.resolvedPrices || typeof item.resolvedPrices !== 'object' || Array.isArray(item.resolvedPrices)) throw new Error(`สถานะปิดงานของ ${sku} ไม่ถูกต้อง`)
      for (const [branch, pair] of Object.entries(item.resolvedPrices)) {
        if (!ENGINE_BRANCHES.includes(branch as EngineBranch) || !validPricePair(pair)) throw new Error(`คู่ราคาที่ปิดงานของ ${sku} ไม่ถูกต้อง`)
        resolvedPrices[branch as EngineBranch] = { ...pair }
      }
    }
    const branches: PendingBranch[] = item.branches?.length
      ? [...new Set<string>(item.branches.map((branch: unknown) => String(branch).trim().toUpperCase()))].map(branch => {
        if (!PENDING_BRANCHES.includes(branch as PendingBranch)) throw new Error(`สาขาของ ${sku} ไม่ถูกต้อง`)
        return branch as PendingBranch
      }) : Array.isArray(item.branches) && Object.keys(resolvedPrices).length ? [] : ['SRC', 'SSS', 'KKL']
    const entry: PendingSkuEntry = { ...item, sku, name: typeof item.name === 'string' ? item.name : '', branches }
    if (Object.keys(resolvedPrices).length) {
      if (Object.keys(resolvedPrices).some(branch => branches.includes(branch.toUpperCase() as PendingBranch))) throw new Error(`สาขาที่ปิดงานของ ${sku} ยังอยู่ใน PENDING`)
      entry.resolvedPrices = resolvedPrices
    } else delete entry.resolvedPrices
    if (item.autoPriceBranches !== undefined || item.manualBranches !== undefined) {
      const readSource = (value: unknown, activeOnly: boolean): PendingBranch[] => {
        if (!Array.isArray(value) || value.some(branch => !PENDING_BRANCHES.includes(branch) || (activeOnly && !ENGINE_BRANCHES.includes(String(branch).toLowerCase() as EngineBranch)))) throw new Error(`ที่มาของ PENDING ${sku} ไม่ถูกต้อง`)
        return [...new Set(value)] as PendingBranch[]
      }
      entry.autoPriceBranches = readSource(item.autoPriceBranches ?? [], true)
      entry.manualBranches = readSource(item.manualBranches ?? branches.filter(branch => !entry.autoPriceBranches!.includes(branch)), false)
      const combined = new Set([...entry.manualBranches, ...entry.autoPriceBranches])
      if (combined.size !== branches.length || branches.some(branch => !combined.has(branch))) throw new Error(`สาขาและที่มาของ PENDING ${sku} ไม่ตรงกัน`)
    }
    return entry
  })
}

export function pendingManualBranches(entry: PendingSkuEntry): PendingBranch[] {
  return entry.manualBranches ?? entry.branches
}

export function pendingBranchCoverage(sku: unknown, sets: Record<EngineBranch, Set<string>>) {
  const key = normalizeStockSku(sku)
  const present = ENGINE_BRANCHES.filter(branch => sets[branch].has(key))
  const missing = ENGINE_BRANCHES.filter(branch => !sets[branch].has(key))
  return { present, missing, complete: missing.length === 0 }
}

export interface PendingQuickAddCandidates {
  skus: string[]
  names: Map<string, string>
}

export function collectMissingPendingForBranch(
  items: ReadonlyArray<{ sku: unknown; name?: unknown }>,
  branch: EngineBranch,
  sets: Record<EngineBranch, ReadonlySet<string>> | null,
): PendingQuickAddCandidates {
  const skus: string[] = []
  const names = new Map<string, string>()
  if (!sets) return { skus, names }
  const existing = sets[branch]
  const seen = new Set<string>()
  for (const item of items) {
    const sku = normalizeStockSku(item.sku)
    if (!sku || existing.has(sku)) continue
    const name = typeof item.name === 'string' ? item.name.trim() : ''
    if (!seen.has(sku)) {
      seen.add(sku)
      skus.push(sku)
      if (name) names.set(sku, name)
    } else if (name && !names.has(sku)) {
      names.set(sku, name)
    }
  }
  return { skus, names }
}

function matchesPendingViewFilter(
  entry: PendingSkuEntry,
  branch: EngineBranch,
  filter: PendingViewFilter,
  checks: ReadonlyMap<string, PendingPriceCheck>,
): boolean {
  if (filter === 'all') return true
  const branchName = branch.toUpperCase() as PendingBranch
  const check = checks.get(normalizeStockSku(entry.sku))
  if (filter === 'promaxx-manual') {
    const manual = entry.manualBranches ?? (entry.branches?.length ? entry.branches : ['SRC', 'SSS', 'KKL'])
    return manual.includes(branchName) || comparePendingPrices(check?.prices[branch], check?.promaxx) === 'diff'
  }
  return comparePendingPrices(check?.prices[branch], check?.formula) === 'diff'
}

export function filterPendingBranchEntries(
  entries: PendingSkuEntry[],
  branch: EngineBranch,
  filter: PendingViewFilter,
  checks: ReadonlyMap<string, PendingPriceCheck>,
): PendingSkuEntry[] {
  const branchName = branch.toUpperCase() as PendingBranch
  return entries.filter(entry => entry.branches.includes(branchName) && matchesPendingViewFilter(entry, branch, filter, checks))
}

export function selectPendingRunSkuSets(
  entries: PendingSkuEntry[],
  checks: ReadonlyMap<string, PendingPriceCheck>,
  filters: Partial<Record<EngineBranch, PendingViewFilter>> = {},
  excluded: Partial<Record<EngineBranch, ReadonlySet<string>>> = {},
): Record<EngineBranch, Set<string>> {
  const activeSets = pendingSkuSets(entries)
  const bySku = new Map(entries.map(entry => [normalizeStockSku(entry.sku), entry]))
  const result: Record<EngineBranch, Set<string>> = { src: new Set(), sss: new Set(), kkl: new Set() }
  for (const branch of ENGINE_BRANCHES) {
    const filter = filters[branch] ?? 'all'
    const skip = excluded[branch]
    for (const sku of activeSets[branch]) {
      if (skip?.has(sku)) continue
      if (filter === 'all') { result[branch].add(sku); continue }
      const entry = bySku.get(sku)
      if (entry && matchesPendingViewFilter(entry, branch, filter, checks)) result[branch].add(sku)
    }
  }
  return result
}

export function buildPendingPriceChecks(products: Record<string, unknown>[], parse: PendingPriceParser): Map<string, PendingPriceCheck> {
  const checks = new Map<string, PendingPriceCheck>()
  for (const product of products) {
    const sku = normalizeStockSku(product['รหัสสินค้า (SKU NUMBER)'])
    if (!sku) continue
    const promaxx = finitePrice(String(product.promaxx_price ?? ''), parse) ?? undefined
    const formula = finitePrice(String(product.new_promaxx_price ?? ''), parse) ?? undefined
    const prices: PendingPriceCheck['prices'] = {}, states = {} as PendingPriceCheck['states']
    const branches = String(product.branch ?? '').split(',').map(branch => branch.trim().toLowerCase())
    for (const branch of ENGINE_BRANCHES) {
      const present = product[branch] === true || branches.includes(branch)
      const price = finitePrice(String(product[`${branch}_price`] ?? ''), parse)
      if (present && price !== null) prices[branch] = price
      states[branch] = comparePendingPrices(prices[branch], promaxx)
    }
    checks.set(sku, { sku, name: String(product['*ชื่อสินค้า (NAME)'] ?? '').trim(), prices, promaxx, formula, states })
  }
  return checks
}

export function mutatePendingEntries(entries: PendingSkuEntry[], mutation: PendingMutation) {
  let changed = false
  let next = entries.map(entry => ({ ...entry, branches: [...entry.branches], ...(entry.resolvedPrices ? { resolvedPrices: { ...entry.resolvedPrices } } : {}) }))
  if (mutation.kind === 'add') {
    if (!mutation.branches.length || mutation.branches.some(branch => !ENGINE_BRANCHES.includes(branch))) throw new Error('เลือกสาขาอย่างน้อย 1 สาขา')
    const skus = [...new Set(mutation.skus.map(normalizeStockSku).filter(Boolean))]
    if (!skus.length) throw new Error('กรุณากรอก SKU')
    for (const sku of skus) {
      const entry = next.find(item => item.sku === sku)
      const selected = mutation.branches.map(branch => branch.toUpperCase() as PendingBranch)
      if (entry) {
        for (const branch of mutation.branches) {
          if (entry.resolvedPrices?.[branch]) { delete entry.resolvedPrices[branch]; changed = true }
        }
        if (entry.resolvedPrices && !Object.keys(entry.resolvedPrices).length) delete entry.resolvedPrices
        const manual = pendingManualBranches(entry)
        const combined = PENDING_BRANCHES.filter(branch => manual.includes(branch) || selected.includes(branch))
        if (combined.some(branch => !manual.includes(branch))) {
          if (entry.autoPriceBranches) entry.manualBranches = combined
          entry.branches = PENDING_BRANCHES.filter(branch => combined.includes(branch) || entry.autoPriceBranches?.includes(branch))
          changed = true
        }
      } else { next.push({ sku, name: '', branches: selected }); changed = true }
    }
  } else if (mutation.kind === 'removeBranch') {
    const sku = normalizeStockSku(mutation.sku), branch = mutation.branch.toUpperCase() as PendingBranch
    if (!ENGINE_BRANCHES.includes(mutation.branch)) throw new Error('สาขาสำหรับ DELETE ไม่ถูกต้อง')
    next = next.flatMap(entry => {
      if (entry.sku !== sku || !pendingManualBranches(entry).includes(branch)) return [entry]
      changed = true
      const manual = pendingManualBranches(entry).filter(value => value !== branch)
      const branches = PENDING_BRANCHES.filter(value => manual.includes(value) || entry.autoPriceBranches?.includes(value))
      return branches.length || Object.keys(entry.resolvedPrices ?? {}).length ? [{ ...entry, branches, ...(entry.autoPriceBranches ? { manualBranches: manual } : {}) }] : []
    })
  } else if (mutation.kind === 'resolveBranch') {
    if (!ENGINE_BRANCHES.includes(mutation.branch) || !validPricePair(mutation.prices)) throw new Error('สาขาหรือคู่ราคาสำหรับปิด PENDING ไม่ถูกต้อง')
    const sku = normalizeStockSku(mutation.sku), branch = mutation.branch.toUpperCase() as PendingBranch
    const entry = next.find(item => item.sku === sku)
    if (entry?.branches.includes(branch)) {
      entry.manualBranches = pendingManualBranches(entry).filter(value => value !== branch)
      entry.autoPriceBranches = (entry.autoPriceBranches ?? []).filter(value => value !== branch)
      entry.branches = PENDING_BRANCHES.filter(value => entry.manualBranches!.includes(value) || entry.autoPriceBranches!.includes(value))
      entry.resolvedPrices = { ...entry.resolvedPrices, [mutation.branch]: { ...mutation.prices } }
      changed = true
    }
  } else if (mutation.kind === 'syncPrices') {
    const bySku = new Map(next.map(entry => [entry.sku, entry]))
    for (const check of mutation.checks.values()) {
      let entry = bySku.get(check.sku)
      const before = entry?.autoPriceBranches ?? []
      const automatic = ENGINE_BRANCHES.filter(branch => {
        const pair = pendingPricePair(check, branch)
        const resolved = entry?.resolvedPrices?.[branch]
        if (resolved) {
          if (pendingPairMatches(resolved, pair)) return false
          delete entry!.resolvedPrices![branch]
          changed = true
        }
        // Only GRAB against the R05.105 formula holds a branch. PROMAXX is a display reference and never holds or releases.
        // A missing GRAB price keeps an existing hold. A SKU without a formula has nothing to compare, so it holds nothing.
        const grab = check.prices[branch]
        return comparePendingPrices(grab, check.formula) === 'diff' || (grab === undefined && before.includes(branch.toUpperCase() as PendingBranch))
      }).map(branch => branch.toUpperCase() as PendingBranch)
      if (entry?.resolvedPrices && !Object.keys(entry.resolvedPrices).length) delete entry.resolvedPrices
      if (automatic.length === before.length && automatic.every(branch => before.includes(branch))) continue
      changed = true
      if (!entry) {
        entry = { sku: check.sku, name: check.name, branches: [], manualBranches: [], autoPriceBranches: [] }
        next.push(entry); bySku.set(check.sku, entry)
      }
      entry.manualBranches = [...pendingManualBranches(entry)]
      entry.autoPriceBranches = automatic
      entry.branches = PENDING_BRANCHES.filter(branch => entry!.manualBranches!.includes(branch) || automatic.includes(branch))
      if (!entry.name.trim() && check.name) entry.name = check.name
    }
    next = next.filter(entry => entry.branches.length || Object.keys(entry.resolvedPrices ?? {}).length)
  } else {
    next = next.map(entry => {
      const name = mutation.names.get(entry.sku)?.trim()
      if (entry.name.trim() || !name) return entry
      changed = true
      return { ...entry, name }
    })
  }
  return { entries: next, changed }
}

export function nextPendingTimestamp(previous: string, now = Date.now()): string {
  const timestamp = Date.parse(previous)
  if (!Number.isFinite(timestamp)) throw new Error('updated_at ของ PENDING ไม่ถูกต้อง กรุณาโหลดใหม่ก่อนบันทึก')
  return new Date(Math.max(now, timestamp + 1)).toISOString()
}

export function samePendingStockMembership(left: PendingSkuEntry[], right: PendingSkuEntry[]): boolean {
  const active = new Set<string>(ENGINE_BRANCHES.map(branch => branch.toUpperCase()))
  const membership = (entries: PendingSkuEntry[]) => new Set(entries.flatMap(entry => entry.branches.filter(branch => active.has(branch)).map(branch => `${branch}:${entry.sku}`)))
  const before = membership(left), after = membership(right)
  return before.size === after.size && [...before].every(key => after.has(key))
}

const key = (value: string) => value.trim().toUpperCase().replace(/[\s_()*./-]/g, '')
const nameHeaders = ['NAME', 'ITEMNAME', 'PRODUCTNAME', 'ชื่อสินค้า', 'ชื่อสินค้าNAME']
const priceHeaders = ['PRICE', 'ITEMPRICE', 'SELLINGPRICE', 'ราคาสินค้า']
const skuHeaders = ['SKU', 'SKUNUMBER', 'ITEMCODE', 'BARCODE', 'รหัสสินค้า', 'รหัสสินค้าSKUNUMBER']
function finitePrice(value: string, parse: PendingPriceParser) {
  const price = parse(value)
  return price !== null && Number.isFinite(price) ? price : null
}

export function readPendingGrabPrices(name: string, text: string, parse: PendingPriceParser) {
  const match = /^GRAB_(SRC|SSS|KKL)\.CSV$/i.exec(name)
  if (!match) throw new Error('ไฟล์ราคาต้องชื่อ GRAB_SRC.CSV, GRAB_SSS.CSV หรือ GRAB_KKL.CSV')
  const branch = match[1].toLowerCase() as EngineBranch
  const { rows } = parseEngineCsv(text)
  const headerIndex = rows.findIndex(row => nameHeaders.includes(key(row[1] ?? '')) && priceHeaders.includes(key(row[2] ?? '')) && skuHeaders.includes(key(row[8] ?? '')))
  if (headerIndex < 0) throw new Error('หัวตารางไฟล์ราคาไม่ถูกต้อง: B=NAME, C=PRICE, I=SKU (ไฟล์ Template สต็อกใช้แทนไฟล์ราคาไม่ได้)')
  const checkStore = key(rows[headerIndex][0] ?? '') === 'STOREID' || rows.slice(headerIndex + 1).some(row => row[0]?.trim().startsWith('3-'))
  const prices = new Map<string, number>(), names = new Map<string, string>()
  for (let index = headerIndex + 1; index < rows.length; index++) {
    const row = rows[index], sku = normalizeStockSku(row[8]), price = finitePrice(row[2] ?? '', parse)
    if (!sku || price === null) continue
    if (checkStore && row[0]?.trim() !== ENGINE_STORES[branch]) throw new Error(`แถว ${index + 1}: StoreID ไม่ตรงกับ ${branch.toUpperCase()}`)
    prices.set(sku, price)
    if (row[1]?.trim()) names.set(sku, row[1].trim())
  }
  if (!prices.size) throw new Error('ไม่พบราคาในคอลัมน์ C และ SKU ในคอลัมน์ I')
  return { branch, name, prices, names }
}

export function readPendingPromaxPrices(name: string, text: string, parse: PendingPriceParser): PendingPriceFile {
  const { rows } = parseEngineCsv(text)
  const prices = new Map<string, number>()
  for (const row of rows.slice(1)) {
    if (row[4]?.trim() !== '5') continue
    const sku = normalizeStockSku(row[1]), price = finitePrice(row[6] ?? '', parse)
    if (sku && price !== null) prices.set(sku, price)
  }
  if (!prices.size) throw new Error('ไม่พบราคา R05.103: B=SKU, E=5, G=ราคา')
  return { name, prices, names: new Map() }
}

export function readTemplateNames(name: string, text: string): Map<string, string> {
  const template = validateGrabTemplate(name, text)
  const header = template.document.rows[template.headerIndex]
  const nameColumn = nameHeaders.includes(key(header[2] ?? '')) ? 2 : 1
  return new Map(template.dataIndices.map(index => {
    const row = template.document.rows[index]
    return [normalizeStockSku(row[3]), row[nameColumn].trim()] as const
  }).filter(([, name]) => Boolean(name)))
}

export function comparePendingPrices(a: number | undefined, b: number | undefined) {
  return a === undefined || b === undefined || !Number.isFinite(a) || !Number.isFinite(b) ? 'na' : Math.round(a * 100) === Math.round(b * 100) ? 'same' : 'diff'
}
