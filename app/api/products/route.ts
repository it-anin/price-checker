import { supabase } from '../../../lib/supabase'
import { NextResponse, NextRequest } from 'next/server'

const BRANCH_KEYS = ['src', 'kkl', 'sss'] as const

function normalizeBranchName(value: any) {
  return String(value ?? '').trim().toLowerCase()
}

function parseBranches(branch: any): string[] {
  if (!branch) return []
  return String(branch).split(',').map((b: string) => b.trim()).filter(Boolean)
}

function aggregateProducts(rows: any[]) {
  const grouped = new Map<string, any>()

  for (const row of rows || []) {
    const sku = row['รหัสสินค้า (SKU NUMBER)']
    if (!sku) continue

    if (!grouped.has(sku)) {
      grouped.set(sku, { ...row, src: false, kkl: false, sss: false, _branches: [] as string[] })
    }

    const current = grouped.get(sku)
    for (const b of parseBranches(row.branch)) {
      const nb = normalizeBranchName(b)
      if (BRANCH_KEYS.includes(nb as (typeof BRANCH_KEYS)[number])) {
        current[nb] = true
        if (!current._branches.includes(nb)) current._branches.push(nb)
      }
    }
  }

  return Array.from(grouped.values())
}

const PRODUCT_COLUMNS = [
  '"รหัสสินค้า (SKU NUMBER)"',
  '"*ชื่อสินค้า (NAME)"',
  '"ประเภทสินค้า"',
  '"*เลขที่ใบอนุญาตโฆษณา"',
  '"*ราคาสินค้า"',
  '"*รูปภาพสินค้า"',
  '"หมวดหมู่สินค้า (CATEGORIES)"',
  'branch',
  'src_price',
  'kkl_price',
  'sss_price',
  'promaxx_price',
  'new_promaxx_price',
].join(', ')

export async function GET(req: NextRequest) {
  const { searchParams } = new URL(req.url)
  const sku = searchParams.get('sku')
  const q_param = searchParams.get('q')
  const sheet = searchParams.get('sheet')
  const skus = searchParams.get('skus')
  const missingBranch = searchParams.get('missingBranch')

  // Scan every SKU independently of the current screen's search, category or page.
  if (searchParams.get('pendingPriceCheck') === 'true') {
    const columns = ['"รหัสสินค้า (SKU NUMBER)"', '"*ชื่อสินค้า (NAME)"', 'branch', 'src_price', 'kkl_price', 'sss_price', 'promaxx_price', 'new_promaxx_price'].join(',')
    const all: any[] = []
    for (let from = 0; ; from += 1000) {
      const { data, error } = await supabase.from('products').select(columns).order('"รหัสสินค้า (SKU NUMBER)"').range(from, from + 999)
      if (error) return NextResponse.json({ success: false, error: error.message }, { status: 503 })
      all.push(...(data || []))
      if (!data || data.length < 1000) break
    }
    return NextResponse.json({ success: true, products: aggregateProducts(all) }, { headers: { 'Cache-Control': 'no-store' } })
  }

  // สินค้าที่ขาดจากสาขา — fetch ทั้งหมด aggregate แล้ว filter
  if (missingBranch) {
    const nb = normalizeBranchName(missingBranch)
    if (!BRANCH_KEYS.includes(nb as (typeof BRANCH_KEYS)[number])) {
      return NextResponse.json({ success: false, error: 'Invalid branch' })
    }
    const all: any[] = []
    let from = 0
    while (true) {
      const { data, error } = await supabase.from('products').select(PRODUCT_COLUMNS).range(from, from + 999)
      if (error) return NextResponse.json({ success: false, error: error.message })
      all.push(...(data || []))
      if (!data || data.length < 1000) break
      from += 1000
    }
    const aggregated = aggregateProducts(all)
    const missing = aggregated.filter((p: any) => !p[nb])
    return NextResponse.json({ success: true, products: missing })
  }

  if (q_param) {
    const { data: skuData, error: skuError } = await supabase
      .from('products')
      .select(PRODUCT_COLUMNS)
      .ilike('"รหัสสินค้า (SKU NUMBER)"', `%${q_param}%`)
    if (skuError) return NextResponse.json({ success: false, error: skuError.message })

    const { data: nameData, error: nameError } = await supabase
      .from('products')
      .select(PRODUCT_COLUMNS)
      .ilike('"*ชื่อสินค้า (NAME)"', `%${q_param}%`)
    if (nameError) return NextResponse.json({ success: false, error: nameError.message })

    const seen = new Set<string>()
    const merged: any[] = []
    const allRows: any[] = [...(skuData || []), ...(nameData || [])]
    for (const row of allRows) {
      const sku = row['รหัสสินค้า (SKU NUMBER)']
      if (!sku || seen.has(sku)) continue
      seen.add(sku)
      merged.push(row)
    }
    return NextResponse.json({ success: true, products: aggregateProducts(merged) })
  }
  const all: Record<string, unknown>[] = []
  for (let from = 0; ; from += 1000) {
    let pageQuery = supabase.from('products').select(PRODUCT_COLUMNS)
    if (sku) pageQuery = pageQuery.ilike('"รหัสสินค้า (SKU NUMBER)"', `%${sku}%`)
    if (sheet) pageQuery = pageQuery.eq('"หมวดหมู่สินค้า (CATEGORIES)"', sheet)
    if (skus) pageQuery = pageQuery.in('"รหัสสินค้า (SKU NUMBER)"', skus.split(','))
    const { data, error } = await pageQuery.order('"รหัสสินค้า (SKU NUMBER)"').range(from, from + 999)
    if (error) return NextResponse.json({ success: false, error: error.message })
    all.push(...((data || []) as unknown as Record<string, unknown>[]))
    if (!data || data.length < 1000) break
  }
  return NextResponse.json({ success: true, products: aggregateProducts(all) }, { headers: { 'Cache-Control': 'no-store' } })
}

const GRAB_SYNC_INSERT_KEYS = new Set([
  'รหัสสินค้า (SKU NUMBER)',
  '*ชื่อสินค้า (NAME)',
  'ประเภทสินค้า',
  '*เลขที่ใบอนุญาตโฆษณา',
  '*ราคาสินค้า',
  '*รูปภาพสินค้า',
  'หมวดหมู่สินค้า (CATEGORIES)',
  'branch',
  'src_price',
  'kkl_price',
  'sss_price',
])

const GRAB_SYNC_UPDATE_KEYS = new Set([
  '*ชื่อสินค้า (NAME)',
  '*เลขที่ใบอนุญาตโฆษณา',
  '*ราคาสินค้า',
  '*รูปภาพสินค้า',
  'หมวดหมู่สินค้า (CATEGORIES)',
  'branch',
  'src_price',
  'kkl_price',
  'sss_price',
])

const GRAB_SYNC_PRICE_KEYS = new Set(['*ราคาสินค้า', 'src_price', 'kkl_price', 'sss_price'])

function sanitizeGrabSyncFields(raw: unknown, allowedKeys: Set<string>): { value?: Record<string, unknown>; error?: string } {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return { error: 'Invalid record payload' }
  const out: Record<string, unknown> = {}
  for (const [key, val] of Object.entries(raw as Record<string, unknown>)) {
    if (!allowedKeys.has(key)) return { error: `Field "${key}" is not allowed` }
    if (GRAB_SYNC_PRICE_KEYS.has(key)) {
      if (val === null || val === undefined) {
        out[key] = null
      } else if (typeof val === 'number' && Number.isFinite(val) && val >= 0) {
        out[key] = val
      } else {
        return { error: `Invalid price for "${key}"` }
      }
    } else if (val === null || val === undefined) {
      out[key] = key === 'branch' ? null : ''
    } else if (typeof val === 'string') {
      out[key] = val
    } else {
      return { error: `Invalid value for "${key}"` }
    }
  }
  return { value: out }
}

export async function POST(req: NextRequest) {
  const body = await req.json()

  if (body?.syncGrabRealCatalog === true) {
    const inserts: unknown[] = Array.isArray(body.inserts) ? body.inserts : []
    const updates: unknown[] = Array.isArray(body.updates) ? body.updates : []
    const removeBranches: unknown[] = Array.isArray(body.removeBranches) ? body.removeBranches : []

    if ((body.inserts !== undefined && !Array.isArray(body.inserts))
      || (body.updates !== undefined && !Array.isArray(body.updates))
      || (body.removeBranches !== undefined && !Array.isArray(body.removeBranches))) {
      return NextResponse.json({ success: false, error: 'Invalid syncGrabRealCatalog payload' }, { status: 400 })
    }

    const sanitizedInserts: Record<string, unknown>[] = []
    for (const item of inserts) {
      const checked = sanitizeGrabSyncFields(item, GRAB_SYNC_INSERT_KEYS)
      if (checked.error || !checked.value) return NextResponse.json({ success: false, error: checked.error ?? 'Invalid insert' }, { status: 400 })
      const skuVal = String(checked.value['รหัสสินค้า (SKU NUMBER)'] ?? '').trim()
      if (!skuVal) return NextResponse.json({ success: false, error: 'Insert row requires SKU' }, { status: 400 })
      checked.value['รหัสสินค้า (SKU NUMBER)'] = skuVal
      sanitizedInserts.push(checked.value)
    }

    const sanitizedUpdates: Array<{ sku: string; patch: Record<string, unknown> }> = []
    for (const item of updates) {
      if (!item || typeof item !== 'object' || Array.isArray(item)) {
        return NextResponse.json({ success: false, error: 'Invalid update entry' }, { status: 400 })
      }
      const entry = item as Record<string, unknown>
      const skuVal = String(entry.sku ?? '').trim()
      if (!skuVal) return NextResponse.json({ success: false, error: 'Update entry requires SKU' }, { status: 400 })
      const checked = sanitizeGrabSyncFields(entry.patch, GRAB_SYNC_UPDATE_KEYS)
      if (checked.error || !checked.value || !Object.keys(checked.value).length) {
        return NextResponse.json({ success: false, error: checked.error ?? `Empty patch for SKU ${skuVal}` }, { status: 400 })
      }
      sanitizedUpdates.push({ sku: skuVal, patch: checked.value })
    }

    const sanitizedRemoves: Array<{ branch: (typeof BRANCH_KEYS)[number]; skus: string[] }> = []
    let totalRemoveSkus = 0
    for (const item of removeBranches) {
      if (!item || typeof item !== 'object' || Array.isArray(item)) {
        return NextResponse.json({ success: false, error: 'Invalid removeBranches entry' }, { status: 400 })
      }
      const entry = item as Record<string, unknown>
      const branch = normalizeBranchName(entry.branch)
      if (!BRANCH_KEYS.includes(branch as (typeof BRANCH_KEYS)[number]) || !Array.isArray(entry.skus)) {
        return NextResponse.json({ success: false, error: 'Invalid branch or skus in removeBranches' }, { status: 400 })
      }
      const cleanSkus = [...new Set(entry.skus.map(s => String(s ?? '').trim()).filter(Boolean))]
      if (cleanSkus.length) {
        totalRemoveSkus += cleanSkus.length
        sanitizedRemoves.push({ branch: branch as (typeof BRANCH_KEYS)[number], skus: cleanSkus })
      }
    }

    const totalOps = sanitizedInserts.length + sanitizedUpdates.length + totalRemoveSkus
    if (totalOps === 0 || totalOps > 300) {
      return NextResponse.json({ success: false, error: 'syncGrabRealCatalog requires 1–300 operations per request' }, { status: 400 })
    }

    const skuColumn = '"รหัสสินค้า (SKU NUMBER)"'
    const PARALLEL = 10
    let inserted = 0
    let updated = 0
    let removedBranchCount = 0
    const failed: Array<{ sku: string; action: 'insert' | 'update' | 'removeBranch'; error: string }> = []

    for (let offset = 0; offset < sanitizedInserts.length; offset += PARALLEL) {
      const batch = sanitizedInserts.slice(offset, offset + PARALLEL)
      const results = await Promise.all(batch.map(async row => {
        const skuVal = String(row['รหัสสินค้า (SKU NUMBER)'])
        const { data, error } = await supabase.from('products').insert(row).select(skuColumn).maybeSingle()
        if (error) return { ok: false as const, sku: skuVal, error: error.message }
        if (!data) return { ok: false as const, sku: skuVal, error: `SKU ${skuVal} was not inserted` }
        return { ok: true as const, sku: skuVal }
      }))
      for (const r of results) {
        if (r.ok) inserted++
        else failed.push({ sku: r.sku, action: 'insert', error: r.error })
      }
    }

    for (let offset = 0; offset < sanitizedUpdates.length; offset += PARALLEL) {
      const batch = sanitizedUpdates.slice(offset, offset + PARALLEL)
      const results = await Promise.all(batch.map(async ({ sku: skuVal, patch }) => {
        const { data, error } = await supabase.from('products').update(patch).eq(skuColumn, skuVal).select(skuColumn).maybeSingle()
        if (error) return { ok: false as const, sku: skuVal, error: error.message }
        if (!data) return { ok: false as const, sku: skuVal, error: `SKU ${skuVal} was not updated` }
        return { ok: true as const, sku: skuVal }
      }))
      for (const r of results) {
        if (r.ok) updated++
        else failed.push({ sku: r.sku, action: 'update', error: r.error })
      }
    }

    for (const { branch, skus: targetSkus } of sanitizedRemoves) {
      const { data: currentRows, error: fetchError } = await supabase
        .from('products')
        .select(`${skuColumn}, branch`)
        .in(skuColumn, targetSkus)
      if (fetchError) {
        failed.push({ sku: targetSkus[0], action: 'removeBranch', error: fetchError.message })
        continue
      }
      const currentMap = new Map<string, string[]>()
      for (const row of currentRows || []) {
        const skuVal = String(row['รหัสสินค้า (SKU NUMBER)'] ?? '').trim()
        if (skuVal) currentMap.set(skuVal, parseBranches(row.branch).map(normalizeBranchName))
      }
      const priceCol = `${branch}_price`
      for (let offset = 0; offset < targetSkus.length; offset += PARALLEL) {
        const batch = targetSkus.slice(offset, offset + PARALLEL)
        const results = await Promise.all(batch.map(async skuVal => {
          const existing = currentMap.get(skuVal)
          if (!existing || !existing.includes(branch)) return { ok: true as const, changed: false, sku: skuVal }
          const remaining = existing.filter(b => b !== branch).sort().join(',')
          const { data, error } = await supabase
            .from('products')
            .update({ branch: remaining || null, [priceCol]: null })
            .eq(skuColumn, skuVal)
            .select(skuColumn)
            .maybeSingle()
          if (error) return { ok: false as const, changed: false, sku: skuVal, error: error.message }
          if (!data) return { ok: false as const, changed: false, sku: skuVal, error: `SKU ${skuVal} was not updated` }
          return { ok: true as const, changed: true, sku: skuVal }
        }))
        for (const r of results) {
          if (!r.ok) failed.push({ sku: r.sku, action: 'removeBranch', error: r.error })
          else if (r.changed) removedBranchCount++
        }
      }
    }

    if (failed.length > 0) {
      return NextResponse.json(
        {
          success: false,
          inserted,
          updated,
          removedBranchCount,
          failed,
          error: `บันทึกไม่สำเร็จ ${failed.length} รายการ: ${failed.slice(0, 5).map(f => `${f.sku} (${f.error})`).join(', ')}`,
        },
        { status: 503 },
      )
    }

    return NextResponse.json({ success: true, inserted, updated, removedBranchCount })
  }

  if (body?.updateNewPromaxxPrice === true) {
    const priceMap: unknown = body.priceMap
    if (!priceMap || typeof priceMap !== 'object' || Array.isArray(priceMap)) {
      return NextResponse.json({ success: false, error: 'Invalid New Promaxx price map' }, { status: 400 })
    }
    const entries = Object.entries(priceMap)
    if (!entries.length || entries.length > 300 || entries.some(([sku, price]) => !sku.trim() || typeof price !== 'number' || !Number.isFinite(price) || price < 0)) {
      return NextResponse.json({ success: false, error: 'New Promaxx requires 1–300 SKUs with valid nonnegative prices' }, { status: 400 })
    }

    const skuColumn = '"รหัสสินค้า (SKU NUMBER)"'
    const calculatedAt = new Date().toISOString()
    let updated = 0
    for (let offset = 0; offset < entries.length; offset += 10) {
      const results = await Promise.all(entries.slice(offset, offset + 10).map(async ([sku, price]) => {
        const { data, error } = await supabase.from('products')
          .update({ new_promaxx_price: price, new_promaxx_updated_at: calculatedAt }).eq(skuColumn, sku).select(skuColumn).maybeSingle()
        return error?.message ?? (data ? null : `SKU ${sku} was not updated`)
      }))
      updated += results.filter(error => error === null).length
      const error = results.find(error => error !== null)
      if (error) return NextResponse.json({ success: false, updated, error: `New Promaxx: ${error}` }, { status: 503 })
    }
    return NextResponse.json({ success: true, updated })
  }

  if (body?.availabilityBranch && Array.isArray(body.skus)) {
    const availabilityBranch = normalizeBranchName(body.availabilityBranch)
    if (!BRANCH_KEYS.includes(availabilityBranch as (typeof BRANCH_KEYS)[number])) {
      return NextResponse.json({ success: false, error: 'Invalid branch' })
    }

    // priceMap: SKU → grab price — ไม่ใช้แล้วในบล็อกนี้ (ย้ายไป updateBranchPrice handler)
    const skuSet: string[] = Array.from(new Set(body.skus.map((sku: any) => String(sku ?? '').trim()).filter(Boolean)))
    const skuSetSet = new Set(skuSet)
    const skuColumn = '"รหัสสินค้า (SKU NUMBER)"'
    const priceCol = `${availabilityBranch}_price`
    const CHUNK = 200

    // ดึงสินค้าทั้งหมดพร้อม branch ปัจจุบัน (paginate)
    const allProducts: any[] = []
    let from = 0
    while (true) {
      const { data, error } = await supabase
        .from('products')
        .select(`${skuColumn}, branch`)
        .range(from, from + 999)
      if (error) return NextResponse.json({ success: false, error: `fetch: ${error.message}` })
      allProducts.push(...(data || []))
      if (!data || data.length < 1000) break
      from += 1000
    }

    // สร้าง map SKU → branches ปัจจุบัน
    const branchMap = new Map<string, string[]>()
    for (const p of allProducts) {
      const sku = p['รหัสสินค้า (SKU NUMBER)']
      if (sku) branchMap.set(sku, parseBranches(p.branch))
    }

    const existingSkus = new Set(branchMap.keys())
    const missingBase = skuSet.filter(sku => !existingSkus.has(sku))

    // SKU ที่ต้องเพิ่ม branch (อยู่ใน CSV, มีใน DB, ยังไม่มี branch นี้)
    const toAdd = skuSet.filter(sku => {
      const b = branchMap.get(sku) || []
      return existingSkus.has(sku) && !b.includes(availabilityBranch)
    })

    // SKU ที่ต้องถอน branch (ไม่อยู่ใน CSV, มีใน DB, มี branch นี้อยู่)
    const toRemove = Array.from(existingSkus).filter(sku => {
      const b = branchMap.get(sku) || []
      return !skuSetSet.has(sku) && b.includes(availabilityBranch)
    })

    // จัดกลุ่มตาม new branch value เพื่อ bulk UPDATE รอบเดียวต่อกลุ่ม
    const addGroups = new Map<string, string[]>()
    for (const sku of toAdd) {
      const newVal = [...(branchMap.get(sku) || []), availabilityBranch].sort().join(',')
      if (!addGroups.has(newVal)) addGroups.set(newVal, [])
      addGroups.get(newVal)!.push(sku)
    }

    const removeGroups = new Map<string, string[]>()
    for (const sku of toRemove) {
      const newVal = (branchMap.get(sku) || []).filter(b => b !== availabilityBranch).sort().join(',')
      if (!removeGroups.has(newVal)) removeGroups.set(newVal, [])
      removeGroups.get(newVal)!.push(sku)
    }

    // UPDATE เพิ่ม branch
    for (const [newVal, skus] of addGroups) {
      for (let i = 0; i < skus.length; i += CHUNK) {
        const { error } = await supabase
          .from('products')
          .update({ branch: newVal })
          .in(skuColumn, skus.slice(i, i + CHUNK))
        if (error) return NextResponse.json({ success: false, error: `add: ${error.message}` })
      }
    }

    // UPDATE ถอน branch + เคลียร์ราคาสาขานั้น
    for (const [newVal, skus] of removeGroups) {
      for (let i = 0; i < skus.length; i += CHUNK) {
        const { error } = await supabase
          .from('products')
          .update({ branch: newVal || null, [priceCol]: null })
          .in(skuColumn, skus.slice(i, i + CHUNK))
        if (error) return NextResponse.json({ success: false, error: `remove: ${error.message}` })
      }
    }

    return NextResponse.json({
      success: true,
      syncedBranch: availabilityBranch,
      inserted: toAdd.length,
      deleted: toRemove.length,
      missingBase: missingBase.length
    })
  }

  // อัพเดทราคา Promaxx (updatePromaxxPrice) — รับ priceMap chunk จาก frontend
  if (body?.updatePromaxxPrice && body?.priceMap) {
    const priceMap: Record<string, number> = body.priceMap
    const skuColumn = '"รหัสสินค้า (SKU NUMBER)"'

    // update ทีละ SKU โดยใช้ upsert-style: group SKU ที่ราคาเท่ากันไว้ด้วยกัน
    // แต่ถ้าราคาต่างกันทุกตัว ให้ใช้ Promise.all เพื่อส่ง parallel (max 10 ต่อครั้ง)
    const entries = Object.entries(priceMap)
    const PARALLEL = 10
    for (let i = 0; i < entries.length; i += PARALLEL) {
      const batch = entries.slice(i, i + PARALLEL)
      const errors = await Promise.all(
        batch.map(([sku, price]) =>
          supabase
            .from('products')
            .update({ promaxx_price: Number(price) })
            .eq(skuColumn, sku)
            .then(({ error }) => error?.message ?? null)
        )
      )
      const firstError = errors.find(e => e !== null)
      if (firstError) return NextResponse.json({ success: false, error: `promaxx price: ${firstError}` })
    }

    return NextResponse.json({ success: true, updated: entries.length })
  }

  // อัพเดทราคาสาขา (updateBranchPrice) — รับ priceMap chunk จาก frontend
  if (body?.updateBranchPrice && body?.priceMap) {
    const branch = normalizeBranchName(body.updateBranchPrice)
    if (!BRANCH_KEYS.includes(branch as (typeof BRANCH_KEYS)[number])) {
      return NextResponse.json({ success: false, error: 'Invalid branch' })
    }
    const priceMap: Record<string, number> = body.priceMap
    const priceCol = `${branch}_price`
    const skuColumn = '"รหัสสินค้า (SKU NUMBER)"'

    // parallel update 10 SKU ต่อรอบ
    const entries = Object.entries(priceMap)
    const PARALLEL = 10
    for (let i = 0; i < entries.length; i += PARALLEL) {
      const batch = entries.slice(i, i + PARALLEL)
      const errors = await Promise.all(
        batch.map(([sku, price]) =>
          supabase
            .from('products')
            .update({ [priceCol]: Number(price) })
            .eq(skuColumn, sku)
            .then(({ error }) => error?.message ?? null)
        )
      )
      const firstError = errors.find(e => e !== null)
      if (firstError) return NextResponse.json({ success: false, error: `price update: ${firstError}` })
    }

    return NextResponse.json({ success: true, updated: entries.length })
  }

  // query by skus array (batch 300 per request to avoid Supabase limits)
  if (Array.isArray(body.skus)) {
    const chunkSize = 300
    const all: any[] = []
    for (let i = 0; i < body.skus.length; i += chunkSize) {
      const chunk = body.skus.slice(i, i + chunkSize)
      const { data, error } = await supabase
        .from('products')
        .select(PRODUCT_COLUMNS)
        .in('"รหัสสินค้า (SKU NUMBER)"', chunk)
      if (error) return NextResponse.json({ success: false, error: error.message })
      all.push(...(data || []))
    }
    return NextResponse.json({ success: true, products: aggregateProducts(all) })
  }

  // insert single product
  const { data, error } = await supabase
    .from('products')
    .insert([body])
    .select()
    .single()

  if (error) return NextResponse.json({ success: false, error: error.message })
  return NextResponse.json({ success: true, product: data })
}

export async function PUT(req: NextRequest) {
  const { rows } = await req.json()
  if (!rows || rows.length === 0) return NextResponse.json({ success: true, count: 0 })

  const results = await Promise.all(
    rows.map(async (row: any) => {
      const sku = row['รหัสสินค้า (SKU NUMBER)']
      const { 'รหัสสินค้า (SKU NUMBER)': _sku, ...updates } = row

      const { error: insertErr } = await supabase.from('products').insert(row)
      if (!insertErr) return null

      // unique violation → update existing row
      if (insertErr.code === '23505') {
        const { error: updateErr } = await supabase
          .from('products')
          .update(updates)
          .eq('"รหัสสินค้า (SKU NUMBER)"', sku)
        return updateErr ? updateErr.message : null
      }

      return insertErr.message
    })
  )

  const failed = results.find(r => r !== null)
  if (failed) return NextResponse.json({ success: false, error: failed })

  return NextResponse.json({ success: true, count: rows.length })
}

export async function PATCH(req: NextRequest) {
  const body = await req.json()
  const { sku, ...updates } = body

  const { error } = await supabase
    .from('products')
    .update(updates)
    .eq('"รหัสสินค้า (SKU NUMBER)"', sku)

  if (error) return NextResponse.json({ success: false, error: error.message })
  return NextResponse.json({ success: true })
}

export async function DELETE(req: NextRequest) {
  const body = await req.json()
  const sheet = body?.sheet
  const branch = body?.branch
  const deleteAll = body?.deleteAll

  // deleteAll requires a specific branch (not 'all')
  if (deleteAll) {
    if (!branch || branch === 'all') {
      return NextResponse.json({ success: false, error: 'กรุณาระบุสาขาที่ต้องการลบให้ถูกต้อง' })
    }

    const { data, error } = await supabase
      .from('products')
      .delete()
      .eq('branch', branch)
      .select('"รหัสสินค้า (SKU NUMBER)"')

    if (error) return NextResponse.json({ success: false, error: error.message })
    return NextResponse.json({ success: true, deleted: data?.length || 0 })
  }

  // delete by category — branch='all' means delete across all branches
  if (!sheet) {
    return NextResponse.json({ success: false, error: 'กรุณาระบุหมวดหมู่ที่ต้องการลบ' })
  }

  let q = supabase
    .from('products')
    .delete()
    .eq('"หมวดหมู่สินค้า (CATEGORIES)"', sheet)

  if (branch && branch !== 'all') {
    q = q.eq('branch', branch)
  }

  const { data, error } = await q.select('"รหัสสินค้า (SKU NUMBER)"')

  if (error) return NextResponse.json({ success: false, error: error.message })
  return NextResponse.json({ success: true, deleted: data?.length || 0 })
}

