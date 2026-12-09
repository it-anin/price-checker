import { supabase } from '../../../lib/supabase'
import { NextResponse, NextRequest } from 'next/server'

export async function GET(req: NextRequest) {
  const { searchParams } = new URL(req.url)
  const branch = searchParams.get('branch')

  const data: Array<Record<string, unknown>> = []
  for (let from = 0; ; from += 1000) {
    let q = supabase.from('products').select('"หมวดหมู่สินค้า (CATEGORIES)"')
    if (branch && branch !== 'all') {
      q = q.eq('branch', branch)
    }
    const { data: page, error } = await q.order('"รหัสสินค้า (SKU NUMBER)"').range(from, from + 999)
    if (error) return NextResponse.json({ success: false, error: error.message })
    data.push(...((page || []) as unknown as Array<Record<string, unknown>>))
    if (!page || page.length < 1000) break
  }

  const categoryCount: Record<string, number> = {}
  data.forEach(p => {
    const cat = String(p['หมวดหมู่สินค้า (CATEGORIES)'] || 'ไม่ระบุ')
    categoryCount[cat] = (categoryCount[cat] || 0) + 1
  })

  const sheets = Object.entries(categoryCount).map(([name, count]) => ({ name, count }))

  // Newest R05.105 save across all products. A read error (for example before the
  // migration adds the column) must not hide the category summary.
  const { data: latest, error: latestError } = await supabase
    .from('products')
    .select('new_promaxx_updated_at')
    .not('new_promaxx_updated_at', 'is', null)
    .order('new_promaxx_updated_at', { ascending: false })
    .limit(1)

  return NextResponse.json({
    success: true,
    totalProducts: data.length,
    sheets,
    newPromaxxUpdatedAt: latestError ? null : (latest?.[0]?.new_promaxx_updated_at ?? null),
  })
}
