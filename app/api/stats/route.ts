import { supabase } from '../../../lib/supabase'
import { NextResponse, NextRequest } from 'next/server'

export async function GET(req: NextRequest) {
  const { searchParams } = new URL(req.url)
  const branch = searchParams.get('branch')

  let q = supabase.from('products').select('"หมวดหมู่สินค้า (CATEGORIES)"')
  if (branch && branch !== 'all') {
    q = q.eq('branch', branch)
  }

  const { data, error } = await q
  if (error) return NextResponse.json({ success: false, error: error.message })

  const categoryCount: Record<string, number> = {}
  data.forEach((p: any) => {
    const cat = p['หมวดหมู่สินค้า (CATEGORIES)'] || 'ไม่ระบุ'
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
