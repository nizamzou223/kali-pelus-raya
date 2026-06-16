import { useState, useEffect, useCallback } from 'react'
import toast from 'react-hot-toast'
import { AlertTriangle, Package, TrendingDown, TrendingUp } from 'lucide-react'
import { Card, Table, PageHeader, SearchBar, DropdownSelect } from '../common'
import { inventoryService } from '../../services/inventoryService'
import { useProject } from '../../context/ProjectContext'
import { formatRupiah } from '../../utils/formatters'
import { syncBus } from '../../utils/syncBus'

const AUTO_REFRESH_MS = 45000

export default function MonitoringStok() {
  const { activeProject } = useProject()
  const [barang, setBarang] = useState([])
  const [loading, setLoading] = useState(true)
  const [search, setSearch] = useState('')
  const [filter, setFilter] = useState('all')

  const load = useCallback(async () => {
    if (!activeProject?.id) return
    setLoading(true)
    try {
      const data = await inventoryService.getBarang(activeProject.id)
      setBarang(data)
    } catch (e) { toast.error(e.message) } finally { setLoading(false) }
  }, [activeProject?.id])

  useEffect(() => { load() }, [load])

  useEffect(() => {
    const interval = setInterval(() => load(), AUTO_REFRESH_MS)
    return () => clearInterval(interval)
  }, [load])

  const filtered = barang.filter(b => {
    const matchSearch = b.nama_barang?.toLowerCase().includes(search.toLowerCase()) ||
      b.kode_barang?.toLowerCase().includes(search.toLowerCase())
    if (filter === 'kritis') return matchSearch && b.stok_saat_ini <= b.stok_minimal
    if (filter === 'aman') return matchSearch && b.stok_saat_ini > b.stok_minimal
    return matchSearch
  })

  const stokKritis = barang.filter(b => b.stok_saat_ini <= b.stok_minimal).length
  const totalNilai = barang.reduce((s, b) => s + (b.stok_saat_ini * parseFloat(b.harga_beli || 0)), 0)

  const getStokStatus = (b) => {
    if (b.stok_saat_ini === 0) return { label: 'Habis', color: 'bg-red-100 text-red-800' }
    if (b.stok_saat_ini <= b.stok_minimal) return { label: 'Kritis', color: 'bg-orange-100 text-orange-800' }
    if (b.stok_saat_ini <= b.stok_minimal * 2) return { label: 'Rendah', color: 'bg-yellow-100 text-yellow-800' }
    return { label: 'Aman', color: 'bg-green-100 text-green-800' }
  }

  if (!activeProject) return (
    <div className="flex items-center justify-center py-24 text-gray-400">
      <p>Pilih project terlebih dahulu</p>
    </div>
  )

  return (
    <div className="space-y-4">
      <PageHeader title="Monitoring Stok" subtitle={`${activeProject.nama_project} • Auto refresh 20 detik`} />

      <div className="grid grid-cols-4 gap-4">
        <div className="bg-blue-50 rounded-xl p-4 flex items-center gap-3">
          <Package size={24} className="text-blue-600" />
          <div><p className="text-xs text-blue-600">Total Item</p><p className="text-2xl font-bold text-blue-700">{barang.length}</p></div>
        </div>
        <div className="bg-red-50 rounded-xl p-4 flex items-center gap-3">
          <AlertTriangle size={24} className="text-red-600" />
          <div><p className="text-xs text-red-600">Stok Kritis</p><p className="text-2xl font-bold text-red-700">{stokKritis}</p></div>
        </div>
        <div className="bg-green-50 rounded-xl p-4 flex items-center gap-3">
          <TrendingUp size={24} className="text-green-600" />
          <div><p className="text-xs text-green-600">Stok Aman</p><p className="text-2xl font-bold text-green-700">{barang.length - stokKritis}</p></div>
        </div>
        <div className="bg-purple-50 rounded-xl p-4 flex items-center gap-3">
          <TrendingDown size={24} className="text-purple-600" />
          <div><p className="text-xs text-purple-600">Total Nilai</p><p className="text-base font-bold text-purple-700">{formatRupiah(totalNilai)}</p></div>
        </div>
      </div>

      {stokKritis > 0 && (
        <div className="bg-red-50 border border-red-200 rounded-xl p-4 flex items-center gap-3">
          <AlertTriangle size={20} className="text-red-600 flex-shrink-0" />
          <p className="text-sm text-red-700">
            <strong>{stokKritis} item</strong> memiliki stok di bawah batas minimal. Segera lakukan pengadaan.
          </p>
        </div>
      )}

      <Card>
        <div className="flex gap-3 mb-4">
          <div className="flex-1"><SearchBar value={search} onChange={setSearch} placeholder="Cari nama / kode barang..." /></div>
          <DropdownSelect
            value={filter}
            onChange={v => setFilter(v)}
            className="min-w-[140px]"
            options={[
              { value: 'all', label: 'Semua Status' },
              { value: 'kritis', label: 'Stok Kritis' },
              { value: 'aman', label: 'Stok Aman' },
            ]}
          />
        </div>
        <Table loading={loading} data={filtered} columns={[
          { header: 'Barang', render: r => (
            <div>
              <p className="font-medium">{r.nama_barang}</p>
              <p className="text-xs text-gray-400">{r.kode_barang} · {r.kategori_barang?.nama_kategori}</p>
            </div>
          )},
          { header: 'Stok Saat Ini', render: r => (
            <div className="flex items-center gap-2">
              <span className={`text-lg font-bold ${r.stok_saat_ini <= r.stok_minimal ? 'text-red-600' : 'text-green-600'}`}>
                {r.stok_saat_ini}
              </span>
              <span className="text-xs text-gray-400">{r.satuan_barang?.singkatan}</span>
            </div>
          )},
          { header: 'Stok Minimal', render: r => <span className="text-gray-500">{r.stok_minimal} {r.satuan_barang?.singkatan}</span> },
          { header: 'Persentase', render: r => {
            const pct = r.stok_minimal > 0 ? Math.min(100, Math.round(r.stok_saat_ini / r.stok_minimal * 100)) : 100
            return (
              <div className="w-24">
                <div className="flex justify-between text-xs mb-1"><span>{pct}%</span></div>
                <div className="h-2 bg-gray-200 rounded-full">
                  <div className={`h-2 rounded-full ${r.stok_saat_ini <= r.stok_minimal ? 'bg-red-500' : pct <= 150 ? 'bg-yellow-500' : 'bg-green-500'}`}
                    style={{ width: `${Math.min(100, pct)}%` }} />
                </div>
              </div>
            )
          }},
          { header: 'Nilai Stok', render: r => formatRupiah(r.stok_saat_ini * parseFloat(r.harga_beli || 0)) },
          { header: 'Status', render: r => { const s = getStokStatus(r); return <span className={`px-2 py-0.5 rounded-full text-xs font-medium ${s.color}`}>{s.label}</span> }},
        ]} />
      </Card>
    </div>
  )
}
