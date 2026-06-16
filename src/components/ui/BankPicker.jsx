// BankPicker — pilihan metode & bank pembayaran gaji
// Tampil sebagai grid kartu bank Indonesia dengan status koneksi API
import { useState, useEffect, useRef, useCallback, useLayoutEffect } from 'react'
import { createPortal } from 'react-dom'

// ── Daftar bank Indonesia + metode non-bank ───────────────────
const BANKS = [
  // Transfer bank
  { code: 'bca',     name: 'BCA',          fullName: 'Bank Central Asia',     color: '#0066AE', bg: '#EEF5FB', icon: '🏦', type: 'transfer', connected: true  },
  { code: 'bni',     name: 'BNI',          fullName: 'Bank Negara Indonesia',  color: '#F05A28', bg: '#FEF3EE', icon: '🏛️', type: 'transfer', connected: true  },
  { code: 'bri',     name: 'BRI',          fullName: 'Bank Rakyat Indonesia',  color: '#005BAC', bg: '#EEF4FC', icon: '🏦', type: 'transfer', connected: true  },
  { code: 'mandiri', name: 'Mandiri',       fullName: 'Bank Mandiri',           color: '#003D79', bg: '#EEF2F8', icon: '🏛️', type: 'transfer', connected: true  },
  { code: 'bsi',     name: 'BSI',          fullName: 'Bank Syariah Indonesia', color: '#006633', bg: '#EDF5EE', icon: '🕌', type: 'transfer', connected: false },
  { code: 'cimb',    name: 'CIMB Niaga',   fullName: 'CIMB Niaga',             color: '#AE0002', bg: '#FDEDF0', icon: '🏦', type: 'transfer', connected: false },
  { code: 'permata', name: 'Permata',       fullName: 'Bank Permata',           color: '#C8102E', bg: '#FDEEF1', icon: '💎', type: 'transfer', connected: false },
  { code: 'btn',     name: 'BTN',          fullName: 'Bank Tabungan Negara',   color: '#003087', bg: '#EEF1F9', icon: '🏠', type: 'transfer', connected: false },
  { code: 'danamon', name: 'Danamon',       fullName: 'Bank Danamon',           color: '#E30613', bg: '#FDEDF0', icon: '🏦', type: 'transfer', connected: false },
  { code: 'bjb',     name: 'BJB',          fullName: 'Bank Jabar Banten',      color: '#0E6B3A', bg: '#EDF5F0', icon: '🏦', type: 'transfer', connected: false },
  // Non-bank
  { code: 'tunai',   name: 'Tunai',        fullName: 'Pembayaran Tunai',       color: '#16A34A', bg: '#F0FDF4', icon: '💵', type: 'tunai',    connected: true  },
  { code: 'cek',     name: 'Cek/Giro',    fullName: 'Cek atau Bilyet Giro',   color: '#7C3AED', bg: '#F5F3FF', icon: '📄', type: 'cek',      connected: true  },
]

// Nilai yang dikirim ke parent — ikuti format lama: 'transfer', 'tunai', 'cek'
// Untuk bank spesifik: 'transfer_bca', 'transfer_bni', dst.
function toValue(bank) {
  if (bank.type === 'tunai') return 'tunai'
  if (bank.type === 'cek')   return 'cek'
  return `transfer_${bank.code}`
}

function fromValue(value) {
  if (!value || value === 'transfer') return BANKS.find(b => b.code === 'bca') // default BCA
  if (value === 'tunai') return BANKS.find(b => b.code === 'tunai')
  if (value === 'cek')   return BANKS.find(b => b.code === 'cek')
  const code = value.replace('transfer_', '')
  return BANKS.find(b => b.code === code) ?? BANKS.find(b => b.code === 'bca')
}

// ── Komponen utama ────────────────────────────────────────────
export default function BankPicker({ value, onChange, employeeBank }) {
  const selected = fromValue(value)
  const [showAll, setShowAll] = useState(false)

  const visible = showAll ? BANKS : BANKS.slice(0, 8)

  function select(bank) {
    onChange(toValue(bank))
  }

  return (
    <div className="space-y-3">
      <div className="flex items-center justify-between">
        <span className="text-sm font-semibold text-gray-700">Metode Pembayaran</span>
        {selected && (
          <span className="text-xs font-medium px-2 py-0.5 rounded-full"
            style={{ background: selected.bg, color: selected.color }}>
            {selected.connected ? '✓ Tersambung' : '○ Perlu Konfigurasi'}
          </span>
        )}
      </div>

      {/* Grid kartu bank */}
      <div className="grid grid-cols-4 gap-2">
        {visible.map(bank => {
          const isSel = selected?.code === bank.code
          return (
            <button
              key={bank.code}
              onClick={() => select(bank)}
              className={[
                'relative flex flex-col items-center gap-1.5 p-2.5 rounded-xl border-2 transition-all duration-150',
                'text-center focus:outline-none focus:ring-2 focus:ring-offset-1',
                isSel
                  ? 'shadow-md scale-[1.03]'
                  : 'border-gray-100 bg-white hover:border-gray-300 hover:shadow-sm',
              ].join(' ')}
              style={isSel ? {
                borderColor: bank.color,
                background: bank.bg,
                boxShadow: `0 4px 14px ${bank.color}30`,
                '--tw-ring-color': bank.color,
              } : {}}
              title={bank.fullName}
            >
              {/* Status dot */}
              <span
                className="absolute top-1.5 right-1.5 w-1.5 h-1.5 rounded-full"
                style={{ background: bank.connected ? '#22C55E' : '#D1D5DB' }}
              />
              {/* Icon */}
              <span className="text-xl leading-none">{bank.icon}</span>
              {/* Name */}
              <span className="text-[11px] font-bold leading-tight"
                style={{ color: isSel ? bank.color : '#374151' }}>
                {bank.name}
              </span>
            </button>
          )
        })}
      </div>

      {/* Show more toggle */}
      {!showAll && BANKS.length > 8 && (
        <button
          onClick={() => setShowAll(true)}
          className="w-full text-xs text-blue-600 hover:text-blue-800 font-medium py-1 flex items-center justify-center gap-1"
        >
          <span>Lihat semua bank ({BANKS.length - 8} lainnya)</span>
          <span>›</span>
        </button>
      )}

      {/* Selected detail */}
      {selected && (
        <div className="rounded-xl p-3 flex items-center gap-3 border"
          style={{ background: selected.bg, borderColor: `${selected.color}40` }}>
          <span className="text-2xl">{selected.icon}</span>
          <div className="flex-1 min-w-0">
            <p className="text-sm font-bold" style={{ color: selected.color }}>
              {selected.fullName}
            </p>
            {selected.type === 'transfer' && employeeBank ? (
              <p className="text-xs text-gray-500 truncate mt-0.5">
                Rek: <strong>{employeeBank.noRekening || '—'}</strong>
                {employeeBank.namaBank && ` · ${employeeBank.namaBank}`}
              </p>
            ) : selected.type === 'transfer' ? (
              <p className="text-xs text-gray-400 mt-0.5">
                Data rekening diambil dari profil karyawan
              </p>
            ) : null}
          </div>
          <div className="flex items-center gap-1 shrink-0">
            <span className={`w-2 h-2 rounded-full ${selected.connected ? 'bg-green-500' : 'bg-gray-300'}`} />
            <span className="text-xs font-medium"
              style={{ color: selected.connected ? '#16A34A' : '#9CA3AF' }}>
              {selected.connected ? 'API Aktif' : 'Konfigurasi'}
            </span>
          </div>
        </div>
      )}

      {/* Warning jika bank butuh konfigurasi */}
      {selected?.type === 'transfer' && !selected.connected && (
        <div className="text-xs text-amber-700 bg-amber-50 border border-amber-200 rounded-lg px-3 py-2 flex items-start gap-2">
          <span className="mt-0.5 shrink-0">⚠️</span>
          <span>
            <strong>{selected.fullName}</strong> belum terkonfigurasi API.
            Pembayaran akan dicatat manual. Hubungi admin untuk mengaktifkan integrasi bank.
          </span>
        </div>
      )}
    </div>
  )
}

// ── Dropdown selector (untuk form karyawan — selalu ke bawah via portal) ─────
export function BankDropdown({ value, onChange, placeholder = 'Pilih Bank...' }) {
  const [open, setOpen] = useState(false)
  const [pos, setPos] = useState(null)
  const ref = useRef(null)
  const BANKS_TRANSFER_COUNT = BANKS.filter(b => b.type === 'transfer').length

  const calcPos = useCallback(() => {
    if (!ref.current) return
    const r = ref.current.getBoundingClientRect()
    const listH = Math.min(BANKS_TRANSFER_COUNT * 44 + 10, 256)
    const spaceBelow = window.innerHeight - r.bottom - 8
    const top = spaceBelow >= listH || spaceBelow >= r.top
      ? r.bottom + 2
      : Math.max(8, r.top - listH - 2)
    setPos({ top, left: r.left, width: r.width })
  }, [BANKS_TRANSFER_COUNT])

  useLayoutEffect(() => {
    if (!open) { setPos(null); return }
    calcPos()
    window.addEventListener('scroll', calcPos, true)
    window.addEventListener('resize', calcPos)
    return () => {
      window.removeEventListener('scroll', calcPos, true)
      window.removeEventListener('resize', calcPos)
    }
  }, [open, calcPos])

  useEffect(() => {
    if (!open) return
    const close = e => { if (!ref.current?.contains(e.target)) setOpen(false) }
    document.addEventListener('mousedown', close)
    return () => document.removeEventListener('mousedown', close)
  }, [open])

  const transferBanks = BANKS.filter(b => b.type === 'transfer')
  const selected = transferBanks.find(b => b.name === value)

  return (
    <div ref={ref} className="relative">
      <button type="button" onClick={() => setOpen(o => !o)}
        className={[
          'w-full flex items-center gap-2.5 px-3 py-2.5 rounded-xl border text-sm transition-all',
          open ? 'border-blue-400 ring-2 ring-blue-500/20 bg-white' : 'border-gray-200 bg-white hover:border-gray-300',
        ].join(' ')}>
        {selected ? (
          <>
            <span className="text-lg leading-none">{selected.icon}</span>
            <span className="flex-1 text-left font-semibold" style={{ color: selected.color }}>{selected.name}</span>
            <span className="text-xs text-gray-400 truncate max-w-[120px]">{selected.fullName}</span>
            <span className="w-2 h-2 rounded-full shrink-0"
              style={{ background: selected.connected ? '#22C55E' : '#D1D5DB' }} />
          </>
        ) : (
          <span className="flex-1 text-left text-gray-400">{placeholder}</span>
        )}
        <svg className={`w-4 h-4 text-gray-400 shrink-0 transition-transform ${open ? 'rotate-180' : ''}`}
          viewBox="0 0 20 20" fill="currentColor">
          <path fillRule="evenodd" d="M5.23 7.21a.75.75 0 011.06.02L10 11.168l3.71-3.938a.75.75 0 111.08 1.04l-4.25 4.5a.75.75 0 01-1.08 0l-4.25-4.5a.75.75 0 01.02-1.06z" clipRule="evenodd" />
        </svg>
      </button>

      {open && pos && createPortal(
        <div style={{ position: 'fixed', top: pos.top, left: pos.left, width: pos.width, zIndex: 99999 }}
          className="bg-white border border-gray-200 rounded-xl shadow-2xl overflow-hidden">
          <div className="max-h-64 overflow-y-auto py-1">
            {transferBanks.map(bank => {
              const isSel = selected?.code === bank.code
              return (
                <button key={bank.code} type="button"
                  onClick={() => { onChange(bank.name); setOpen(false) }}
                  className={`w-full flex items-center gap-3 px-3 py-2.5 text-sm transition-colors
                    ${isSel ? 'bg-blue-50' : 'hover:bg-gray-50'}`}>
                  <span className="text-xl leading-none w-7 shrink-0 text-center">{bank.icon}</span>
                  <div className="flex-1 text-left min-w-0">
                    <p className="font-semibold leading-tight truncate" style={{ color: isSel ? bank.color : '#111827' }}>
                      {bank.name}
                    </p>
                    <p className="text-xs text-gray-400 truncate">{bank.fullName}</p>
                  </div>
                  <span className="w-2 h-2 rounded-full shrink-0"
                    style={{ background: bank.connected ? '#22C55E' : '#D1D5DB' }} />
                  {isSel && (
                    <svg className="w-4 h-4 shrink-0" style={{ color: bank.color }} viewBox="0 0 20 20" fill="currentColor">
                      <path fillRule="evenodd" d="M16.704 4.153a.75.75 0 01.143 1.052l-8 10.5a.75.75 0 01-1.127.075l-4.5-4.5a.75.75 0 011.06-1.06l3.894 3.893 7.48-9.817a.75.75 0 011.05-.143z" clipRule="evenodd" />
                    </svg>
                  )}
                </button>
              )
            })}
          </div>
        </div>,
        document.body
      )}
    </div>
  )
}

// ── Compact inline variant (untuk tabel / list item) ──────────
export function BankBadge({ value }) {
  const bank = fromValue(value)
  if (!bank) return <span className="text-gray-400 text-xs">—</span>
  return (
    <span className="inline-flex items-center gap-1 text-xs font-semibold px-2 py-0.5 rounded-full"
      style={{ background: bank.bg, color: bank.color }}>
      <span>{bank.icon}</span>
      <span>{bank.name}</span>
    </span>
  )
}
