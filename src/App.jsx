import { useState, useEffect, useRef } from 'react'
import { BrowserRouter, Routes, Route, Navigate, useLocation } from 'react-router-dom'
import { Toaster } from 'react-hot-toast'
import { AuthProvider } from './context/AuthContext'
import { ProjectProvider } from './context/ProjectContext'
import { ThemeProvider } from './context/ThemeContext'
import { LanguageProvider } from './context/LanguageContext'
import ProtectedRoute from './components/auth/ProtectedRoute'
import LoginPage from './components/auth/LoginPage'
import { Sidebar, Navbar } from './components/common'

import DashboardCorporate from './components/dashboard/DashboardCorporate'
import { DepartemenList, JabatanList } from './components/masterdata/DepartemenJabatan'
import KaryawanList from './components/masterdata/KaryawanList'
import { ProjectList, QRCodeGenerator } from './components/masterdata/ProjectList'
import PresensiList from './components/penggajian/PresensiList'
import LemburList from './components/penggajian/LemburList'
import KasbonList from './components/penggajian/KasbonList'
import GajiMingguan from './components/penggajian/GajiMingguan'
import GajiBulanan from './components/penggajian/GajiBulanan'
import PembayaranOtomatis from './components/penggajian/PembayaranOtomatis'
import BarangList from './components/inventaris/BarangList'
import StokMasuk from './components/inventaris/StokMasuk'
import StokKeluar from './components/inventaris/StokKeluar'
import PermintaanBarang from './components/inventaris/PermintaanBarang'
import ReturBarang from './components/inventaris/ReturBarang'
import MonitoringStok from './components/inventaris/MonitoringStok'
import LaporanProject from './components/laporan/LaporanProject'
import LaporanKaryawan from './components/laporan/LaporanKaryawan'
import LaporanRingkasan from './components/laporan/LaporanRingkasan'
import LaporanInventaris from './components/laporan/LaporanInventaris'
import { UserList, AuditLog } from './components/pengaturan/UserAudit'
import MandorManagement from './components/pengaturan/MandorManagement'
import ProfilePage from './components/profile/ProfilePage'
import './styles/globals.css'

// ─── Daftar semua route ──────────────────────────────────────────────────────
const ROUTES = [
  { path: '/',                              component: DashboardCorporate },
  { path: '/master/departemen',             component: DepartemenList },
  { path: '/master/jabatan',               component: JabatanList },
  { path: '/master/karyawan',              component: KaryawanList },
  { path: '/master/project',               component: ProjectList },
  { path: '/master/qrcode',               component: QRCodeGenerator },
  { path: '/penggajian/presensi',          component: PresensiList },
  { path: '/penggajian/lembur',            component: LemburList },
  { path: '/penggajian/kasbon',            component: KasbonList },
  { path: '/penggajian/gaji-mingguan',     component: GajiMingguan },
  { path: '/penggajian/gaji-bulanan',      component: GajiBulanan },
  { path: '/penggajian/pembayaran',        component: PembayaranOtomatis },
  { path: '/inventaris/barang',            component: BarangList },
  { path: '/inventaris/stok-masuk',        component: StokMasuk },
  { path: '/inventaris/stok-keluar',       component: StokKeluar },
  { path: '/inventaris/permintaan',        component: PermintaanBarang },
  { path: '/inventaris/retur',             component: ReturBarang },
  { path: '/inventaris/monitoring',        component: MonitoringStok },
  { path: '/laporan/ringkasan',            component: LaporanRingkasan },
  { path: '/laporan/project',              component: LaporanProject },
  { path: '/laporan/karyawan',             component: LaporanKaryawan },
  { path: '/laporan/inventaris',           component: LaporanInventaris },
  { path: '/pengaturan/users',             component: UserList },
  { path: '/pengaturan/mandor-accounts',   component: MandorManagement },
  { path: '/pengaturan/audit-log',         component: AuditLog },
  { path: '/profile',                      component: ProfilePage },
]

// ─── KeepAlive: mount halaman sekali, hide/show via CSS ──────────────────────
// Komponen tidak pernah unmount → tidak ada re-fetch saat pindah tab
function KeepAlivePages() {
  const location = useLocation()
  const mountedRef = useRef(new Set())

  // Tentukan path aktif — fallback ke '/' jika tidak ada yang cocok
  const activePath = ROUTES.some(r => r.path === location.pathname)
    ? location.pathname
    : null

  // Tandai halaman yang sudah pernah dikunjungi (perlu di-mount)
  if (activePath) mountedRef.current.add(activePath)

  return (
    <>
      {ROUTES.map(({ path, component: Component }) => {
        // Hanya render halaman yang sudah pernah dikunjungi atau aktif sekarang
        if (!mountedRef.current.has(path)) return null
        const isActive = path === activePath
        return (
          <div
            key={path}
            style={{ display: isActive ? 'contents' : 'none' }}
            aria-hidden={!isActive}
          >
            <Component />
          </div>
        )
      })}
      {/* Redirect jika path tidak dikenal */}
      {!activePath && <Navigate to="/" replace />}
    </>
  )
}

// ─── Sidebar persistence ─────────────────────────────────────────────────────
function usePersistedSidebar() {
  const [open, setOpen] = useState(() => {
    if (typeof window === 'undefined') return false
    const saved = localStorage.getItem('sidebar_open')
    if (saved !== null) return saved === 'true'
    return window.innerWidth >= 1024
  })
  const set = (val) => {
    const resolved = typeof val === 'function' ? val(open) : val
    setOpen(resolved)
    localStorage.setItem('sidebar_open', String(resolved))
  }
  return [open, set]
}

// ─── Layout ──────────────────────────────────────────────────────────────────
function AppLayout() {
  const [sidebarOpen, setSidebarOpen] = usePersistedSidebar()
  const [isDesktop, setIsDesktop] = useState(
    () => typeof window !== 'undefined' && window.innerWidth >= 1024
  )

  useEffect(() => {
    const handleResize = () => {
      const desktop = window.innerWidth >= 1024
      setIsDesktop(desktop)
      const saved = localStorage.getItem('sidebar_open')
      if (desktop && saved === null) setSidebarOpen(true)
    }
    window.addEventListener('resize', handleResize)
    return () => window.removeEventListener('resize', handleResize)
  }, [])

  // Refresh data saat tab browser kembali aktif (bukan saat navigasi biasa)
  useEffect(() => {
    let lastRefresh = 0
    const COOLDOWN_MS = 15_000

    const refresh = () => {
      const now = Date.now()
      if (now - lastRefresh < COOLDOWN_MS) return
      lastRefresh = now
      window.dispatchEvent(new Event('dataRefreshed'))
    }

    const onVisibility = () => { if (document.visibilityState === 'visible') refresh() }
    document.addEventListener('visibilitychange', onVisibility)
    window.addEventListener('focus', refresh)
    return () => {
      document.removeEventListener('visibilitychange', onVisibility)
      window.removeEventListener('focus', refresh)
    }
  }, [])

  return (
    <div className="flex h-screen overflow-hidden bg-gray-50">
      {sidebarOpen && (
        <div
          className="fixed inset-0 z-20 bg-black/40 backdrop-blur-sm lg:hidden"
          onClick={() => setSidebarOpen(false)}
        />
      )}
      <Sidebar isOpen={sidebarOpen} onClose={() => setSidebarOpen(false)} onToggle={() => setSidebarOpen(v => !v)} />
      <div
        className="flex-1 flex flex-col min-w-0 overflow-hidden transition-all duration-300 ease-[cubic-bezier(0.22,1,0.36,1)]"
        style={{ marginLeft: isDesktop && sidebarOpen ? '256px' : '0' }}
      >
        <Navbar onMenuToggle={() => setSidebarOpen(v => !v)} sidebarOpen={sidebarOpen} />
        <main className="flex-1 overflow-y-auto p-4 lg:p-6">
          <KeepAlivePages />
        </main>
      </div>
    </div>
  )
}

// ─── Root ─────────────────────────────────────────────────────────────────────
export default function App() {
  return (
    <BrowserRouter future={{ v7_startTransition: true, v7_relativeSplatPath: true }}>
      <ThemeProvider>
      <LanguageProvider>
      <AuthProvider>
        <ProjectProvider>
          <Toaster
            position="top-right"
            toastOptions={{
              duration: 3500,
              style: { fontSize: '13px', borderRadius: '12px', boxShadow: '0 8px 32px rgba(0,0,0,0.12)' },
              success: { style: { background: '#f0fdf4', border: '1px solid #bbf7d0', color: '#15803d' }, iconTheme: { primary: '#16a34a', secondary: '#f0fdf4' } },
              error: { style: { background: '#fef2f2', border: '1px solid #fecaca', color: '#dc2626' }, iconTheme: { primary: '#dc2626', secondary: '#fef2f2' } },
            }}
          />
          <Routes>
            <Route path="/login" element={<LoginPage />} />
            <Route path="/*" element={
              <ProtectedRoute>
                <AppLayout />
              </ProtectedRoute>
            } />
          </Routes>
        </ProjectProvider>
      </AuthProvider>
      </LanguageProvider>
      </ThemeProvider>
    </BrowserRouter>
  )
}