import { createContext, useContext, useState, useEffect, useRef } from 'react'
import supabase from '../services/supabaseClient'

const AuthContext = createContext(null)

export const AuthProvider = ({ children }) => {
  const [user, setUser] = useState(undefined)
  const [loading, setLoading] = useState(true)
  const userRef = useRef(null)
  const initDone = useRef(false)

  const fetchUser = async (supabaseUser) => {
    try {
      const { data } = await supabase
        .from('users')
        .select('*')
        .eq('email', supabaseUser.email)
        .maybeSingle()
      return data ?? {
        id: supabaseUser.id,
        email: supabaseUser.email,
        nama_lengkap: supabaseUser.user_metadata?.nama_lengkap || supabaseUser.email,
        role: 'admin',
        status_aktif: true,
      }
    } catch {
      return {
        id: supabaseUser.id,
        email: supabaseUser.email,
        nama_lengkap: supabaseUser.email,
        role: 'admin',
        status_aktif: true,
      }
    }
  }

  useEffect(() => {
    let mounted = true

    const init = async () => {
      try {
        // Cek session langsung dari storage dulu — ini yang paling reliable saat refresh
        const { data: { session } } = await supabase.auth.getSession()
        if (!mounted) return

        if (session?.user) {
          const userData = await fetchUser(session.user)
          if (mounted) {
            userRef.current = userData
            setUser(userData)
          }
        } else {
          if (mounted) {
            userRef.current = null
            setUser(null)
          }
        }
      } catch (e) {
        console.error('Auth init error:', e)
        if (mounted) setUser(null)
      } finally {
        if (mounted) {
          initDone.current = true
          setLoading(false)
        }
      }
    }

    init()

    // Listener hanya untuk update setelah login/logout — bukan untuk init
    const { data: { subscription } } = supabase.auth.onAuthStateChange(async (event, session) => {
      if (!mounted || !initDone.current) return

      if (event === 'SIGNED_IN' && session?.user) {
        const userData = await fetchUser(session.user)
        if (mounted) { userRef.current = userData; setUser(userData) }
      } else if (event === 'SIGNED_OUT') {
        if (mounted) { userRef.current = null; setUser(null) }
      } else if (event === 'TOKEN_REFRESHED' && session?.user && !userRef.current) {
        const userData = await fetchUser(session.user)
        if (mounted) { userRef.current = userData; setUser(userData) }
      }
    })

    const timeout = setTimeout(() => {
      if (mounted && !initDone.current) {
        initDone.current = true
        setLoading(false)
      }
    }, 8000)

    return () => {
      mounted = false
      clearTimeout(timeout)
      subscription.unsubscribe()
    }
  }, [])

  const login = async (email, password) => {
    const { data, error } = await supabase.auth.signInWithPassword({ email, password })
    if (error) {
      // Translate Supabase error messages to Indonesian
      const msg = error.message?.toLowerCase() || ''
      if (msg.includes('invalid') || msg.includes('credentials') || msg.includes('wrong')) {
        throw new Error('Email atau password salah. Periksa kembali dan coba lagi.')
      } else if (msg.includes('email not confirmed')) {
        throw new Error('Email belum dikonfirmasi. Periksa inbox email Anda.')
      } else if (msg.includes('too many requests') || msg.includes('rate limit')) {
        throw new Error('Terlalu banyak percobaan login. Tunggu beberapa menit.')
      } else if (msg.includes('network') || msg.includes('fetch')) {
        throw new Error('Koneksi gagal. Periksa internet Anda.')
      } else if (msg.includes('user not found') || msg.includes('no user')) {
        throw new Error('Akun dengan email ini tidak ditemukan.')
      } else {
        throw new Error('Login gagal. Silakan coba lagi.')
      }
    }
    return data
  }

  const logout = async () => {
    userRef.current = null
    setUser(null)
    await supabase.auth.signOut()
  }

  const isAdmin  = () => user?.role === 'admin'
  const isHR     = () => ['admin', 'hr'].includes(user?.role)
  const isMandor = () => ['admin', 'hr', 'mandor'].includes(user?.role)

  return (
    <AuthContext.Provider value={{ user, loading, login, logout, isAdmin, isHR, isMandor }}>
      {children}
    </AuthContext.Provider>
  )
}

export const useAuth = () => {
  const ctx = useContext(AuthContext)
  if (!ctx) throw new Error('useAuth must be used within AuthProvider')
  return ctx
}

export default AuthContext
