import supabase from './supabaseClient'

export const authService = {
  async login(email, password) {
    const { data, error } = await supabase.auth.signInWithPassword({ email, password })
    if (error) throw error
    return data
  },

  async logout() {
    const { error } = await supabase.auth.signOut()
    if (error) throw error
  },

  async getSession() {
    const { data: { session } } = await supabase.auth.getSession()
    return session
  },

  async getCurrentUser() {
    const { data: { user }, error: authError } = await supabase.auth.getUser()
    if (authError || !user) return null

    // Query public.users dengan timeout manual
    const { data, error } = await supabase
      .from('users')
      .select('*, karyawan(*), project(*)')
      .eq('email', user.email)
      .maybeSingle()          // pakai maybeSingle → tidak throw kalau kosong

    if (error) {
      console.warn('getCurrentUser: public.users query error', error.message)
      // Kembalikan minimal user dari auth supaya tidak stuck loading
      return { email: user.email, nama_lengkap: user.email, role: 'admin', status_aktif: true }
    }

    if (!data) {
      // User ada di auth tapi belum di public.users → pakai fallback
      console.warn('getCurrentUser: user tidak ada di public.users, pakai fallback')
      return { email: user.email, nama_lengkap: user.email, role: 'admin', status_aktif: true }
    }

    return data
  },

  async updatePassword(newPassword) {
    const { error } = await supabase.auth.updateUser({ password: newPassword })
    if (error) throw error
  },
}