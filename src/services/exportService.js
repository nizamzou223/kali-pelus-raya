import { formatRupiah, formatTanggal } from '../utils/formatters'

const BULAN_NAMES = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember']
const RUPIAH_FMT  = '"Rp "#,##0'
const COL_BLUE    = '1D4ED8'
const COL_WHITE   = 'FFFFFF'
const COL_AMBER   = 'FEF3C7'
const COL_AMBER2  = 'D97706'
const COL_STRIPE  = 'F0F9FF'
const COL_INDIGO  = 'DBEAFE'
const COL_IND_TXT = '1E3A8A'
const COL_GREEN   = '065F46'
const COL_GRNBG   = 'D1FAE5'

function hdrStyle(color = COL_BLUE) {
  return { font: { bold: true, color: { rgb: COL_WHITE }, sz: 10 }, fill: { fgColor: { rgb: color } }, alignment: { horizontal: 'center', vertical: 'center', wrapText: true }, border: { bottom: { style: 'medium', color: { rgb: color } } } }
}
function golStyle() { return { font: { bold: true, color: { rgb: COL_IND_TXT } }, fill: { fgColor: { rgb: COL_INDIGO } } } }
function totStyle() { return { font: { bold: true }, fill: { fgColor: { rgb: COL_AMBER } } } }
function rowStyle(isEven) { return { fill: { fgColor: { rgb: isEven ? COL_STRIPE : COL_WHITE } } } }

function applyHdr(ws, rowIdx, cols) {
  cols.forEach((col, c) => {
    const a = XLSX_encode(ws, rowIdx, c)
    if (!ws[a]) ws[a] = { v: col.h }
    ws[a].s = hdrStyle()
  })
}

function XLSX_encode(ws, r, c) {
  // just return address string
  return String.fromCharCode(65 + c) + (r + 1)
}

function encode(r, c) {
  if (c < 26) return String.fromCharCode(65 + c) + (r + 1)
  return String.fromCharCode(64 + Math.floor(c / 26)) + String.fromCharCode(65 + (c % 26)) + (r + 1)
}

// Helper: build per-golongan body rows with section headers for jsPDF autoTable
function buildPDFBodyWithGolongan(data, colsFn, groupKey) {
  const sorted = [...data].sort((a, b) => {
    const gA = a.karyawan?.jabatan?.nama_jabatan || ''
    const gB = b.karyawan?.jabatan?.nama_jabatan || ''
    return gA !== gB ? gA.localeCompare(gB) : (a.karyawan?.nama_karyawan||'').localeCompare(b.karyawan?.nama_karyawan||'')
  })
  const body = []
  const sectionRows = new Set()
  let prevGol = null, idx = 0
  sorted.forEach(r => {
    const gol = r.karyawan?.jabatan?.nama_jabatan || 'Tanpa Golongan'
    if (gol !== prevGol) {
      sectionRows.add(body.length)
      body.push([`  ${gol.toUpperCase()}`, ...Array(colsFn.length - 1).fill('')])
      prevGol = gol
    }
    body.push(colsFn.map(c => c.fn(r, ++idx)))
  })
  return { body, sectionRows }
}

export const exportService = {

  // ── GAJI MINGGUAN per Golongan + per Project ─────────────────────────────
  async exportGajiMingguanPerProject(data, projectName, periode) {
    const XLSX = await import('xlsx')

    const cols = [
      { h: 'No',           w: 6,  fn: (r, i) => i + 1 },
      { h: 'ID Karyawan',  w: 14, fn: r => r.karyawan?.id_karyawan || '-' },
      { h: 'Nama',         w: 24, fn: r => r.karyawan?.nama_karyawan },
      { h: 'Golongan',     w: 20, fn: r => r.karyawan?.jabatan?.nama_jabatan || '-' },
      { h: 'Hari Hadir',   w: 12, fn: r => parseInt(r.total_hari_hadir || 0) },
      { h: 'Gaji Pokok',   w: 18, fn: r => parseFloat(r.total_gaji_pokok || 0), rp: true },
      { h: 'Uang Makan',   w: 16, fn: r => parseFloat(r.total_uang_makan || 0), rp: true },
      { h: 'Transport',    w: 16, fn: r => parseFloat(r.total_uang_transport || 0), rp: true },
      { h: 'Lembur',       w: 16, fn: r => parseFloat(r.total_uang_lembur || 0), rp: true },
      { h: 'Luar Kota',    w: 16, fn: r => parseFloat(r.project_details?._upah_luar_kota || 0), rp: true },
      { h: 'Kasbon Potong',w: 16, fn: r => parseFloat(r.total_potongan_kasbon || 0), rp: true },
      { h: 'Gaji Bersih',  w: 18, fn: r => parseFloat(r.gaji_bersih || 0), rp: true },
      { h: 'Status',       w: 12, fn: r => r.status },
    ]

    const wb = XLSX.utils.book_new()

    // Sheet 1: Rekap per Golongan
    const byGol = {}
    data.forEach(r => {
      const g = r.karyawan?.jabatan?.nama_jabatan || 'Tanpa Golongan'
      if (!byGol[g]) byGol[g] = []
      byGol[g].push(r)
    })
    const recapCols = [
      { h: 'Golongan',     w: 28 },
      { h: 'Karyawan',     w: 12 },
      { h: 'Total Hari',   w: 12 },
      { h: 'Total Lembur', w: 18 },
      { h: 'Luar Kota',    w: 16 },
      { h: 'Gaji Bersih',  w: 22 },
    ]
    const recapData = [
      [`PT Kali Pelus — Rekap Gaji Mingguan`],
      [`Project: ${projectName}  |  Periode: ${periode}`],
      [`Dicetak: ${new Date().toLocaleString('id-ID')}`],
      [],
      recapCols.map(c => c.h),
    ]
    let gTot = 0, gHari = 0, gKar = 0, gLembur = 0, gLuarKota = 0
    Object.entries(byGol).sort(([a],[b]) => a.localeCompare(b)).forEach(([gol, rows]) => {
      const tot  = rows.reduce((s,r) => s + parseFloat(r.gaji_bersih || 0), 0)
      const hari = rows.reduce((s,r) => s + parseInt(r.total_hari_hadir || 0), 0)
      const lmb  = rows.reduce((s,r) => s + parseFloat(r.total_uang_lembur || 0), 0)
      const lk   = rows.reduce((s,r) => s + parseFloat(r.project_details?._upah_luar_kota || 0), 0)
      recapData.push([gol, rows.length, hari, lmb, lk, tot])
      gTot += tot; gHari += hari; gKar += rows.length; gLembur += lmb; gLuarKota += lk
    })
    recapData.push(['TOTAL', gKar, gHari, gLembur, gLuarKota, gTot])

    const wsR = XLSX.utils.aoa_to_sheet(recapData)
    wsR['!cols'] = recapCols.map(c => ({ wch: c.w }))
    const hdrR = 4
    recapCols.forEach((_, c) => {
      const a = encode(hdrR, c)
      if (!wsR[a]) wsR[a] = { v: recapCols[c].h }
      wsR[a].s = hdrStyle()
    })
    for (let row = hdrR + 1; row < recapData.length; row++) {
      const isTot = recapData[row][0] === 'TOTAL'
      ;[3, 4, 5].forEach(c => {
        const a = encode(row, c)
        if (wsR[a]) {
          wsR[a].z = RUPIAH_FMT
          wsR[a].s = isTot ? totStyle() : rowStyle(row % 2 === 0)
        }
      })
      if (isTot) {
        [0,1,2].forEach(c => { const a = encode(row,c); if (wsR[a]) wsR[a].s = totStyle() })
      }
    }
    wsR['!merges'] = [{ s:{r:0,c:0}, e:{r:0,c:recapCols.length-1} }]
    if (wsR['A1']) wsR['A1'].s = { font: { bold: true, sz: 13 }, fill: { fgColor: { rgb: 'EFF6FF' } } }
    XLSX.utils.book_append_sheet(wb, wsR, 'Rekap Golongan')

    // Sheet 2: Detail per karyawan diurutkan per Golongan
    const sorted = [...data].sort((a, b) => {
      const gA = a.karyawan?.jabatan?.nama_jabatan || ''
      const gB = b.karyawan?.jabatan?.nama_jabatan || ''
      return gA !== gB ? gA.localeCompare(gB) : (a.karyawan?.nama_karyawan||'').localeCompare(b.karyawan?.nama_karyawan||'')
    })
    const detData = [
      [`PT Kali Pelus — Detail Gaji Mingguan`],
      [`Project: ${projectName}  |  Periode: ${periode}`],
      [`Dicetak: ${new Date().toLocaleString('id-ID')}`],
      [],
      cols.map(c => c.h),
    ]
    let prevGol = null, rowNum = 0
    sorted.forEach(r => {
      const gol = r.karyawan?.jabatan?.nama_jabatan || 'Tanpa Golongan'
      if (gol !== prevGol) {
        detData.push([`── ${gol.toUpperCase()} ──`, ...Array(cols.length - 1).fill('')])
        prevGol = gol
      }
      detData.push(cols.map(c => c.fn(r, ++rowNum)))
    })
    const totRow = cols.map((c, ci) => {
      if (ci === 0) return 'TOTAL'
      if (c.rp) return data.reduce((s, r) => s + parseFloat(c.fn(r, 0) || 0), 0)
      if (c.h === 'Hari Hadir') return data.reduce((s, r) => s + parseInt(c.fn(r, 0) || 0), 0)
      return ''
    })
    detData.push(totRow)

    const wsD = XLSX.utils.aoa_to_sheet(detData)
    wsD['!cols'] = cols.map(c => ({ wch: c.w }))
    const hdrD = 4
    cols.forEach((col, c) => {
      const a = encode(hdrD, c)
      if (!wsD[a]) wsD[a] = { v: col.h }
      wsD[a].s = hdrStyle()
    })
    for (let row = hdrD + 1; row < detData.length; row++) {
      const isGol = typeof detData[row][0] === 'string' && detData[row][0].startsWith('──')
      const isTot = detData[row][0] === 'TOTAL'
      cols.forEach((col, c) => {
        const a = encode(row, c)
        if (!wsD[a]) return
        if (isGol) { wsD[a].s = golStyle() }
        else if (isTot) { wsD[a].s = totStyle(); if (col.rp) wsD[a].z = RUPIAH_FMT }
        else { wsD[a].s = rowStyle((row - hdrD) % 2 === 0); if (col.rp) wsD[a].z = RUPIAH_FMT }
      })
    }
    wsD['!merges'] = [{ s:{r:0,c:0}, e:{r:0,c:cols.length-1} }]
    if (wsD['A1']) wsD['A1'].s = { font: { bold: true, sz: 13 }, fill: { fgColor: { rgb: 'EFF6FF' } } }
    XLSX.utils.book_append_sheet(wb, wsD, 'Detail Karyawan')

    XLSX.writeFile(wb, `gaji-mingguan-${projectName.replace(/\s+/g,'-')}-${new Date().toISOString().slice(0,10)}.xlsx`)
  },

  // ── GAJI BULANAN per Golongan ─────────────────────────────────────────────
  async exportGajiBulananPerGolongan(data, bulan, tahun) {
    const XLSX     = await import('xlsx')
    const bulanStr = BULAN_NAMES[parseInt(bulan) - 1] || String(bulan)
    const wb       = XLSX.utils.book_new()

    const cols = [
      { h: 'No',           w: 6,  fn: (r, i) => i + 1 },
      { h: 'ID',           w: 14, fn: r => r.karyawan?.id_karyawan || '-' },
      { h: 'Nama',         w: 24, fn: r => r.karyawan?.nama_karyawan },
      { h: 'Golongan',     w: 20, fn: r => r.karyawan?.jabatan?.nama_jabatan || '-' },
      { h: 'Hari Hadir',   w: 12, fn: r => parseInt(r.total_hari_hadir || 0) },
      { h: 'Lembur',       w: 16, fn: r => parseFloat(r.total_uang_lembur || 0), rp: true },
      { h: 'Kasbon Potong',w: 16, fn: r => parseFloat(r.total_kasbon_potong || 0), rp: true },
      { h: 'Gaji Bersih',  w: 18, fn: r => parseFloat(r.total_gaji_bersih || 0), rp: true },
    ]

    // Group by golongan
    const byGol = {}
    data.forEach(r => {
      const g = r.karyawan?.jabatan?.nama_jabatan || 'Tanpa Golongan'
      if (!byGol[g]) byGol[g] = []
      byGol[g].push(r)
    })

    // Sheet 1: Rekap per Golongan
    const recapCols = [
      { h: 'Golongan',     w: 28 },
      { h: 'Karyawan',     w: 14 },
      { h: 'Total Hari',   w: 14 },
      { h: 'Gaji Bersih',  w: 22 },
    ]
    const recapData = [
      [`PT Kali Pelus — Rekap Gaji ${bulanStr} ${tahun}`],
      [`Dicetak: ${new Date().toLocaleString('id-ID')}`],
      [],
      recapCols.map(c => c.h),
    ]
    let gTot = 0, gHari = 0, gKar = 0
    Object.entries(byGol).sort(([a],[b]) => a.localeCompare(b)).forEach(([gol, rows]) => {
      const tot  = rows.reduce((s,r) => s + parseFloat(r.total_gaji_bersih || 0), 0)
      const hari = rows.reduce((s,r) => s + parseInt(r.total_hari_hadir || 0), 0)
      recapData.push([gol, rows.length, hari, tot])
      gTot += tot; gHari += hari; gKar += rows.length
    })
    recapData.push(['TOTAL', gKar, gHari, gTot])

    const wsR = XLSX.utils.aoa_to_sheet(recapData)
    wsR['!cols'] = recapCols.map(c => ({ wch: c.w }))
    const hdrR = 3
    recapCols.forEach((_, c) => {
      const a = encode(hdrR, c)
      if (!wsR[a]) wsR[a] = { v: recapCols[c].h }
      wsR[a].s = hdrStyle()
    })
    for (let row = hdrR + 1; row < recapData.length; row++) {
      const isTot = recapData[row][0] === 'TOTAL'
      const a = encode(row, 3)
      if (wsR[a]) { wsR[a].z = RUPIAH_FMT; wsR[a].s = isTot ? totStyle() : rowStyle(row % 2 === 0) }
      if (isTot) { [0,1,2].forEach(c => { const b = encode(row,c); if (wsR[b]) wsR[b].s = totStyle() }) }
    }
    wsR['!merges'] = [{ s:{r:0,c:0}, e:{r:0,c:3} }]
    if (wsR['A1']) wsR['A1'].s = { font:{bold:true,sz:13}, fill:{fgColor:{rgb:'EFF6FF'}} }
    XLSX.utils.book_append_sheet(wb, wsR, 'Rekap Golongan')

    // Sheet 2: Detail per karyawan
    const sorted = [...data].sort((a,b) => {
      const gA = a.karyawan?.jabatan?.nama_jabatan || ''
      const gB = b.karyawan?.jabatan?.nama_jabatan || ''
      return gA !== gB ? gA.localeCompare(gB) : (a.karyawan?.nama_karyawan||'').localeCompare(b.karyawan?.nama_karyawan||'')
    })
    const detData = [
      [`PT Kali Pelus — Detail Gaji ${bulanStr} ${tahun}`],
      [`Dicetak: ${new Date().toLocaleString('id-ID')}`],
      [],
      cols.map(c => c.h),
    ]
    let prevGol = null, rowNum = 0
    sorted.forEach(r => {
      const gol = r.karyawan?.jabatan?.nama_jabatan || 'Tanpa Golongan'
      if (gol !== prevGol) {
        detData.push([`── ${gol.toUpperCase()} ──`, ...Array(cols.length - 1).fill('')])
        prevGol = gol
      }
      detData.push(cols.map(c => c.fn(r, ++rowNum)))
    })
    const totRow = cols.map((c, ci) => {
      if (ci === 0) return 'TOTAL'
      if (c.rp) return data.reduce((s, r) => s + parseFloat(c.fn(r,0) || 0), 0)
      if (c.h === 'Hari Hadir') return data.reduce((s,r) => s + parseInt(c.fn(r,0) || 0), 0)
      return ''
    })
    detData.push(totRow)

    const wsD = XLSX.utils.aoa_to_sheet(detData)
    wsD['!cols'] = cols.map(c => ({ wch: c.w }))
    const hdrD = 3
    cols.forEach((col, c) => {
      const a = encode(hdrD, c)
      if (!wsD[a]) wsD[a] = { v: col.h }
      wsD[a].s = hdrStyle()
    })
    for (let row = hdrD + 1; row < detData.length; row++) {
      const isGol = typeof detData[row][0] === 'string' && detData[row][0].startsWith('──')
      const isTot = detData[row][0] === 'TOTAL'
      cols.forEach((col, c) => {
        const a = encode(row, c)
        if (!wsD[a]) return
        if (isGol) wsD[a].s = golStyle()
        else if (isTot) { wsD[a].s = totStyle(); if (col.rp) wsD[a].z = RUPIAH_FMT }
        else { wsD[a].s = rowStyle((row - hdrD) % 2 === 0); if (col.rp) wsD[a].z = RUPIAH_FMT }
      })
    }
    wsD['!merges'] = [{ s:{r:0,c:0}, e:{r:0,c:cols.length-1} }]
    if (wsD['A1']) wsD['A1'].s = { font:{bold:true,sz:13}, fill:{fgColor:{rgb:'EFF6FF'}} }
    XLSX.utils.book_append_sheet(wb, wsD, 'Detail Karyawan')

    XLSX.writeFile(wb, `gaji-bulanan-${bulanStr}-${tahun}-${new Date().toISOString().slice(0,10)}.xlsx`)
  },

  // ── LEMBUR per Project per Golongan ──────────────────────────────────────
  async exportLemburPerProject(data, projectName) {
    const XLSX = await import('xlsx')
    const cols = [
      { h: 'No',          w: 6,  fn: (r, i) => i + 1 },
      { h: 'Nama',        w: 24, fn: r => r.karyawan?.nama_karyawan },
      { h: 'Golongan',    w: 20, fn: r => r.karyawan?.jabatan?.nama_jabatan || '-' },
      { h: 'Tanggal',     w: 14, fn: r => formatTanggal(r.tanggal) },
      { h: 'Jam Mulai',   w: 12, fn: r => r.jam_mulai?.slice(0,5) || '-' },
      { h: 'Jam Selesai', w: 12, fn: r => r.jam_selesai?.slice(0,5) || '-' },
      { h: 'Durasi (jam)',w: 14, fn: r => parseFloat(r.durasi_jam || 0) },
      { h: 'Tarif/Jam',   w: 16, fn: r => parseFloat(r.tarif_lembur || 0), rp: true },
      { h: 'Total',       w: 18, fn: r => parseFloat(r.total_lembur || 0), rp: true },
      { h: 'Status',      w: 12, fn: r => r.status_persetujuan },
    ]
    const sorted = [...data].sort((a,b) => {
      const gA = a.karyawan?.jabatan?.nama_jabatan || ''
      const gB = b.karyawan?.jabatan?.nama_jabatan || ''
      return gA !== gB ? gA.localeCompare(gB) : (a.karyawan?.nama_karyawan||'').localeCompare(b.karyawan?.nama_karyawan||'')
    })
    const rows = [
      [`PT Kali Pelus — Laporan Lembur`],
      [`Project: ${projectName}`],
      [`Dicetak: ${new Date().toLocaleString('id-ID')}`],
      [],
      cols.map(c => c.h),
    ]
    let prevGol = null, idx = 0
    sorted.forEach(r => {
      const gol = r.karyawan?.jabatan?.nama_jabatan || 'Tanpa Golongan'
      if (gol !== prevGol) {
        rows.push([`── ${gol.toUpperCase()} ──`, ...Array(cols.length - 1).fill('')])
        prevGol = gol
      }
      rows.push(cols.map(c => c.fn(r, ++idx)))
    })
    rows.push(['TOTAL','','','','','',
      data.reduce((s,r) => s + parseFloat(r.durasi_jam || 0), 0), '',
      data.reduce((s,r) => s + parseFloat(r.total_lembur || 0), 0), ''])

    const ws = XLSX.utils.aoa_to_sheet(rows)
    ws['!cols'] = cols.map(c => ({ wch: c.w }))
    const hdrIdx = 4
    cols.forEach((col, c) => {
      const a = encode(hdrIdx, c)
      if (!ws[a]) ws[a] = { v: col.h }
      ws[a].s = hdrStyle(COL_GREEN)
    })
    for (let row = hdrIdx + 1; row < rows.length; row++) {
      const isGol = typeof rows[row][0] === 'string' && rows[row][0].startsWith('──')
      const isTot = rows[row][0] === 'TOTAL'
      cols.forEach((col, c) => {
        const a = encode(row, c)
        if (!ws[a]) return
        if (isGol) ws[a].s = { font:{bold:true,color:{rgb:COL_GREEN}}, fill:{fgColor:{rgb:COL_GRNBG}} }
        else if (isTot) { ws[a].s = totStyle(); if (col.rp || col.h==='Durasi (jam)') ws[a].z = col.rp ? RUPIAH_FMT : '#,##0.0' }
        else { ws[a].s = rowStyle((row - hdrIdx) % 2 === 0); if (col.rp) ws[a].z = RUPIAH_FMT }
      })
    }
    ws['!merges'] = [{ s:{r:0,c:0}, e:{r:0,c:cols.length-1} }]
    if (ws['A1']) ws['A1'].s = { font:{bold:true,sz:13}, fill:{fgColor:{rgb:'ECFDF5'}} }

    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, ws, 'Lembur')
    XLSX.writeFile(wb, `lembur-${projectName.replace(/\s+/g,'-')}-${new Date().toISOString().slice(0,10)}.xlsx`)
  },

  // ── PRESENSI Excel ────────────────────────────────────────────────────────
  async exportPresensiExcelFull(data, periode) {
    const XLSX = await import('xlsx')
    const cols = [
      { h: 'No',          w: 6,  fn: (r,i) => i+1 },
      { h: 'Nama',        w: 24, fn: r => r.karyawan?.nama_karyawan },
      { h: 'Golongan',    w: 20, fn: r => r.karyawan?.jabatan?.nama_jabatan || '-' },
      { h: 'Project',     w: 20, fn: r => r.project?.nama_project || '-' },
      { h: 'Jam Masuk',   w: 12, fn: r => r.jam_masuk?.slice(0,5) || '-' },
      { h: 'Jam Keluar',  w: 12, fn: r => r.jam_keluar?.slice(0,5) || '-' },
      { h: 'Durasi (jam)',w: 14, fn: r => parseFloat(r.durasi_jam || 0) },
      { h: 'Status',      w: 14, fn: r => r.status_kehadiran },
      { h: 'Uang Makan',  w: 16, fn: r => parseFloat(r.uang_makan || 0), rp: true },
      { h: 'Transport',   w: 14, fn: r => parseFloat(r.uang_transport || 0), rp: true },
      { h: 'Luar Kota',   w: 14, fn: r => parseFloat(r.upah_luar_kota || 0), rp: true },
      { h: 'Catatan',     w: 20, fn: r => r.catatan || '' },
    ]
    const wsData = [
      [`PT Kali Pelus — Presensi ${periode}`],
      [`Dicetak: ${new Date().toLocaleString('id-ID')}`],
      [],
      cols.map(c => c.h),
      ...data.map((r, i) => cols.map(c => c.fn(r, i + 1))),
    ]
    const ws = XLSX.utils.aoa_to_sheet(wsData)
    ws['!cols'] = cols.map(c => ({ wch: c.w }))
    const hdrIdx = 3
    cols.forEach((col, c) => {
      const a = encode(hdrIdx, c)
      if (!ws[a]) ws[a] = { v: col.h }
      ws[a].s = hdrStyle()
    })
    for (let row = hdrIdx+1; row < wsData.length; row++) {
      cols.forEach((col, c) => {
        const a = encode(row, c)
        if (!ws[a]) return
        ws[a].s = rowStyle((row - hdrIdx) % 2 === 0)
        if (col.rp) ws[a].z = RUPIAH_FMT
      })
    }
    ws['!merges'] = [{ s:{r:0,c:0}, e:{r:0,c:cols.length-1} }]
    if (ws['A1']) ws['A1'].s = { font:{bold:true,sz:13}, fill:{fgColor:{rgb:'EFF6FF'}} }
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, ws, 'Presensi')
    XLSX.writeFile(wb, `presensi-${periode}-${new Date().toISOString().slice(0,10)}.xlsx`)
  },

  // ── GAJI MINGGUAN PDF ────────────────────────────────────────────────────
  async exportGajiMingguanPDF(data, projectName, periode) {
    const { default: jsPDF } = await import('jspdf')
    const { default: autoTable } = await import('jspdf-autotable')
    const doc = new jsPDF({ orientation: 'landscape' })
    doc.setFontSize(14); doc.setFont('helvetica', 'bold')
    doc.text('PT KALI PELUS', 14, 14)
    doc.setFontSize(10); doc.setFont('helvetica', 'normal')
    doc.text(`Laporan Gaji Mingguan — ${projectName} | ${periode}`, 14, 20)
    doc.setFontSize(8); doc.text(`Dicetak: ${new Date().toLocaleString('id-ID')}`, 14, 26)

    const cols = [
      { h: 'No',     fn: (r,i) => i },
      { h: 'ID',     fn: r => r.karyawan?.id_karyawan || '-' },
      { h: 'Nama',   fn: r => r.karyawan?.nama_karyawan || '-' },
      { h: 'Golongan', fn: r => r.karyawan?.jabatan?.nama_jabatan || '-' },
      { h: 'Hari',   fn: r => parseInt(r.total_hari_hadir || 0) },
      { h: 'Gaji Pokok', fn: r => formatRupiah(r.total_gaji_pokok || 0) },
      { h: 'Makan',  fn: r => formatRupiah(r.total_uang_makan || 0) },
      { h: 'Transport', fn: r => formatRupiah(r.total_uang_transport || 0) },
      { h: 'Lembur', fn: r => formatRupiah(r.total_uang_lembur || 0) },
      { h: 'Kasbon', fn: r => formatRupiah(r.total_potongan_kasbon || 0) },
      { h: 'Bersih', fn: r => formatRupiah(r.gaji_bersih || 0) },
      { h: 'Status', fn: r => r.status || '-' },
    ]
    const { body, sectionRows } = buildPDFBodyWithGolongan(data, cols)

    // Rekap totals
    const recapBody = Object.entries(
      data.reduce((acc, r) => {
        const gol = r.karyawan?.jabatan?.nama_jabatan || 'Tanpa Golongan'
        if (!acc[gol]) acc[gol] = { k: 0, bersih: 0 }
        acc[gol].k++
        acc[gol].bersih += parseFloat(r.gaji_bersih || 0)
        return acc
      }, {})
    ).sort(([a],[b]) => a.localeCompare(b))
      .map(([gol, v]) => [gol, v.k, formatRupiah(v.bersih)])
    recapBody.push(['TOTAL', data.length, formatRupiah(data.reduce((s,r) => s + parseFloat(r.gaji_bersih||0),0))])

    // Sheet 1: Rekap per Golongan
    autoTable(doc, {
      startY: 30,
      head: [['Golongan', 'Karyawan', 'Total Bersih']],
      body: recapBody,
      styles: { fontSize: 8, cellPadding: 2 },
      headStyles: { fillColor: [29, 78, 216], textColor: 255, fontStyle: 'bold' },
      alternateRowStyles: { fillColor: [240, 249, 255] },
      didParseCell: (d) => {
        if (d.section === 'body' && d.row.index === recapBody.length - 1)
          d.cell.styles = { fontStyle: 'bold', fillColor: [254, 243, 199] }
      },
      margin: { left: 14, right: 14 },
    })

    // Sheet 2: Detail per karyawan
    doc.addPage()
    doc.setFontSize(10); doc.setFont('helvetica', 'bold')
    doc.text(`Detail Gaji Mingguan — ${projectName}`, 14, 14)
    autoTable(doc, {
      startY: 18,
      head: [cols.map(c => c.h)],
      body,
      styles: { fontSize: 7, cellPadding: 1.5 },
      headStyles: { fillColor: [29, 78, 216], textColor: 255, fontStyle: 'bold' },
      alternateRowStyles: { fillColor: [240, 249, 255] },
      didParseCell: (d) => {
        if (d.section === 'body' && sectionRows.has(d.row.index))
          d.cell.styles = { fontStyle: 'bold', fillColor: [219, 234, 254], textColor: [30, 58, 138] }
      },
      margin: { left: 14, right: 14 },
    })
    doc.save(`gaji-mingguan-${projectName.replace(/\s+/g,'-')}-${new Date().toISOString().slice(0,10)}.pdf`)
  },

  // ── GAJI BULANAN PDF ──────────────────────────────────────────────────────
  async exportGajiBulananPDF(data, bulan, tahun) {
    const { default: jsPDF } = await import('jspdf')
    const { default: autoTable } = await import('jspdf-autotable')
    const bulanStr = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'][parseInt(bulan)-1] || String(bulan)
    const doc = new jsPDF({ orientation: 'landscape' })
    doc.setFontSize(14); doc.setFont('helvetica', 'bold')
    doc.text('PT KALI PELUS', 14, 14)
    doc.setFontSize(10); doc.setFont('helvetica', 'normal')
    doc.text(`Laporan Gaji Bulanan — ${bulanStr} ${tahun}`, 14, 20)
    doc.setFontSize(8); doc.text(`Dicetak: ${new Date().toLocaleString('id-ID')}`, 14, 26)

    const cols = [
      { h: 'No',     fn: (r,i) => i },
      { h: 'ID',     fn: r => r.karyawan?.id_karyawan || '-' },
      { h: 'Nama',   fn: r => r.karyawan?.nama_karyawan || '-' },
      { h: 'Golongan', fn: r => r.karyawan?.jabatan?.nama_jabatan || '-' },
      { h: 'Hari',   fn: r => parseInt(r.total_hari_hadir || 0) },
      { h: 'Lembur', fn: r => formatRupiah(r.total_uang_lembur || 0) },
      { h: 'Kasbon', fn: r => formatRupiah(r.total_kasbon_potong || 0) },
      { h: 'Gaji Bersih', fn: r => formatRupiah(r.total_gaji_bersih || 0) },
    ]
    const { body, sectionRows } = buildPDFBodyWithGolongan(data, cols)

    const recapBody = Object.entries(
      data.reduce((acc, r) => {
        const gol = r.karyawan?.jabatan?.nama_jabatan || 'Tanpa Golongan'
        if (!acc[gol]) acc[gol] = { k: 0, hari: 0, bersih: 0 }
        acc[gol].k++
        acc[gol].hari  += parseInt(r.total_hari_hadir || 0)
        acc[gol].bersih += parseFloat(r.total_gaji_bersih || 0)
        return acc
      }, {})
    ).sort(([a],[b]) => a.localeCompare(b))
      .map(([gol, v]) => [gol, v.k, v.hari, formatRupiah(v.bersih)])
    recapBody.push(['TOTAL', data.length,
      data.reduce((s,r) => s + parseInt(r.total_hari_hadir||0), 0),
      formatRupiah(data.reduce((s,r) => s + parseFloat(r.total_gaji_bersih||0), 0))])

    autoTable(doc, {
      startY: 30,
      head: [['Golongan', 'Karyawan', 'Total Hari', 'Total Bersih']],
      body: recapBody,
      styles: { fontSize: 8, cellPadding: 2 },
      headStyles: { fillColor: [29, 78, 216], textColor: 255, fontStyle: 'bold' },
      alternateRowStyles: { fillColor: [240, 249, 255] },
      didParseCell: (d) => {
        if (d.section === 'body' && d.row.index === recapBody.length - 1)
          d.cell.styles = { fontStyle: 'bold', fillColor: [254, 243, 199] }
      },
      margin: { left: 14, right: 14 },
    })

    doc.addPage()
    doc.setFontSize(10); doc.setFont('helvetica', 'bold')
    doc.text(`Detail Gaji ${bulanStr} ${tahun}`, 14, 14)
    autoTable(doc, {
      startY: 18,
      head: [cols.map(c => c.h)],
      body,
      styles: { fontSize: 8, cellPadding: 2 },
      headStyles: { fillColor: [29, 78, 216], textColor: 255, fontStyle: 'bold' },
      alternateRowStyles: { fillColor: [240, 249, 255] },
      didParseCell: (d) => {
        if (d.section === 'body' && sectionRows.has(d.row.index))
          d.cell.styles = { fontStyle: 'bold', fillColor: [219, 234, 254], textColor: [30, 58, 138] }
      },
      margin: { left: 14, right: 14 },
    })
    doc.save(`gaji-bulanan-${bulanStr}-${tahun}-${new Date().toISOString().slice(0,10)}.pdf`)
  },

  // ── PRESENSI PDF ──────────────────────────────────────────────────────────
  async exportPresensiPDF(data, periode) {
    const { default: jsPDF } = await import('jspdf')
    const { default: autoTable } = await import('jspdf-autotable')
    const doc = new jsPDF({ orientation: 'landscape' })
    doc.setFontSize(14); doc.setFont('helvetica', 'bold')
    doc.text('PT KALI PELUS', 14, 14)
    doc.setFontSize(10); doc.setFont('helvetica', 'normal')
    doc.text(`Laporan Presensi — ${periode}`, 14, 20)
    doc.setFontSize(8); doc.text(`Dicetak: ${new Date().toLocaleString('id-ID')}`, 14, 26)
    autoTable(doc, {
      startY: 30,
      head: [['No','Nama','Golongan','Project','Tgl','Masuk','Keluar','Durasi','Status']],
      body: data.map((r, i) => [
        i + 1,
        r.karyawan?.nama_karyawan || '-',
        r.karyawan?.jabatan?.nama_jabatan || '-',
        r.project?.nama_project || '-',
        formatTanggal(r.tanggal),
        r.jam_masuk?.slice(0,5) || '-',
        r.jam_keluar?.slice(0,5) || '-',
        r.durasi_jam ? `${r.durasi_jam} jam` : '-',
        r.status_kehadiran || '-',
      ]),
      styles: { fontSize: 8, cellPadding: 2 },
      headStyles: { fillColor: [29, 78, 216], textColor: 255, fontStyle: 'bold' },
      alternateRowStyles: { fillColor: [240, 249, 255] },
      margin: { left: 14, right: 14 },
    })
    doc.save(`presensi-${periode}-${new Date().toISOString().slice(0,10)}.pdf`)
  },

  // ── LEMBUR PDF ────────────────────────────────────────────────────────────
  async exportLemburPDF(data, projectName) {
    const { default: jsPDF } = await import('jspdf')
    const { default: autoTable } = await import('jspdf-autotable')
    const doc = new jsPDF({ orientation: 'landscape' })
    doc.setFontSize(14); doc.setFont('helvetica', 'bold')
    doc.text('PT KALI PELUS', 14, 14)
    doc.setFontSize(10); doc.setFont('helvetica', 'normal')
    doc.text(`Laporan Lembur — ${projectName}`, 14, 20)
    doc.setFontSize(8); doc.text(`Dicetak: ${new Date().toLocaleString('id-ID')}`, 14, 26)
    autoTable(doc, {
      startY: 30,
      head: [['No','Nama','Golongan','Tanggal','Mulai','Selesai','Durasi','Total Lembur','Sumber']],
      body: data.map((r, i) => {
        const sumber = r.catatan?.includes('Sudah dalam Gaji') ? 'Hari Kerja'
          : r.catatan?.startsWith('Otomatis') ? 'Auto' : 'Manual'
        return [
          i + 1,
          r.karyawan?.nama_karyawan || '-',
          r.karyawan?.jabatan?.nama_jabatan || '-',
          formatTanggal(r.tanggal),
          r.jam_mulai?.slice(0,5) || '-',
          r.jam_selesai?.slice(0,5) || '-',
          `${r.durasi_jam || 0} jam`,
          r.catatan?.includes('Sudah dalam Gaji') ? '(dalam gaji)' : formatRupiah(r.total_lembur || 0),
          sumber,
        ]
      }),
      styles: { fontSize: 8, cellPadding: 2 },
      headStyles: { fillColor: [6, 95, 70], textColor: 255, fontStyle: 'bold' },
      alternateRowStyles: { fillColor: [209, 250, 229] },
      margin: { left: 14, right: 14 },
    })
    doc.save(`lembur-${projectName.replace(/\s+/g,'-')}-${new Date().toISOString().slice(0,10)}.pdf`)
  },

  // ── KASBON PDF ────────────────────────────────────────────────────────────
  async exportKasbonPDF(data) {
    const { default: jsPDF } = await import('jspdf')
    const { default: autoTable } = await import('jspdf-autotable')
    const doc = new jsPDF({ orientation: 'landscape' })
    doc.setFontSize(14); doc.setFont('helvetica', 'bold')
    doc.text('PT KALI PELUS', 14, 14)
    doc.setFontSize(10); doc.setFont('helvetica', 'normal')
    doc.text('Data Kasbon Karyawan', 14, 20)
    doc.setFontSize(8); doc.text(`Dicetak: ${new Date().toLocaleString('id-ID')}`, 14, 26)
    autoTable(doc, {
      startY: 30,
      head: [['No','Nama','Golongan','Project','Tanggal','Jumlah','Sisa','Status']],
      body: data.map((r, i) => [
        i + 1,
        r.karyawan?.nama_karyawan || '-',
        r.karyawan?.jabatan?.nama_jabatan || '-',
        r.project?.nama_project || '-',
        formatTanggal(r.tanggal_kasbon),
        formatRupiah(r.jumlah_kasbon || 0),
        formatRupiah(r.sisa_kasbon || 0),
        r.status_lunas ? 'Lunas' : 'Outstanding',
      ]),
      styles: { fontSize: 8, cellPadding: 2 },
      headStyles: { fillColor: [29, 78, 216], textColor: 255, fontStyle: 'bold' },
      alternateRowStyles: { fillColor: [240, 249, 255] },
      margin: { left: 14, right: 14 },
    })
    doc.save(`kasbon-${new Date().toISOString().slice(0,10)}.pdf`)
  },

  // ── KASBON Excel ─────────────────────────────────────────────────────────
  async exportKasbonExcel(data) {
    const XLSX = await import('xlsx')
    const cols = [
      { h: 'No',          w: 6,  fn: (r,i) => i+1 },
      { h: 'Nama',        w: 24, fn: r => r.karyawan?.nama_karyawan },
      { h: 'Golongan',    w: 20, fn: r => r.karyawan?.jabatan?.nama_jabatan || '-' },
      { h: 'Project',     w: 20, fn: r => r.project?.nama_project || '-' },
      { h: 'Tanggal',     w: 14, fn: r => formatTanggal(r.tanggal_kasbon) },
      { h: 'Jumlah',      w: 18, fn: r => parseFloat(r.jumlah_kasbon || 0), rp: true },
      { h: 'Sisa',        w: 18, fn: r => parseFloat(r.sisa_kasbon || 0), rp: true },
      { h: 'Status',      w: 12, fn: r => r.status_lunas ? 'Lunas' : 'Outstanding' },
      { h: 'Catatan',     w: 24, fn: r => r.catatan || '' },
    ]
    const wsData = [
      ['PT Kali Pelus — Data Kasbon'],
      [`Dicetak: ${new Date().toLocaleString('id-ID')}`],
      [],
      cols.map(c => c.h),
      ...data.map((r,i) => cols.map(c => c.fn(r, i+1))),
    ]
    const ws = XLSX.utils.aoa_to_sheet(wsData)
    ws['!cols'] = cols.map(c => ({ wch: c.w }))
    const hdrIdx = 3
    cols.forEach((col, c) => {
      const a = encode(hdrIdx, c); if (!ws[a]) ws[a] = { v: col.h }; ws[a].s = hdrStyle()
    })
    ws['!merges'] = [{ s:{r:0,c:0}, e:{r:0,c:cols.length-1} }]
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, ws, 'Kasbon')
    XLSX.writeFile(wb, `kasbon-${new Date().toISOString().slice(0,10)}.xlsx`)
  },
}
