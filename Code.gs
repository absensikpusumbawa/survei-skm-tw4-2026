// Pasang pada Apps Script yang terikat dengan spreadsheet jawaban baru.
function doPost(e) {
  const p = e && e.parameter || {};
  const services = ['Layanan Informasi/PPID', 'Layanan Pendidikan Pemilih', 'Layanan Kerja Sama', 'Layanan Pengaduan Masyarakat', 'Layanan Pemutakhiran Data Pemilih', 'Layanan Verifikasi dan Pemutakhiran Data Partai Politik'];
  const fail = (message) => ContentService.createTextOutput(JSON.stringify({ok:false, message})).setMimeType(ContentService.MimeType.JSON);
  if (!services.includes(p.layanan) || (p.layanan === services[0] ? !['online','hybrid'].includes(p.kanal) : p.kanal !== 'offline')) return fail('Layanan tidak valid');
  if (!/^2026-(10|11|12)-\d{2}$/.test(p.tanggal || '') || !p.kelamin || !p.usia || !p.pendidikan || !p.pekerjaan || !['Ya','Tidak'].includes(p.disabilitas)) return fail('Identitas tidak lengkap');
  if (p.disabilitas === 'Ya' && !['Fisik','Intelektual','Mental','Sensorik'].includes(p.jenis)) return fail('Jenis disabilitas belum dipilih');
  const pairedIds = ['11a','11b','12a','12b','16a','16b'];
  const paired = p.kanal === 'hybrid' ? pairedIds.map(id => Number(p['p'+id])) : [];
  if (paired.some(v=>!Number.isInteger(v)||v<1||v>4)) return fail('Penilaian hybrid belum lengkap');
  const answers = Array.from({length:16}, (_,i)=> {
    const n=i+1;
    if (p.kanal==='hybrid' && n===11) return (paired[0]+paired[1])/2;
    if (p.kanal==='hybrid' && n===12) return (paired[2]+paired[3])/2;
    if (p.kanal==='hybrid' && n===16) return (paired[4]+paired[5])/2;
    return Number(p['p'+n]);
  });
  if (answers.some((v,i)=>!Number.isFinite(v)||v<1||v>4||(!(p.kanal==='hybrid' && [10,11,15].includes(i)) && !Number.isInteger(v)))) return fail('Penilaian belum lengkap');
  const safe = value => String(value || '').slice(0,2000).replace(/^[=+\-@\t\r]/, "'$&");
  const row = [p.layanan,p.kanal,p.tanggal,p.kelamin,p.usia,p.pendidikan,p.pekerjaan,p.disabilitas,p.disabilitas==='Ya'?p.jenis:'',...answers,safe(p.saran),...paired];
  const lock=LockService.getScriptLock();
  try { lock.waitLock(20000); const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Jawaban'); if (!sh) return fail('Lembar Jawaban tidak ditemukan'); sh.appendRow(row); return ContentService.createTextOutput(JSON.stringify({ok:true})).setMimeType(ContentService.MimeType.JSON); }
  catch(err){ return fail('Penyimpanan gagal'); } finally { if(lock.hasLock())lock.releaseLock(); }
}
