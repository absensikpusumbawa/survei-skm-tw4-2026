// Pasang pada Apps Script yang terikat dengan spreadsheet jawaban baru.
function doPost(e) {
  const p = e && e.parameter || {};
  const services = ['Layanan Informasi/PPID', 'Layanan Pendidikan Pemilih', 'Layanan Kerja Sama', 'Layanan Pengaduan Masyarakat', 'Layanan Pemutakhiran Data Pemilih', 'Layanan Verifikasi dan Pemutakhiran Data Partai Politik'];
  const fail = (message) => ContentService.createTextOutput(JSON.stringify({ok:false, message})).setMimeType(ContentService.MimeType.JSON);
  if (!services.includes(p.layanan) || p.kanal !== (p.layanan === services[0] ? 'online' : 'offline')) return fail('Layanan tidak valid');
  if (!/^2026-(10|11|12)-\d{2}$/.test(p.tanggal || '') || !p.kelamin || !p.usia || !p.pendidikan || !p.pekerjaan || !['Ya','Tidak'].includes(p.disabilitas)) return fail('Identitas tidak lengkap');
  if (p.disabilitas === 'Ya' && !['Fisik','Intelektual','Mental','Sensorik'].includes(p.jenis)) return fail('Jenis disabilitas belum dipilih');
  const answers = Array.from({length:16}, (_,i)=>Number(p['p'+(i+1)]));
  if (answers.some(v=>!Number.isInteger(v)||v<1||v>4)) return fail('Penilaian belum lengkap');
  const safe = value => String(value || '').slice(0,2000).replace(/^[=+\-@\t\r]/, "'$&");
  const row = [p.layanan,p.kanal,p.tanggal,p.kelamin,p.usia,p.pendidikan,p.pekerjaan,p.disabilitas,p.disabilitas==='Ya'?p.jenis:'',...answers,safe(p.saran)];
  const lock=LockService.getScriptLock();
  try { lock.waitLock(20000); const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Jawaban'); if (!sh) return fail('Lembar Jawaban tidak ditemukan'); sh.appendRow(row); return ContentService.createTextOutput(JSON.stringify({ok:true})).setMimeType(ContentService.MimeType.JSON); }
  catch(err){ return fail('Penyimpanan gagal'); } finally { if(lock.hasLock())lock.releaseLock(); }
}
