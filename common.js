/* Dùng chung cho index.html và admin.html */
const RELAY = 'https://ntfy.sh/';

const ls = {
  get(k, d){ try{ const v = localStorage.getItem(k); return v ? JSON.parse(v) : d; }catch(e){ return d; } },
  set(k, v){ try{ localStorage.setItem(k, JSON.stringify(v)); }catch(e){} }
};
const $ = id => document.getElementById(id);
const fmt = n => Number(n || 0).toLocaleString('vi-VN');
const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));

/* ---- VietQR (EMVCo / Napas) ---- */
function tlv(id, val){ return id + String(val.length).padStart(2,'0') + val; }
function crc16(s){
  let c = 0xFFFF;
  for (let i=0;i<s.length;i++){ c ^= s.charCodeAt(i) << 8;
    for (let j=0;j<8;j++) c = (c & 0x8000) ? ((c<<1)^0x1021) & 0xFFFF : (c<<1) & 0xFFFF; }
  return c.toString(16).toUpperCase().padStart(4,'0');
}
function vietqr(bin, acc, amount, content){
  const a = tlv('00','A000000727') + tlv('01', tlv('00',bin) + tlv('01',acc)) + tlv('02','QRIBFTTA');
  const s = tlv('00','01') + tlv('01','12') + tlv('38',a) + tlv('53','704') + tlv('54',String(amount))
          + tlv('58','VN') + tlv('62', tlv('08',content)) + '6304';
  return s + crc16(s);
}
function qrSvg(text){ const q = qrcode(0,'M'); q.addData(text); q.make(); return q.createSvgTag({cellSize:4, margin:2, scalable:true}); }

/* ---- Chuỗi & ngày ---- */
function boDau(s){
  return String(s||'').normalize('NFD').replace(/[̀-ͯ]/g,'').replace(/đ/g,'d').replace(/Đ/g,'D')
    .toUpperCase().replace(/[^A-Z0-9]/g,'');
}
const pad = n => String(n).padStart(2,'0');
const ddmmyy = d => pad(d.getDate()) + pad(d.getMonth()+1) + String(d.getFullYear()).slice(2);
const isoDay = d => d.getFullYear() + '-' + pad(d.getMonth()+1) + '-' + pad(d.getDate());
const hhmm = d => pad(d.getHours()) + ':' + pad(d.getMinutes());
const viDay = iso => iso ? iso.split('-').reverse().join('/') : '';
function boDauGach(s){   // giữ khoảng trắng thành dấu _
  return String(s||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/đ/g,'d').replace(/Đ/g,'D')
    .toUpperCase().replace(/[^A-Z0-9 ]/g,' ').trim().replace(/\s+/g,'_');
}
function buildContent(mabn, ten, d, them){
  const t = boDau(ten), x = boDauGach(them);
  return boDau(mabn) + '_' + ddmmyy(d) + (t ? '_' + t : '') + (x ? '_' + x : '');
}
function buoiOf(list, time){
  const b = (list||[]).find(x => time >= x.tu && time < x.den) || (list||[]).find(x => time >= x.tu && time <= x.den);
  return b ? b.ten : '';
}
async function topicOf(key, cn, quay){
  const buf = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(key + '|' + cn + '|' + quay));
  return 'qrtn-' + Array.from(new Uint8Array(buf)).slice(0,12).map(b=>b.toString(16).padStart(2,'0')).join('');
}

/* ---- Gọi máy chủ Google Apps Script ---- */
async function api(url, body){
  const r = await fetch(url, {method:'POST', body: JSON.stringify(body)}); // text/plain: không cần preflight
  const j = await r.json();
  if (!j.ok) throw new Error(j.err || 'Lỗi máy chủ');
  return j;
}

/* ---- Xuất Excel (SheetJS) ---- */
function exportXlsx(filename, title, header, rows){
  const aoa = [[title], [], header].concat(rows);
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!cols'] = header.map(h => ({wch: Math.max(10, h.length + 4)}));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'BaoCao');
  XLSX.writeFile(wb, filename);
}
