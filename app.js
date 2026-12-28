'use strict';
/* =====================================================================
   ระบบสรุปผลการดำเนินโครงการ — โค้ดร่วมของหน้าผู้เรียน (index.html)
   และหน้าครู/แอดมิน (admin.html)   ·   MODE กำหนดในไฟล์ HTML
   ===================================================================== */
const PAGE_MODE = window.APP_MODE || 'learner';
let MODE = PAGE_MODE;
const ADMIN_VIEWS = ['find','password','login','setup','home','new','edit','p','r','test','org','staff','rooms','summary','sumpdf','write','wpdf','aplan','apdata','arep'];
const FIREBASE_CONFIG = window.FIREBASE_CONFIG || null;
const DOCX_URL = 'https://cdn.jsdelivr.net/npm/docx@8.5.0/build/index.umd.js';
const XLSX_URL = 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';
const FB_VER = '10.12.2';
const STAFF_DOMAIN = '@staff.example.com';
const GENDERS = ['ชาย','หญิง'];
const AGES = ['ต่ำกว่า 15 ปี','16 - 39 ปี','40 - 59 ปี','60 ขึ้นไป'];
const EDU_LEVELS = ['ประถมศึกษา','มัธยมศึกษาตอนต้น','มัธยมศึกษาตอนปลาย'];
const PREFIXES = ['นาย','นาง','นางสาว'];
const PREFIX_GENDER = {'นาย':'ชาย','นาง':'หญิง','นางสาว':'หญิง'};
const STAFF_POS = ['ผู้บริหาร','ครู','ครู ศกร.ตำบล','ครูอาสาสมัครฯ / ครู ศศช.','ครู ศรช.','บรรณารักษ์','เจ้าหน้าที่ / บุคลากรอื่น'];
const DEFAULT_ADMIN_NAMES = ['วนศาสตร์'];
const DEFAULT_CLASSES = [
  ['ศกร.ระดับตำบลตับเต่า','ประสิทธิ วิชัย'],['ศกร.ระดับตำบลหงาว','เด่นนภา นิทะโน'],['ศกร.ระดับตำบลเวียง','รัชฎาภรณ์ สุริยนต์'],
  ['ศกร.ระดับตำบลสันทรายงาม','วีนัส สรรพสุข'],['ศกร.ระดับตำบลปล้อง','พรทิพย์ สุขบัญชาชัย'],['ศกร.ระดับตำบลงิ้ว','กัญญ์วรา สีหมนตรี'],
  ['ศกร.ระดับตำบลหนองแรด','วรินท์นิภา จันทวิมล'],['ศกร.ระดับตำบลแม่ลอย','ดวงกมล เข็มเพชร'],['ศกร.ระดับตำบลศรีดอนไชย','ศุภชัย แก้วกระจ่าง'],
  ['ศกร.ระดับตำบลเชียงเคี่ยน','ธันยพัต ปกครองบ้าน'],['ศกร.ระดับตำบลเวียง','อดิเรก ประยศ'],['ศกร.ระดับตำบลงิ้ว','ทับทิม พุทธตาล'],
  ['ศกร.ระดับตำบลเชียงเคี่ยน','ปราณี ใจกว้าง'],['ศศช.บ้านขุนต้า','สรนันท์ แสนยศ'],['ศศช.บ้านราฎภักดี','สายสุนีย์ โกฏฐา'],
  ['ศศช.บ้านขุนห้วยไคร้','สุนิสา จินดาจักร'],['ศศช.บ้านเล่าตาขาว','นรินทร์ลักษณ์ นักหล่อ'],['ศศช.บ้านราฎรักษา','วิมล สุทธิจันทร์'],
  ['ศศช.บ้านไทยสามัคคี','อนุพงษ์ สมจริงจงรักษ์'],['ศศช.บ้านราฎภักดี','วนศาสตร์ วัฒนาสกุลลี'],['ศรช.ระดับตำบลหงาว','ธวัชชัย เพ็ชรแสง'],
  ['ศรช.ระดับตำบลเวียง','ชินดนัย คำต๊ะ']].map(([center,teacher])=>({center,teacher}));
const roomLabel = c => c.teacher ? `${c.center} (ครู${c.teacher})` : c.center;
/* เทียบชื่อห้องแบบไม่สนช่องว่าง/อักขระที่มองไม่เห็น/รูปแบบสระอำ เพื่อไม่ให้ห้องเดียวกันแยกเป็น 2 แถว */
const roomKey = s => String(s||'').normalize('NFC').replace(/\u0E4D\u0E32/g,'\u0E33').toLowerCase().replace(/[^\u0E00-\u0E7Fa-z0-9]/g,'');
function canonRooms(rows, classes){
  const m=new Map((classes||[]).map(c=>[roomKey(roomLabel(c)),roomLabel(c)]));
  const seen=new Map();
  rows.forEach(r=>{ if(!r.room) return; const k=roomKey(r.room); const l=m.get(k)||seen.get(k)||r.room; seen.set(k,l); r.room=l; });
  return rows;
}
const OCCS = ['เกษตรกร','รับจ้าง','ค้าขาย/ธุรกิจส่วนตัว','ข้าราชการ/พนักงานรัฐ','นักเรียน/นักศึกษา','แม่บ้าน/ไม่ได้ประกอบอาชีพ','อื่น ๆ'];
const LEVELS = [[4.51,'มากที่สุด'],[3.51,'มาก'],[2.51,'ปานกลาง'],[1.51,'น้อย'],[0,'น้อยที่สุด']];
const SCALE_LABELS = {5:'มากที่สุด',4:'มาก',3:'ปานกลาง',2:'น้อย',1:'น้อยที่สุด'};
const OPT_LABELS = ['ก','ข','ค','ง','จ','ฉ'];
const DEFAULT_ITEMS = `# ด้านเนื้อหา
เนื้อหาตรงตามความต้องการของผู้เข้าร่วม
เนื้อหาเพียงพอและเหมาะสมกับเวลา
เนื้อหาเป็นประโยชน์ต่อการพัฒนาคุณภาพชีวิต
# ด้านกระบวนการจัดกิจกรรม
การเตรียมความพร้อมก่อนจัดกิจกรรม
กิจกรรมเหมาะสมกับวัตถุประสงค์ของโครงการ
ระยะเวลาในการจัดกิจกรรมมีความเหมาะสม
# ด้านวิทยากร
วิทยากรมีความรู้ความสามารถในเรื่องที่ถ่ายทอด
วิทยากรถ่ายทอดเข้าใจง่ายและใช้สื่อเหมาะสม
วิทยากรเปิดโอกาสให้ซักถามและมีส่วนร่วม
# ด้านสถานที่และสิ่งอำนวยความสะดวก
สถานที่ วัสดุ และอุปกรณ์มีความเหมาะสม
# ด้านการนำความรู้ไปใช้
สามารถนำความรู้ไปใช้ในชีวิตประจำวันได้
สามารถนำความรู้ไปต่อยอดอาชีพหรือสร้างรายได้ได้`;
// แบบประเมินความพึงพอใจมาตรฐาน สำหรับ "โครงการ การเรียนรู้เพื่อพัฒนาตนเอง" ทุกโครงการ
const SELF_ITEMS = `# ด้านเนื้อหา
เนื้อหาตรงตามความต้องการ
เนื้อหาเพียงพอต่อความต้องการ
เนื้อหาปัจจุบันทันสมัย
เนื้อหามีประโยชน์ต่อการนำไปใช้ในการพัฒนาคุณภาพชีวิต
# ด้านกระบวนการจัดกิจกรรมการอบรม
การเตรียมความพร้อมก่อนอบรม
การออกแบบกิจกรรมเหมาะสมกับวัตถุประสงค์
การจัดกิจกรรมเหมาะสมกับเวลา
การจัดกิจกรรมเหมาะสมกับกลุ่มเป้าหมาย
วิธีการวัดผล/ประเมินผลเหมาะสมกับวัตถุประสงค์
# ด้านวิทยากร
วิทยากรสามารถถ่ายทอดความรู้ ประสบการณ์ได้อย่างเหมาะสม
วิทยากรมีการใช้สื่ออย่างเหมาะสม
วิทยากรเปิดโอกาสให้มีส่วนร่วมและซักถาม
# ด้านการอำนวยความสะดวก
สถานที่ วัสดุ อุปกรณ์และสิ่งอำนวยความสะดวก
การสื่อสาร การสร้างบรรยากาศเพื่อให้เกิดการเรียนรู้
การบริการ การช่วยเหลือและการแก้ปัญหา
อาหาร/อาหารว่างและเครื่องดื่ม
# ด้านการสื่อการเรียนรู้/นวัตกรรมการเรียนรู้
สื่อการเรียนรู้มีความสอดคล้องกับหลักสูตร
สื่อมีความน่าสนใจและกระตุ้นการเรียนรู้
สื่อช่วยให้เข้าใจเนื้อหาได้ดีขึ้น
# ระบบแนะแนวการเรียนการประกอบอาชีพที่สร้างโอกาสในการเรียนรู้
การสร้างโอกาสการเรียนรู้ให้รู้จักและเข้าใจตนเอง
การได้รับคำแนะนำ แนะแนว ช่วยเหลือระหว่างร่วมโครงการอย่างเหมาะสม
การได้รับคำแนะนำ แนะแนว นำไปสู่การช่วยเหลือ การป้องกันและแก้ไขปัญหา ให้บรรลุตามเป้าหมาย`;
const itemsFor=pt=>pt==='self'?SELF_ITEMS:DEFAULT_ITEMS;
const isSelfItems=items=>itemsToText(items)===SELF_ITEMS;
const TEST_SAMPLE = `1. ข้อใดคือคำถามตัวอย่าง
ก. ตัวเลือกที่ 1
*ข. ตัวเลือกที่ถูก (ใส่ * หน้าข้อที่ถูก)
ค. ตัวเลือกที่ 3
ง. ตัวเลือกที่ 4`;
const DEFAULT_SETTINGS = {
  org:'ศูนย์ส่งเสริมการเรียนรู้ระดับอำเภอเทิง',
  parent:'สำนักงานส่งเสริมการเรียนรู้ประจำจังหวัดเชียงราย',
  director:'', directorPos:'ผู้อำนวยการศูนย์ส่งเสริมการเรียนรู้ระดับอำเภอเทิง'
};

/* ------------------------------------------------------------------ */
/* เครื่องมือทั่วไป                                                    */
/* ------------------------------------------------------------------ */
const $ = (s, el=document) => el.querySelector(s);
const $$ = (s, el=document) => [...el.querySelectorAll(s)];
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const uid = () => Math.random().toString(36).slice(2,10) + Date.now().toString(36);
const num = v => { const n = parseFloat(String(v ?? '').replace(/,/g,'')); return isNaN(n) ? 0 : n; };
const f2 = n => (Math.round(n*100)/100).toFixed(2);
const money = n => num(n).toLocaleString('th-TH',{minimumFractionDigits:2,maximumFractionDigits:2});
const pct = (a,b) => b ? (a/b*100) : 0;
const lines = s => String(s||'').split(/\n+/).map(x=>x.trim()).filter(Boolean);
const level = m => (LEVELS.find(([t]) => m >= t) || LEVELS[4])[1];
const app = $('#app');

const PREFIX_RE = /^(นางสาว|นาง|นาย|น\.ส\.|ด\.ช\.|ด\.ญ\.|เด็กชาย|เด็กหญิง)\s*(?=[ก-ฮ])/;
function normName(s){ return String(s||'').replace(/\s+/g,' ').trim().replace(PREFIX_RE,'').trim(); }
const nameKey = s => normName(s).replace(/\s+/g,'').toLowerCase();
const maskEmail=e=>{ const [u,d]=String(e||'').split('@'); if(!d) return e||''; return (u.length<=2?u[0]+'•':u.slice(0,2)+'•••')+'@'+d; };
const EMAIL_RE=/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/;
function normPhone(s){ let d=String(s||'').replace(/\D/g,''); if(d.length===9 && d[0]!=='0') d='0'+d; return d; }
async function sha256(s){ const b=await crypto.subtle.digest('SHA-256', new TextEncoder().encode(s)); return [...new Uint8Array(b)].map(x=>x.toString(16).padStart(2,'0')).join(''); }
async function staffEmail(name){ return 't'+(await sha256('psum-staff:'+nameKey(name))).slice(0,24)+STAFF_DOMAIN; }

function thDate(d){ if(!d) return ''; const x = new Date(d+'T00:00:00'); return isNaN(x) ? d : x.toLocaleDateString('th-TH',{day:'numeric',month:'long',year:'numeric'}); }
function dateRange(p){ return dateOnly(p); }
function dateOnly(p){
  if(!p.startDate) return '';
  if(!p.endDate || p.endDate===p.startDate) return 'วันที่ ' + thDate(p.startDate);
  return 'วันที่ ' + thDate(p.startDate) + ' ถึงวันที่ ' + thDate(p.endDate);
}
function currentFY(){ const d=new Date(); return d.getFullYear()+543+(d.getMonth()>=9?1:0); }
function monthYearTH(){ return new Date().toLocaleDateString('th-TH',{month:'long',year:'numeric'}); }

// ติดคำไว้ด้วยกัน (ไม่ให้ตัดบรรทัดกลางคำ เช่น จำนวนเงินตัวหนังสือ) — คั่นทุกตัวอักษรด้วย Word Joiner
function glueTH(t){ t=String(t??''); try{ return [...new Intl.Segmenter('th',{granularity:'grapheme'}).segment(t)].map(x=>x.segment).join('\u2060'); }catch(e){ return t; } }
// ให้ตัดบรรทัดได้เฉพาะช่องว่าง (ไม่ตัดกลางกลุ่มคำ เช่น "ราย|ละเอียด" "เก้า|พัน") — กลุ่มคำยาว (>20 ตัว) ยังตัดได้ตามปกติ
function keepTH(t){ t=String(t??''); if(!/[\u0E00-\u0E7F]/.test(t)) return t;
  try{ const seg=new Intl.Segmenter('th',{granularity:'grapheme'});
    return t.split(/(\s+)/).map(w=>{ if(!w||/^\s+$/.test(w)) return w; const g=[...seg.segment(w)].map(x=>x.segment); return g.length<=20?g.join('\u2060'):w; }).join(''); }catch(e){ return t; } }
// "(…บาทถ้วน)" ที่ไม่ถูกตัดกลางคำ
const bahtParen=n=>glueTH('('+bahtText(n)+')');
function bahtText(n){
  n = Math.round(num(n)*100)/100;
  const [ip, sp] = n.toFixed(2).split('.');
  const D = ['','หนึ่ง','สอง','สาม','สี่','ห้า','หก','เจ็ด','แปด','เก้า'];
  const P = ['','สิบ','ร้อย','พัน','หมื่น','แสน'];
  function grp(s, eet){
    let out=''; const L=s.length;
    for(let i=0;i<L;i++){
      const d=+s[i], pos=L-1-i; if(!d) continue;
      if(pos===1 && d===1) out+='สิบ';
      else if(pos===1 && d===2) out+='ยี่สิบ';
      else if(pos===0 && d===1 && eet) out+='เอ็ด';
      else out+=D[d]+P[pos];
    }
    return out;
  }
  function read(s){
    s = s.replace(/^0+/,''); if(!s) return '';
    if(s.length>6) return read(s.slice(0,s.length-6))+'ล้าน'+grp(s.slice(-6).replace(/^0+/,''), true);
    return grp(s, s.length>1);
  }
  return (ip==='0' ? 'ศูนย์' : read(ip)) + 'บาท' + (sp==='00' ? 'ถ้วน' : read(sp)+'สตางค์');
}

const JUNK_COMMENT=/^(?:[-–—_.,\s0๐o]+|ไม่มี(?:ค่ะ|คะ|ครับ|นะคะ|จ้า)?|ไม่มีข้อเสนอแนะ|none|no|nothing|n\/?a|ok|.)$/i;
function parseItems(text){
  return lines(text).map(l => l.startsWith('#') ? {t:'h',text:l.replace(/^#+\s*/,'')} : {t:'q',text:l.replace(/^[-•\d.)\s]+/,'')||l});
}
function itemsToText(items){ return (items||[]).map(i => (i.t==='h'?'# ':'') + i.text).join('\n'); }

/* แบบทดสอบ: บรรทัดคำถาม ตามด้วยตัวเลือก ก. ข. ค. ง. — ใส่ * หน้าข้อที่ถูก */
const OPT_RE = /^(\*?)\s*([กขคงจฉ]|[a-fA-F])\s*[.)]\s*(.*)$/;
function parseTest(text){
  const qs=[], errors=[]; let cur=null;
  for(const raw of String(text||'').split('\n')){
    const l=raw.trim(); if(!l) continue;
    const m=l.match(OPT_RE);
    if(m && cur){ if(m[1]) cur.ans=cur.opts.length; cur.opts.push(m[3].replace(/^\*\s*/,'').trim()); continue; }
    if(m && !cur){ errors.push(`ตัวเลือก "${l}" ไม่มีคำถามนำหน้า`); continue; }
    cur={q:l.replace(/^\d+\s*[.)]\s*/,''),opts:[],ans:-1}; qs.push(cur);
  }
  qs.forEach((q,i)=>{
    if(q.opts.length<2) errors.push(`ข้อ ${i+1}: ต้องมีตัวเลือกอย่างน้อย 2 ตัว`);
    if(q.ans<0) errors.push(`ข้อ ${i+1}: ยังไม่ได้ใส่ * หน้าตัวเลือกที่ถูก`);
  });
  return {questions:qs, errors};
}
/* การสลับลำดับข้อ: คำตอบยังบันทึกตามลำดับข้อเดิมเสมอ จึงคิดคะแนนและเปรียบเทียบได้ตามปกติ */
function seededRng(str){ let h=1779033703^str.length; for(let i=0;i<str.length;i++){ h=Math.imul(h^str.charCodeAt(i),3432918353); h=h<<13|h>>>19; }
  let s=h>>>0; return ()=>{ s|=0; s=s+0x6D2B79F5|0; let t=Math.imul(s^s>>>15,1|s); t=t+Math.imul(t^t>>>7,61|t)^t; return ((t^t>>>14)>>>0)/4294967296; }; }
function shuffledIdx(n, rnd){ const a=[...Array(n).keys()]; for(let i=n-1;i>0;i--){ const j=Math.floor(rnd()*(i+1)); [a[i],a[j]]=[a[j],a[i]]; } return a; }
const SHUFFLE_MODES = {none:'ไม่สลับ (ก่อนเรียนและหลังเรียนลำดับเดียวกัน)', post:'สลับข้อในแบบทดสอบหลังเรียน (ทุกคนได้ลำดับเดียวกัน ใช้พิมพ์ลงกระดาษได้)', random:'สุ่มลำดับข้อทุกครั้ง (ผู้เรียนแต่ละคนได้ลำดับต่างกัน)'};
function testLayout(id, kind, test, staff){
  const Q=test.questions||[]; const mode=test.shuffle||'none'; let rnd=null;
  if(mode==='post' && kind==='post') rnd=seededRng(id+':post');
  else if(mode==='random' && !staff) rnd=Math.random;
  const qOrder = rnd ? shuffledIdx(Q.length,rnd) : [...Q.keys()];
  const optOrders = Q.map(q=> rnd && test.shuffleOpt ? shuffledIdx(q.opts.length,rnd) : [...q.opts.keys()]);
  return {qOrder, optOrders};
}
function testToText(qs){ return (qs||[]).map((q,i)=>`${i+1}. ${q.q}\n`+q.opts.map((o,j)=>`${j===q.ans?'*':''}${OPT_LABELS[j]||j+1}. ${o}`).join('\n')).join('\n\n'); }

function toast(msg){ const t=$('#toast'); if(!t) return; t.textContent=msg; t.classList.add('on'); clearTimeout(toast._t); toast._t=setTimeout(()=>t.classList.remove('on'),2800); }
function ask(msg, ok='ยืนยัน', danger=true){
  return new Promise(res=>{
    const m=document.createElement('div'); m.className='modal';
    m.innerHTML=`<div class="box"><p style="margin-top:0">${esc(msg)}</p><div class="row end"><button class="btn ghost" data-v="0">ยกเลิก</button><button class="btn ${danger?'danger':''}" data-v="1">${esc(ok)}</button></div></div>`;
    m.addEventListener('click',e=>{ const v=e.target.dataset.v; if(v!=null){ m.remove(); res(v==='1'); } });
    document.body.appendChild(m);
  });
}
/* เลือกโครงการเดิมเพื่อนำแบบประเมินความพึงพอใจมาใช้ (ให้ทุกโครงการประเมินด้วยเกณฑ์เดียวกัน) */
async function pickSurveySource(exceptId){
  let list=[]; try{ list=(await S.store.listProjects()).filter(p=>p.id!==exceptId && (p.items||[]).some(i=>i.t==='q')); }catch(e){ toast('โหลดรายชื่อโครงการไม่สำเร็จ'); return null; }
  if(!list.length){ toast('ยังไม่มีโครงการเดิมที่มีแบบประเมิน'); return null; }
  return new Promise(res=>{
    const m=document.createElement('div'); m.className='modal';
    m.innerHTML=`<div class="box" style="max-width:640px;max-height:88vh;display:flex;flex-direction:column">
      <h2 style="margin:0 0 8px">📋 เลือกแบบประเมินจากโครงการเดิม</h2>
      <input type="text" id="pkQ" placeholder="🔍 ค้นหาชื่อโครงการ / ปีงบประมาณ" style="margin-bottom:8px">
      <div id="pkL" style="overflow:auto;flex:1;min-height:120px;border:1px solid #dfe8e3;border-radius:10px"></div>
      <div id="pkP" style="display:none;overflow:auto;flex:1;min-height:120px;border:1px solid #dfe8e3;border-radius:10px;padding:10px 12px"></div>
      <div class="row end" style="margin-top:10px"><button class="btn ghost" id="pkBack" style="display:none">← เลือกโครงการอื่น</button><span class="spacer"></span><button class="btn ghost" id="pkX">ยกเลิก</button><button class="btn" id="pkOk" style="display:none">✔ ใช้ชุดคำถามนี้</button></div></div>`;
    document.body.appendChild(m);
    let cur=null; const close=v=>{ m.remove(); res(v); };
    const nq=p=>(p.items||[]).filter(i=>i.t==='q').length;
    const draw=()=>{ const q=$('#pkQ',m).value.trim().toLowerCase();
      const rows=list.filter(p=>!q||((p.name||'')+' '+(p.fiscalYear||'')).toLowerCase().includes(q));
      $('#pkL',m).innerHTML=rows.length?rows.map((p,i)=>`<div class="pkrow" data-i="${list.indexOf(p)}" style="padding:10px 12px;cursor:pointer;border-bottom:1px solid #eef3f0;${i%2?'background:#eaf5ef':''}">
        <b>${esc(p.name||'(ไม่มีชื่อ)')}</b><div class="muted small">ปีงบประมาณ ${esc(p.fiscalYear||'-')} · ${nq(p)} ข้อ${p.ownerName?' · '+esc(p.ownerName):''}</div></div>`).join(''):'<p class="muted" style="padding:12px">ไม่พบโครงการ</p>'; };
    const show=p=>{ cur=p; let n=0;
      $('#pkP',m).innerHTML=`<div style="font-weight:700;margin-bottom:6px">${esc(p.name||'')}</div>`+(p.items||[]).map(it=>it.t==='h'?`<div style="font-weight:700;color:#1d6b4a;margin:10px 0 4px">${esc(it.text)}</div>`:`<div style="padding:2px 0">${++n}. ${esc(it.text)}</div>`).join('');
      ['#pkL','#pkQ'].forEach(s=>$(s,m).style.display='none'); ['#pkP','#pkBack','#pkOk'].forEach(s=>$(s,m).style.display=''); };
    $('#pkQ',m).oninput=draw;
    $('#pkL',m).onclick=e=>{ const r=e.target.closest('.pkrow'); if(r) show(list[+r.dataset.i]); };
    $('#pkBack',m).onclick=()=>{ ['#pkP','#pkBack','#pkOk'].forEach(s=>$(s,m).style.display='none'); ['#pkL','#pkQ'].forEach(s=>$(s,m).style.display=''); };
    $('#pkOk',m).onclick=()=>close(cur);
    $('#pkX',m).onclick=()=>close(null);
    draw(); $('#pkQ',m).focus();
  });
}
function loadScript(src){ return new Promise((res,rej)=>{ const s=document.createElement('script'); s.src=src; s.onload=res; s.onerror=()=>rej(new Error('โหลดไม่สำเร็จ: '+src)); document.head.appendChild(s); }); }
async function download(blob, name){
  try{
    if(window.claude && typeof window.claude.use==='function'){
      const dl=await window.claude.use('downloads');
      if(dl){
        try{ await dl.save({filename:name,data:blob}); toast('บันทึกไฟล์แล้ว'); }
        catch(e){ if(e?.code!=='declined') toast('ดาวน์โหลดไม่สำเร็จ ('+(e?.code||e?.message||e)+')'); }
        return;
      }
    }
  }catch(e){}
  try{
    const a=document.createElement('a'); a.href=URL.createObjectURL(blob); a.download=name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(()=>URL.revokeObjectURL(a.href),8000);
    toast('กำลังดาวน์โหลด '+name);
  }catch(e){ toast('ดาวน์โหลดไม่ได้ในหน้านี้'); }
}
async function copyText(t){
  try{ await navigator.clipboard.writeText(t); toast('คัดลอกแล้ว'); }
  catch(e){ toast('คัดลอกไม่ได้ — กรุณาเลือกข้อความแล้วคัดลอกเอง'); }
}
function compressImage(file, maxSide){
  return new Promise((res,rej)=>{
    const url=URL.createObjectURL(file), img=new Image();
    img.onload=()=>{
      let w=img.naturalWidth, h=img.naturalHeight; const r=Math.min(1, maxSide/Math.max(w,h));
      w=Math.round(w*r); h=Math.round(h*r);
      const c=document.createElement('canvas'); c.width=w; c.height=h;
      const g=c.getContext('2d'); g.fillStyle='#fff'; g.fillRect(0,0,w,h); g.drawImage(img,0,0,w,h);
      let q=0.75, d=c.toDataURL('image/jpeg',q);
      while(d.length>650000 && q>0.35){ q-=0.1; d=c.toDataURL('image/jpeg',q); }
      URL.revokeObjectURL(url); res({data:d,w,h});
    };
    img.onerror=()=>{ URL.revokeObjectURL(url); rej(new Error('ไฟล์ภาพไม่ถูกต้อง')); };
    img.src=url;
  });
}
function learnerUrl(id, kind='j'){
  const u=new URL('index.html', location.href); u.hash=kind+'-'+id; return u.href;
}

/* อ่านรายชื่อบุคลากรจาก Excel: ต้องมีหัวตาราง ชื่อ และ เบอร์โทร (มี คำนำหน้า สกุล ตำแหน่ง ได้) */
async function readStaffExcel(file){
  if(!window.XLSX) await loadScript(XLSX_URL);
  const wb=XLSX.read(await file.arrayBuffer(),{type:'array'});
  const ws=wb.Sheets[wb.SheetNames[0]];
  const rows=XLSX.utils.sheet_to_json(ws,{header:1,raw:false,defval:''}).map(r=>r.map(c=>String(c??'').trim()));
  const hi=rows.findIndex(r=>r.some(c=>c==='ชื่อ'||c==='ชื่อ-สกุล') && r.some(c=>/เบอร์|โทร/.test(c)));
  if(hi<0) throw new Error('ไม่พบหัวตาราง "ชื่อ" และ "เบอร์โทร" ในไฟล์');
  const H=rows[hi]; const col=f=>H.findIndex(f);
  const cName=col(c=>c==='ชื่อ'||c==='ชื่อ-สกุล'), cPre=col(c=>c.includes('คำนำหน้า')),
        cSur=col(c=>c==='สกุล'||c==='นามสกุล'), cPos=col(c=>c.includes('ตำแหน่ง')), cTel=col(c=>/เบอร์|โทร/.test(c));
  const out=[];
  for(const r of rows.slice(hi+1)){
    let name=r[cName]||''; if(!name.trim()) continue;
    let surname=cSur>=0?r[cSur]:'';
    if(H[cName]==='ชื่อ-สกุล' && !surname){ const p=normName(name).split(' '); name=p[0]; surname=p.slice(1).join(' '); }
    const position=cPos>=0?r[cPos]:'';
    out.push({ prefix:cPre>=0?r[cPre]:'', name:normName(name), surname:surname.trim(), position,
      phone:normPhone(r[cTel]), role:(/ผู้บริหาร|ผู้อำนวยการ|แอดมิน|admin/i.test(position)||DEFAULT_ADMIN_NAMES.includes(normName(name)))?'admin':'teacher' });
  }
  return out;
}
function checkStaffRows(rows){
  const errs=[]; const seen={};
  rows.forEach((r,i)=>{
    if(!r.name) errs.push(`แถว ${i+1}: ไม่มีชื่อ`);
    if(r.phone.length<6) errs.push(`${r.name||'แถว '+(i+1)}: เบอร์โทรไม่ถูกต้อง`);
    const k=nameKey(r.name); if(seen[k]) errs.push(`ชื่อ "${r.name}" ซ้ำกัน — ระบบล็อกอินด้วยชื่ออย่างเดียว จึงต้องไม่ซ้ำ`); seen[k]=1;
  });
  if(!rows.some(r=>r.role==='admin')) errs.push('ต้องมีผู้ดูแลระบบ (แอดมิน) อย่างน้อย 1 คน');
  return errs;
}

/* ------------------------------------------------------------------ */
/* ข้อมูลสาธารณะที่ผู้เรียนเห็น (ไม่มีข้อมูลส่วนตัว)                    */
/* ------------------------------------------------------------------ */
/* ปิดรับจากผู้เรียนอัตโนมัติ เมื่อพ้นวันจัดกิจกรรมไปแล้ว 3 วัน (นับจากวันสิ้นสุด หรือวันเริ่มถ้าไม่มีวันสิ้นสุด) */
const CLOSE_AFTER_DAYS = 3;
// closeOverride: ผู้ดูแลเปิดรับต่อ (เวลาปิดใหม่) หรือปิดรับเอง — ถ้าไม่ได้ตั้งไว้ ปิดอัตโนมัติหลังวันสิ้นสุด 3 วัน
function closeAtOf(p){ if(p.closeOverride!=null) return p.closeOverride; const d=p.endDate||p.startDate; if(!d) return null; const t=new Date(d+'T23:59:59'); if(isNaN(t)) return null; return t.getTime()+CLOSE_AFTER_DAYS*86400000; }
const isExpired = x => !!(x && x.closeAt && Date.now()>x.closeAt);
const createdOf = p => p.createdAt || p.updatedAt || 0;
const byNewest = (a,b)=>createdOf(b)-createdOf(a);
const photoOrder=(a,b)=>((a.order??1e12+a.at)-(b.order??1e12+b.at));
function publicDoc(p, settings){
  const t=p.test||{}; const qs=t.questions||[];
  const sat={open:p.surveyOpen!==false, items:p.items||[]};
  const test={ questions:qs.map(q=>({q:q.q,opts:q.opts})), key:t.showScore!==false?qs.map(q=>q.ans):null,
    preOpen:!!t.preOpen&&qs.length>0, postOpen:!!t.postOpen&&qs.length>0, passPct:num(t.passPct)||60,
    shuffle:t.shuffle||'none', shuffleOpt:!!t.shuffleOpt };
  return { title:p.name||'', org:settings?.org||'', dateText:dateRange(p), location:p.location||'',
    responsible:p.responsible||'', active:sat.open||test.preOpen||test.postOpen, listed:(p.ptype&&p.ptype!=='subsidy')?['quality','staff'].includes(p.ptype):p.showLearner!==false, /* แสดงหน้าผู้เรียนตามประเภท: คุณวุฒิตามระดับ (แท็บผู้เรียน) และพัฒนาบุคลากร (แท็บครู) เท่านั้น */ aud:p.ptype==='staff'?'staff':'learner', sat, test, closeAt:closeAtOf(p), createdAt:createdOf(p)||Date.now(), updatedAt:Date.now() };
}

/* ------------------------------------------------------------------ */
/* ชั้นข้อมูล: โหมดทดลอง (localStorage)                                */
/* ------------------------------------------------------------------ */
class LocalStore{
  constructor(){ this.key='psum-demo-v3'; this.mem=null; }
  async init(){
    try{ this.mem=JSON.parse(localStorage.getItem(this.key)||'null'); }catch(e){ this.mem=null; }
    if(!this.mem){ this.mem={projects:{},responses:{},tests:{},photos:{},staff:{},settings:{...DEFAULT_SETTINGS}}; seedDemo(this.mem); this.persist(); }
    this.mem.tests ||= {}; this.mem.staff ||= {};
  }
  persist(){
    try{ localStorage.setItem(this.key, JSON.stringify(this.mem)); }
    catch(e){ if(String(e.name).includes('Quota')) toast('พื้นที่เก็บข้อมูลในเบราว์เซอร์เต็ม — ลองลบภาพบางส่วน'); }
  }
  reset(){ try{ localStorage.removeItem(this.key); sessionStorage.removeItem('psum-session'); }catch(e){} }
  // บัญชีผู้ใช้
  hasStaff(){ return Object.keys(this.mem.staff).length>0; }
  async currentUser(){ let e=null; try{ e=sessionStorage.getItem('psum-session'); }catch(x){} return e&&this.mem.staff[e] ? {email:e,...this.mem.staff[e]} : null; }
  async login(name, phone){
    const e=await staffEmail(name); const m=this.mem.staff[e];
    const raw=String(phone||'').trim();
    const ok = m && (m.ph===await sha256(raw) || m.ph===await sha256(normPhone(raw)));
    if(!ok) throw new Error('ชื่อหรือรหัสผ่านไม่ถูกต้อง');
    try{ sessionStorage.setItem('psum-session',e); }catch(x){}
    return {email:e,...m};
  }
  async checkPw(m, pw){ const raw=String(pw||'').trim(); return m.ph===await sha256(raw) || m.ph===await sha256(normPhone(raw)); }
  async recoveryInfo(){ const u=await this.currentUser(); const m=this.mem.staff[u.email]; return {email:m.recovery||'', verified:!!m.recovery}; }
  async setRecoveryEmail(pw, email){
    const u=await this.currentUser(); const m=this.mem.staff[u.email];
    if(!await this.checkPw(m,pw)) throw new Error('รหัสผ่านปัจจุบันไม่ถูกต้อง');
    m.recovery=email; this.persist();
  }
  async forgotPassword(name){
    const m=this.mem.staff[await staffEmail(name)];
    if(!m) throw new Error('ไม่พบชื่อนี้ในระบบ');
    if(!m.recovery) throw new Error('บัญชีนี้ยังไม่ได้ผูกอีเมลสำหรับกู้รหัสผ่าน กรุณาติดต่อแอดมิน');
    return {email:m.recovery, demo:true};
  }
  async changePassword(oldPw, newPw){
    const u=await this.currentUser(); const m=this.mem.staff[u.email]; const raw=String(oldPw||'').trim();
    if(!(m.ph===await sha256(raw) || m.ph===await sha256(normPhone(raw)))) throw new Error('รหัสผ่านเดิมไม่ถูกต้อง');
    m.ph=await sha256(newPw); this.persist();
  }
  async logout(){ try{ sessionStorage.removeItem('psum-session'); }catch(x){} }
  async listStaff(){ return Object.entries(this.mem.staff).map(([email,m])=>({email,...m,ph:undefined})); }
  async addStaff(rows){
    const rep=[];
    for(const r of rows){ const e=await staffEmail(r.name);
      this.mem.staff[e]={prefix:r.prefix||'',name:r.name,surname:r.surname||'',position:r.position||'',role:r.role,ph:await sha256(normPhone(r.phone))};
      rep.push({name:r.name,status:'สร้างแล้ว'}); }
    this.persist(); return rep;
  }
  async setupStaff(rows){ return this.addStaff(rows); }
  async updateStaff(email, data){ Object.assign(this.mem.staff[email], data); this.persist(); }
  async removeStaff(email){ delete this.mem.staff[email]; this.persist(); }
  // โครงการ
  async listProjects(){ this.reloadMem(); return Object.values(this.mem.projects).sort(byNewest); }
  async getProject(id){ return this.mem.projects[id] ? JSON.parse(JSON.stringify(this.mem.projects[id])) : null; }
  async saveProject(p){ const id=p.id||uid(); const now=Date.now(); this.mem.projects[id]={...p,id,createdAt:p.createdAt||now,updatedAt:now}; this.persist(); return id; }
  async deleteProject(id){ for(const k of ['projects','responses','tests','photos']) delete this.mem[k][id]; this.persist(); }
  async getPublic(id){ const p=this.mem.projects[id]; return p ? publicDoc(p, this.mem.settings) : null; }
  reloadMem(){ try{ const m=JSON.parse(localStorage.getItem(this.key)||'null'); if(m) this.mem=m; }catch(e){} }
  watch(fn){ const h=e=>{ if(e.key===this.key){ this.reloadMem(); fn(); } }; window.addEventListener('storage',h); return ()=>window.removeEventListener('storage',h); }
  watchPublic(id, cb){ return this.watch(async()=>cb(await this.getPublic(id))); }
  watchProject(pid, cb){ return this.watch(cb); }
  watchPublicList(cb){ return this.watch(async()=>cb(await this.listPublic())); }
  async listPublic(){ return Object.values(this.mem.projects).map(p=>({id:p.id,...publicDoc(p,this.mem.settings)})).filter(d=>d.active&&d.listed!==false).sort(byNewest); }
  async addResponse(pid,r){ (this.mem.responses[pid] ||= {})[uid()]=r; this.persist(); }
  async listResponses(pid){ this.reloadMem(); return Object.entries(this.mem.responses[pid]||{}).map(([id,r])=>({id,...r})).sort((a,b)=>a.at-b.at); }
  async deleteResponse(pid,rid){ delete (this.mem.responses[pid]||{})[rid]; this.persist(); }
  async addTest(pid,r){ (this.mem.tests[pid] ||= {})[uid()]=r; this.persist(); }
  async listTests(pid){ this.reloadMem(); return Object.entries(this.mem.tests[pid]||{}).map(([id,r])=>({id,...r})).sort((a,b)=>a.at-b.at); }
  async deleteTest(pid,rid){ delete (this.mem.tests[pid]||{})[rid]; this.persist(); }
  async listPhotos(pid){ return Object.entries(this.mem.photos[pid]||{}).map(([id,r])=>({id,...r})).sort(photoOrder); }
  async addPhoto(pid,ph){ (this.mem.photos[pid] ||= {})[uid()]={...ph,at:Date.now()}; this.persist(); }
  async updatePhoto(pid,id,data){ Object.assign(this.mem.photos[pid][id],data); this.persist(); }
  async deletePhoto(pid,id){ delete this.mem.photos[pid][id]; this.persist(); }
  async getSettings(){ return {...DEFAULT_SETTINGS, ...this.mem.settings}; }
  async getClasses(){ return this.mem.classes || DEFAULT_CLASSES; }
  async getYears(){ return this.mem.years || []; }
  async saveYears(list){ this.mem.years=list; this.persist(); }
  async saveClasses(list){ this.mem.classes=list; this.persist(); }
  async saveSettings(s){ this.mem.settings=s; this.persist(); }
  async getPlanData(){ this.reloadMem(); return this.mem.plandata?JSON.parse(JSON.stringify(this.mem.plandata)):null; }
  async savePlanData(d){ this.mem.plandata=d?JSON.parse(JSON.stringify(d)):null; this.persist(); }
  // โครงการที่เขียน (แบบ กผ-04)
  async listProposals(){ this.reloadMem(); return Object.values(this.mem.proposals||{}).map(x=>({...x})); }
  async getProposal(id){ this.reloadMem(); const p=(this.mem.proposals||{})[id]; return p?JSON.parse(JSON.stringify(p)):null; }
  async saveProposal(p){ const id=p.id||uid(); const now=Date.now(); (this.mem.proposals ||= {})[id]={...JSON.parse(JSON.stringify(p)),id,createdAt:p.createdAt||now,updatedAt:now}; this.persist(); return id; }
  async deleteProposal(id){ delete (this.mem.proposals||{})[id]; this.persist(); }
}

/* ------------------------------------------------------------------ */
/* เชื่อมต่อ Firestore ผ่าน REST API (fetch ธรรมดา)                     */
/* เร็วและเสถียรบนมือถือ/แอป LINE กว่า SDK แบบสตรีม และหน้าผู้เรียนไม่ต้อง */
/* โหลดไลบรารี Firebase เลย                                              */
/* ------------------------------------------------------------------ */
const fsEnc=v=>{ if(v===null||v===undefined||(typeof v==='number'&&!isFinite(v))) return {nullValue:null};
  if(typeof v==='boolean') return {booleanValue:v};
  if(typeof v==='number') return Number.isInteger(v)?{integerValue:String(v)}:{doubleValue:v};
  if(typeof v==='string') return {stringValue:v};
  if(Array.isArray(v)) return {arrayValue:{values:v.map(fsEnc)}};
  if(typeof v==='object') return {mapValue:{fields:fsFields(v)}};
  return {stringValue:String(v)}; };
const fsFields=o=>{ const f={}; for(const [k,v] of Object.entries(o||{})) if(v!==undefined) f[k]=fsEnc(v); return f; };
const fsDec=v=>{ if(!v||'nullValue' in v) return null; if('booleanValue' in v) return v.booleanValue; if('integerValue' in v) return Number(v.integerValue);
  if('doubleValue' in v) return Number(v.doubleValue); if('stringValue' in v) return v.stringValue; if('timestampValue' in v) return Date.parse(v.timestampValue);
  if('arrayValue' in v) return (v.arrayValue.values||[]).map(fsDec); if('mapValue' in v) return fsDecFields(v.mapValue.fields); return null; };
const fsDecFields=f=>{ const o={}; for(const k in (f||{})) o[k]=fsDec(f[k]); return o; };
const fsDoc=d=>({id:decodeURIComponent(d.name.split('/').pop()), ...fsDecFields(d.fields)});
const fsPath=p=>p.split('/').map(encodeURIComponent).join('/');
const fsFieldPath=parts=>parts.map(p=>/^[A-Za-z_][A-Za-z_0-9]*$/.test(p)?p:'`'+p.replace(/\\/g,'\\\\').replace(/`/g,'\\`')+'`').join('.');

class FsRest{
  constructor(cfg, tokenFn){ this.base=`https://firestore.googleapis.com/v1/projects/${cfg.projectId}/databases/(default)/documents`; this.tokenFn=tokenFn; }
  async req(method, url, body, token){
    const tk = token!==undefined ? token : await this.tokenFn();
    const headers={}; if(body) headers['Content-Type']='application/json'; if(tk) headers.Authorization='Bearer '+tk;
    const ctl=new AbortController(); const timer=setTimeout(()=>ctl.abort(),25000);
    let res;
    try{ res=await fetch(url,{method,headers,body:body?JSON.stringify(body):undefined,signal:ctl.signal,cache:'no-store'}); }
    catch(e){ const err=new Error(e.name==='AbortError'?'เชื่อมต่อช้าเกินไป':'เชื่อมต่ออินเทอร์เน็ตไม่ได้'); err.code='unavailable'; throw err; }
    finally{ clearTimeout(timer); }
    if(res.status===404 && method==='GET') return null;
    const j=await res.json().catch(()=>({}));
    if(!res.ok){ const st=(Array.isArray(j)?j[0]:j)?.error?.status||'';
      const err=new Error(st==='PERMISSION_DENIED'?'ไม่มีสิทธิ์ทำรายการนี้ (permission-denied)':((Array.isArray(j)?j[0]:j)?.error?.message||('HTTP '+res.status)));
      err.code=st==='PERMISSION_DENIED'?'permission-denied':st==='RESOURCE_EXHAUSTED'||res.status===429?'quota':(res.status>=500?'unavailable':st.toLowerCase());
      if(err.code==='quota') err.message='ระบบใช้งานเกินโควตาฟรีของ Firebase ในวันนี้';
      throw err; }
    return j;
  }
  async get(path, tk){ const j=await this.req('GET', this.base+'/'+fsPath(path), null, tk); return j?fsDoc(j):null; }
  async list(col, tk){ const out=[]; let page='';
    do{ const j=await this.req('GET', `${this.base}/${fsPath(col)}?pageSize=300${page?'&pageToken='+encodeURIComponent(page):''}`, null, tk);
      (j?.documents||[]).forEach(d=>out.push(fsDoc(d))); page=j?.nextPageToken||''; }while(page);
    return out; }
  wrote(path){ if(this.onWrite) this.onWrite(path); }
  async set(path, data, tk){ const r=await this.req('PATCH', this.base+'/'+fsPath(path), {fields:fsFields(data)}, tk); this.wrote(path); return r; }
  /* อัปเดตเฉพาะบางฟิลด์ (fieldPaths = [['members','x@y'], ['caption']]); ฟิลด์ที่ไม่มีใน data จะถูกลบ */
  async patch(path, data, fieldPaths, tk){
    const q=fieldPaths.map(fp=>'updateMask.fieldPaths='+encodeURIComponent(fsFieldPath(fp))).join('&');
    const r=await this.req('PATCH', `${this.base}/${fsPath(path)}?${q}`, {fields:fsFields(data)}, tk); this.wrote(path); return r; }
  async add(col, data, tk){ const j=await this.req('POST', this.base+'/'+fsPath(col), {fields:fsFields(data)}, tk); this.wrote(col+'/x'); return fsDoc(j); }
  async del(path, tk){ const r=await this.req('DELETE', this.base+'/'+fsPath(path), null, tk); this.wrote(path); return r; }
  async query(col, where, tk){
    const sq={from:[{collectionId:col}]}; if(where) sq.where={fieldFilter:{field:{fieldPath:where[0]},op:where[1],value:fsEnc(where[2])}};
    const j=await this.req('POST', this.base+':runQuery', {structuredQuery:sq}, tk);
    return (j||[]).filter(x=>x.document).map(x=>fsDoc(x.document)); }
  async count(parent, col, tk){
    const j=await this.req('POST', `${this.base}/${fsPath(parent)}:runAggregationQuery`,
      {structuredAggregationQuery:{structuredQuery:{from:[{collectionId:col}]},aggregations:[{alias:'n',count:{}}]}}, tk);
    return Number(j?.[0]?.result?.aggregateFields?.n?.integerValue||0); }
}
const newId=()=>{ const c='ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789'; let s=''; const r=crypto.getRandomValues(new Uint8Array(20)); for(const x of r) s+=c[x%62]; return s; };
/* ทำงานซ้ำเป็นระยะ เฉพาะตอนที่หน้าจอเปิดอยู่ (ประหยัดเน็ตและโควตา) */
function poll(fn, ms){ let stop=false; const tick=async()=>{ if(stop) return; if(document.visibilityState!=='hidden'){ try{ await fn(); }catch(e){} } if(!stop) t=setTimeout(tick,ms); };
  let t=setTimeout(tick,0); const vis=()=>{ if(document.visibilityState==='visible'&&!stop){ clearTimeout(t); tick(); } };
  document.addEventListener('visibilitychange',vis); return ()=>{ stop=true; clearTimeout(t); document.removeEventListener('visibilitychange',vis); }; }

class FireStore{
  async init(){
    this.r=new FsRest(FIREBASE_CONFIG, async()=>{ try{ return this.auth?.currentUser ? await this.auth.currentUser.getIdToken() : null; }catch(e){ return null; } });
    this.members=null;
    /* แคชในหน่วยความจำ: ลดจำนวนการอ่านฐานข้อมูล (Firebase ฟรีอ่านได้ 50,000 ครั้ง/วัน) */
    this.cache=new Map();
    this.r.onWrite=path=>{ const parent=path.split('/').slice(0,-1).join('/'); for(const k of [...this.cache.keys()]) if(k===path||k===parent||k.startsWith(path+'/')||(parent&&k.startsWith(parent))) this.cache.delete(k); };
    if(PAGE_MODE==='admin') await this.ensureAuth();
  }
  async cached(key, ttl, fn){ const c=this.cache.get(key); if(c && Date.now()-c.t<ttl) return c.v; const v=await fn(); this.cache.set(key,{t:Date.now(),v}); return v; }
  invalidate(prefix){ for(const k of [...this.cache.keys()]) if(k.startsWith(prefix)) this.cache.delete(k); }
  /* โหลดเฉพาะ Firebase Authentication (เล็กกว่าการโหลด Firestore SDK มาก) */
  async ensureAuth(){
    if(this.auth) return;
    const b=`https://www.gstatic.com/firebasejs/${FB_VER}/`;
    await loadScript(b+'firebase-app-compat.js'); await loadScript(b+'firebase-auth-compat.js');
    if(!firebase.apps.length) firebase.initializeApp(FIREBASE_CONFIG);
    this.auth=firebase.auth();
  }
  sec(){ return firebase.apps.find(a=>a.name==='sec') || firebase.initializeApp(FIREBASE_CONFIG,'sec'); }
  waitAuth(){ return new Promise(res=>{ const un=this.auth.onAuthStateChanged(u=>{ un(); res(u); }); }); }
  hasStaff(){ return true; }
  async loadMembers(tk){ const d=tk?await this.r.get('meta/staff',tk):await this.cached('meta/staff',60000,()=>this.r.get('meta/staff')); return d?.members||{}; }
  async currentUser(){
    await this.ensureAuth();
    const u=this.auth.currentUser || await this.waitAuth(); if(!u) return null;
    try{ this.members=await this.loadMembers(); }catch(e){ if(e.code==='unavailable') throw e; this.members={}; }
    let key=u.email;
    if(!this.members[key]){ try{ const a=await this.r.get('aliases/'+u.email); if(a) key=a.key; }catch(e){} }
    const m=this.members[key]; if(!m){ await this.auth.signOut(); return null; }
    this.loginKey=key;
    return {email:key,...m};
  }
  async login(name, phone){
    await this.ensureAuth();
    const key=await staffEmail(name);
    let real=''; try{ const d=await this.r.get('logins/'+key,null); if(d) real=d.email||''; }catch(e){}
    const raw=String(phone||'').trim(), norm=normPhone(raw);
    const hard=e=>/network|too-many|operation-not-allowed|unauthorized-domain/.test(e.code||'');
    const tryPw=async em=>{ try{ await this.auth.signInWithEmailAndPassword(em, raw); }
      catch(e1){ if(norm && norm!==raw && !hard(e1)) await this.auth.signInWithEmailAndPassword(em, norm); else throw e1; } };
    try{
      if(real){ try{ await tryPw(real); }catch(e2){ if(hard(e2)) throw e2; await tryPw(key); } }
      else await tryPw(key);
    }
    catch(e){ const c=e.code||'';
      throw new Error(/network/i.test(c)?'เชื่อมต่ออินเทอร์เน็ตไม่ได้'
        : c==='auth/operation-not-allowed'?'ยังไม่ได้เปิดใช้ Email/Password ใน Firebase Authentication'
        : c==='auth/unauthorized-domain'?'โดเมนนี้ยังไม่ได้เพิ่มใน Authorized domains ของ Firebase'
        : c==='auth/too-many-requests'?'ลองผิดหลายครั้งเกินไป กรุณารอสักครู่แล้วลองใหม่'
        : 'ชื่อหรือรหัสผ่านไม่ถูกต้อง (หรือยังไม่ได้นำเข้ารายชื่อบุคลากร)'); }
    const u=await this.currentUser(); if(!u) throw new Error('บัญชีนี้ไม่ได้รับสิทธิ์เข้าใช้ระบบ');
    return u;
  }
  async logout(){ if(this.auth) await this.auth.signOut(); }
  async reauth(pw){
    const u=this.auth.currentUser; const raw=String(pw||'').trim();
    const tryCred=async p=>u.reauthenticateWithCredential(firebase.auth.EmailAuthProvider.credential(u.email,p));
    try{ try{ await tryCred(raw); }catch(e){ if(normPhone(raw)&&normPhone(raw)!==raw) await tryCred(normPhone(raw)); else throw e; } }
    catch(e){ throw new Error(/too-many/.test(e.code||'')?'ลองผิดหลายครั้งเกินไป กรุณารอสักครู่':'รหัสผ่านปัจจุบันไม่ถูกต้อง'); }
  }
  async recoveryInfo(){
    const key=this.loginKey||this.auth.currentUser.email; let email='';
    try{ const d=await this.r.get('logins/'+key); if(d) email=d.email||''; }catch(e){}
    return {email, verified: !!email && this.auth.currentUser.email===email};
  }
  /* ผูกอีเมลจริง: Firebase ส่งลิงก์ยืนยัน เมื่อกดแล้วบัญชีจะใช้อีเมลนี้ (ยังล็อกอินด้วยชื่อเหมือนเดิม) */
  async setRecoveryEmail(pw, email){
    await this.reauth(pw);
    const u=this.auth.currentUser, key=this.loginKey||u.email;
    await this.r.set('aliases/'+email,{key});
    await this.r.set('logins/'+key,{email});
    this.auth.languageCode='th';
    try{ await u.verifyBeforeUpdateEmail(email); }
    catch(e){ throw new Error(e.code==='auth/email-already-in-use'?'อีเมลนี้ถูกใช้กับบัญชีอื่นแล้ว':e.code==='auth/invalid-email'?'รูปแบบอีเมลไม่ถูกต้อง':'ส่งอีเมลยืนยันไม่สำเร็จ: '+(e.code||e.message)); }
  }
  async forgotPassword(name){
    await this.ensureAuth();
    const key=await staffEmail(name); let email='';
    try{ const d=await this.r.get('logins/'+key,null); if(d) email=d.email||''; }catch(e){}
    if(!email) throw new Error('ชื่อนี้ยังไม่ได้ผูกอีเมลสำหรับกู้รหัสผ่าน (หรือพิมพ์ชื่อไม่ถูก) กรุณาติดต่อแอดมิน');
    this.auth.languageCode='th';
    try{ await this.auth.sendPasswordResetEmail(email); }
    catch(e){ throw new Error(e.code==='auth/user-not-found'?'อีเมลนี้ยังไม่ได้กดยืนยัน กรุณาติดต่อแอดมิน':'ส่งอีเมลไม่สำเร็จ: '+(e.code||e.message)); }
    return {email};
  }
  async changePassword(oldPw, newPw){
    const u=this.auth.currentUser; const raw=String(oldPw||'').trim();
    const tryCred=async pw=>u.reauthenticateWithCredential(firebase.auth.EmailAuthProvider.credential(u.email,pw));
    try{ try{ await tryCred(raw); }catch(e){ if(normPhone(raw)&&normPhone(raw)!==raw) await tryCred(normPhone(raw)); else throw e; } }
    catch(e){ throw new Error(/too-many/.test(e.code||'')?'ลองผิดหลายครั้งเกินไป กรุณารอสักครู่':'รหัสผ่านเดิมไม่ถูกต้อง'); }
    try{ await u.updatePassword(newPw); }
    catch(e){ throw new Error(e.code==='auth/weak-password'?'รหัสผ่านใหม่ต้องมีอย่างน้อย 6 ตัวอักษร':'เปลี่ยนรหัสผ่านไม่สำเร็จ: '+(e.code||e.message)); }
  }
  async listStaff(){ const m=await this.loadMembers(); return Object.entries(m).map(([email,v])=>({email,...v})); }
  async makeAccount(sa, email, phone){
    try{ await sa.createUserWithEmailAndPassword(email, phone); return 'สร้างแล้ว'; }
    catch(e){ if(e.code==='auth/email-already-in-use') return 'มีบัญชีอยู่แล้ว (ใช้รหัสเดิม)'; throw e; }
    finally{ try{ await sa.signOut(); }catch(x){} }
  }
  member(r){ return {prefix:r.prefix||'',name:r.name,surname:r.surname||'',position:r.position||'',role:r.role}; }
  async mergeMembers(add, tk){ const keys=Object.keys(add); if(!keys.length) return;
    await this.r.patch('meta/staff',{members:add},keys.map(k=>['members',k]),tk); }
  /* ตั้งค่าครั้งแรก: สร้างบัญชีผู้ดูแลก่อน แล้วบันทึกรายชื่อ จากนั้นสร้างบัญชีที่เหลือ */
  async setupStaff(rows, onProgress=()=>{}){
    await this.ensureAuth();
    const sa=this.sec().auth();
    const members={}; for(const r of rows) members[await staffEmail(r.name)]=this.member(r);
    const admin=rows.find(r=>r.role==='admin'); const ae=await staffEmail(admin.name);
    try{ await sa.createUserWithEmailAndPassword(ae, admin.phone); }
    catch(e){ if(e.code==='auth/email-already-in-use') await sa.signInWithEmailAndPassword(ae, admin.phone); else throw e; }
    try{ await this.mergeMembers(members, await sa.currentUser.getIdToken()); }
    catch(e){ await sa.signOut(); throw new Error('ระบบตั้งค่าไว้แล้ว ให้ผู้ดูแลระบบเพิ่มบุคลากรจากเมนู "บุคลากร" แทน'); }
    await sa.signOut();
    const rep=[{name:admin.name,status:'สร้างแล้ว (ผู้ดูแลระบบ)'}];
    for(const r of rows){ if(r===admin) continue; onProgress(r.name);
      try{ rep.push({name:r.name,status:await this.makeAccount(sa, await staffEmail(r.name), r.phone)}); }
      catch(e){ rep.push({name:r.name,status:'ผิดพลาด: '+(e.code||e.message)}); } }
    return rep;
  }
  /* แอดมินเพิ่มบุคลากร: บันทึกสิทธิ์ก่อน แล้วสร้างบัญชีด้วย app สำรอง (ไม่ทำให้แอดมินหลุดจากระบบ) */
  async addStaff(rows, onProgress=()=>{}){
    const add={}; for(const r of rows) add[await staffEmail(r.name)]=this.member(r);
    await this.mergeMembers(add);
    const sa=this.sec().auth(); const rep=[];
    for(const r of rows){ onProgress(r.name);
      try{ rep.push({name:r.name,status:await this.makeAccount(sa, await staffEmail(r.name), r.phone)}); }
      catch(e){ rep.push({name:r.name,status:'ผิดพลาด: '+(e.code||e.message)}); } }
    return rep;
  }
  async updateStaff(email, data){ const m=await this.loadMembers(); await this.mergeMembers({[email]:{...(m[email]||{}),...data}}); }
  async removeStaff(email){ await this.r.patch('meta/staff',{},[['members',email]]); }
  async listProjects(){ return (await this.cached('projects',60000,()=>this.r.list('projects'))).map(x=>({...x})).sort(byNewest); }
  async getProject(id){ const p=await this.cached('projects/'+id+'/doc',30000,()=>this.r.get('projects/'+id)); return p?JSON.parse(JSON.stringify(p)):null; }
  async saveProject(p){
    const {id, ...data}=p; data.updatedAt=Date.now(); if(!data.createdAt) data.createdAt=data.updatedAt;
    const pid=id||newId();
    await this.r.set('projects/'+pid, data);
    await this.r.set('surveys/'+pid, publicDoc(data, S.settings));
    return pid;
  }
  async deleteProject(id){
    for(const sub of ['responses','tests','photos']){
      const docs=await this.r.list(`projects/${id}/${sub}`);
      await Promise.all(docs.map(d=>this.r.del(`projects/${id}/${sub}/${d.id}`)));
    }
    await this.r.del('projects/'+id);
    await this.r.del('surveys/'+id);
  }
  // โครงการที่เขียน (แบบ กผ-04)
  async listProposals(){ return (await this.cached('proposals',60000,()=>this.r.list('proposals'))).map(x=>({...x})); }
  async getProposal(id){ const p=await this.r.get('proposals/'+id); return p?JSON.parse(JSON.stringify(p)):null; }
  async saveProposal(p){ const {id,...data}=JSON.parse(JSON.stringify(p)); data.updatedAt=Date.now(); if(!data.createdAt) data.createdAt=data.updatedAt;
    const pid=id||newId(); await this.r.set('proposals/'+pid, data); return pid; }
  async deleteProposal(id){ await this.r.del('proposals/'+id); }
  async getPublic(id){ return this.r.get('surveys/'+id, null); }
  async listPublic(){ return (await this.r.query('surveys',['active','EQUAL',true],null)).filter(d=>d.listed!==false).sort(byNewest); }
  /* อัปเดตอัตโนมัติ: ตรวจจำนวนคำตอบทุก 6 วินาที (ใช้โควตาน้อยมาก) */
  watchProject(pid, cb){ let sig=null;
    return poll(async()=>{ const [a,b]=await Promise.all([this.r.count('projects/'+pid,'responses'),this.r.count('projects/'+pid,'tests')]);
      const s=a+'|'+b; if(sig!==null && s!==sig) cb(); sig=s; }, 15000); }
  /* หน้าผู้เรียน: ตรวจทุก 30 วินาที ไม่เกิน 20 นาที (ประหยัดโควตา เพราะผู้เรียนหลายร้อยคนเปิดพร้อมกัน) */
  watchPublic(id, cb){ let last=null; const until=Date.now()+20*60000;
    return poll(async()=>{ if(Date.now()>until) return; const d=await this.getPublic(id); const j=JSON.stringify(d&&{...d,updatedAt:0}); if(last!==null && j!==last) cb(d); last=j; }, 30000); }
  watchPublicList(cb){ let last=null; const until=Date.now()+10*60000;
    return poll(async()=>{ if(Date.now()>until) return; const l=await this.listPublic(); const j=JSON.stringify(l.map(x=>[x.id,x.active,x.test?.preOpen,x.test?.postOpen,x.sat?.open,x.closeAt])); if(last!==null && j!==last) cb(l); last=j; }, 60000); }
  async addResponse(pid,r){ await this.r.add(`projects/${pid}/responses`, r, null); }
  async listResponses(pid){ return (await this.cached(`projects/${pid}/responses`,90000,()=>this.r.list(`projects/${pid}/responses`))).map(x=>({...x})).sort((a,b)=>a.at-b.at); }
  async deleteResponse(pid,rid){ await this.r.del(`projects/${pid}/responses/${rid}`); }
  async addTest(pid,r){ await this.r.add(`projects/${pid}/tests`, r, null); }
  async listTests(pid){ return (await this.cached(`projects/${pid}/tests`,90000,()=>this.r.list(`projects/${pid}/tests`))).map(x=>({...x})).sort((a,b)=>a.at-b.at); }
  async deleteTest(pid,rid){ await this.r.del(`projects/${pid}/tests/${rid}`); }
  async listPhotos(pid){ return (await this.cached(`projects/${pid}/photos`,1800000,()=>this.r.list(`projects/${pid}/photos`))).map(x=>({...x})).sort(photoOrder); }
  async addPhoto(pid,ph){ await this.r.add(`projects/${pid}/photos`, {...ph,at:Date.now()}); }
  async updatePhoto(pid,id,data){ await this.r.patch(`projects/${pid}/photos/${id}`, data, Object.keys(data).map(k=>[k])); }
  async deletePhoto(pid,id){ await this.r.del(`projects/${pid}/photos/${id}`); }
  async getSettings(){ try{ const d=await this.cached('settings/main',600000,()=>this.r.get('settings/main')); return {...DEFAULT_SETTINGS, ...(d||{}), id:undefined}; }catch(e){ return {...DEFAULT_SETTINGS}; } }
  async saveSettings(s){ await this.r.set('settings/main', s); }
  // ข้อมูลบทที่ 1–2 ของแผนปฏิบัติการ (Firestore ไม่รองรับ array ซ้อน จึงเก็บเป็น JSON)
  async getPlanData(){ const d=await this.cached('settings/plandata',60000,()=>this.r.get('settings/plandata')); try{ return d?.json?JSON.parse(d.json):null; }catch(e){ return null; } }
  async savePlanData(d){ if(d) await this.r.set('settings/plandata',{json:JSON.stringify(d),updatedAt:Date.now()}); else await this.r.del('settings/plandata').catch(()=>{}); }
  async getYears(){ try{ const d=await this.cached('meta/years',600000,()=>this.r.get('meta/years')); return d?.list||[]; }catch(e){ return []; } }
  async saveYears(list){ await this.r.set('meta/years',{list}); }
  async getClasses(){ try{ const d=await this.cached('meta/classes',600000,()=>this.r.get('meta/classes', this.auth?.currentUser?undefined:null)); return d ? d.list||[] : DEFAULT_CLASSES; }catch(e){ return DEFAULT_CLASSES; } }
  async saveClasses(list){ await this.r.set('meta/classes',{list}); }
}

/* ------------------------------------------------------------------ */
/* ข้อมูลตัวอย่างสำหรับโหมดทดลอง                                       */
/* ------------------------------------------------------------------ */
function seedDemo(mem){
  let s=20261113; const rnd=()=>{ s|=0; s=s+0x6D2B79F5|0; let t=Math.imul(s^s>>>15,1|s); t=t+Math.imul(t^t>>>7,61|t)^t; return ((t^t>>>14)>>>0)/4294967296; };
  const pick=a=>a[Math.floor(rnd()*a.length)];
  const id='demo1'; const items=parseItems(DEFAULT_ITEMS); const nq=items.filter(i=>i.t==='q').length;
  const test=parseTest(`1. ดอกหญ้าที่เหมาะสำหรับทำไม้กวาดควรมีลักษณะอย่างไร
ก. สดและมีความชื้น
*ข. แห้งสนิท ไม่มีเชื้อรา
ค. ตัดมาใหม่ภายใน 1 วัน
ง. มีสีเขียวเข้ม
2. ก่อนนำดอกหญ้ามามัด ควรทำอย่างไรก่อน
*ก. ฟาดเอาเมล็ดและเศษออก
ข. แช่น้ำค้างคืน
ค. ทาสีให้สวยงาม
ง. ตัดให้สั้นที่สุด
3. วัสดุใดนิยมใช้ทำด้ามไม้กวาดดอกหญ้า
ก. เหล็กเส้น
ข. ท่อพีวีซีเท่านั้น
*ค. ไม้ไผ่หรือหวาย
ง. กระดาษแข็ง
4. การมัดดอกหญ้าให้แน่นควรใช้วัสดุใด
ก. หนังยาง
*ข. ลวดหรือเชือกไนลอน
ค. เทปใส
ง. ด้ายเย็บผ้า
5. ข้อใดช่วยยืดอายุการใช้งานของไม้กวาด
ก. วางไม้กวาดโดยให้ดอกหญ้ากดกับพื้น
*ข. แขวนไม้กวาดเมื่อไม่ใช้งาน
ค. ล้างน้ำทุกวัน
ง. ตากแดดจัดทั้งวัน
6. การกำหนดราคาขายไม้กวาดควรคำนึงถึงข้อใดมากที่สุด
*ก. ต้นทุนวัสดุและค่าแรง
ข. ราคาที่สูงที่สุดในตลาด
ค. ความชอบของผู้ผลิต
ง. สีของด้าม
7. ข้อใดเป็นช่องทางจำหน่ายที่เหมาะกับกลุ่มอาชีพในชุมชน
ก. ขายเฉพาะในครอบครัว
*ข. ตลาดนัดชุมชนและช่องทางออนไลน์
ค. ส่งออกต่างประเทศทันที
ง. ไม่ต้องจำหน่าย
8. การเก็บดอกหญ้าควรทำในช่วงใด
*ก. ช่วงที่ดอกหญ้าแก่เต็มที่
ข. ช่วงที่ดอกยังอ่อน
ค. ช่วงฝนตกหนัก
ง. เวลาใดก็ได้
9. ข้อใดคือความปลอดภัยในการใช้มีดตัดแต่งดอกหญ้า
ก. ตัดเข้าหาตัว
*ข. ตัดออกจากตัวและเก็บมีดให้เรียบร้อย
ค. ใช้มีดทื่อเพื่อความปลอดภัย
ง. วางมีดไว้บนพื้น
10. ประโยชน์ของการรวมกลุ่มผลิตไม้กวาดคือข้อใด
ก. ทำให้ต้นทุนสูงขึ้น
ข. แข่งขันกันเองในชุมชน
*ค. ลดต้นทุนและเพิ่มอำนาจต่อรอง
ง. ลดคุณภาพสินค้า`).questions;
  mem.projects[id]={ id, name:'โครงการอบรมอาชีพการทำไม้กวาดดอกหญ้า', fiscalYear:String(currentFY()),
    responsible:'นางสาวตัวอย่าง ใจดี', responsiblePos:'ครู ศกร.', owner:'', ownerName:'',
    rationale:'ตำบลมีดอกหญ้าเป็นวัตถุดิบในท้องถิ่นจำนวนมาก แต่ประชาชนส่วนใหญ่ยังไม่มีความรู้ในการแปรรูปเพื่อสร้างรายได้ ศูนย์ส่งเสริมการเรียนรู้ระดับอำเภอเทิงจึงจัดโครงการนี้ขึ้น เพื่อให้ประชาชนมีความรู้และทักษะในการทำไม้กวาดดอกหญ้า สามารถนำไปเป็นอาชีพเสริมเพิ่มรายได้ให้ครอบครัว',
    objectives:'เพื่อให้ผู้เข้าร่วมมีความรู้และทักษะในการทำไม้กวาดดอกหญ้า\nเพื่อให้ผู้เข้าร่วมสามารถนำความรู้ไปประกอบอาชีพเสริมได้',
    targetGroup:'ประชาชนทั่วไปในตำบลเวียง', targetQty:25,
    targetQual:'ผู้เข้าร่วมโครงการมีความรู้และทักษะในการทำไม้กวาดดอกหญ้า และมีความพึงพอใจในระดับมากขึ้นไป', targetQualPct:80,
    startDate:new Date(Date.now()-86400000).toISOString().slice(0,10), endDate:new Date(Date.now()+86400000).toISOString().slice(0,10), location:'ศาลาอเนกประสงค์ หมู่ 3 ตำบลเวียง อำเภอเทิง จังหวัดเชียงราย',
    budgetSource:'งบดำเนินงาน', budgetPlanned:9000, budgetSpent:8650,
    method:'ประชุมวางแผนและเสนอโครงการเพื่อขออนุมัติ\nประสานวิทยากรและกลุ่มเป้าหมาย\nทดสอบความรู้ก่อนเรียน\nจัดอบรมภาคทฤษฎีและภาคปฏิบัติ 3 วัน\nทดสอบความรู้หลังเรียนและประเมินความพึงพอใจ\nสรุปผลการดำเนินงาน',
    results:'ผู้เข้าร่วมสามารถทำไม้กวาดดอกหญ้าได้ด้วยตนเองคนละ 2–3 ด้าม และมีผู้เข้าร่วม 6 คนรวมกลุ่มกันผลิตเพื่อจำหน่าย',
    problems:'ดอกหญ้าบางส่วนยังไม่แห้งสนิท ทำให้ต้องเลื่อนการฝึกปฏิบัติบางขั้นตอน',
    suggestions:'ควรจัดอบรมต่อยอดด้านการออกแบบบรรจุภัณฑ์และการตลาดออนไลน์',
    actualQty:'', items, surveyOpen:true,
    test:{questions:test, preOpen:true, postOpen:true, showScore:true, passPct:60}, updatedAt:Date.now() };
  const fn=['สมศรี','บุญมา','อำไพ','ประยูร','จันทร์เพ็ญ','สมบัติ','แสงเดือน','คำปัน','บัวผัน','ทองใบ','นงลักษณ์','สุพัตรา','อินทร','ศรีนวล','วันเพ็ญ','จำปา','บุญศรี','คำแปง','ศรีไพร','มณี','สมพร','ดวงใจ','พิมพ์'];
  const ln=['ใจดี','คำมา','ปัญญาดี','แก้วมูล','สุขสม','ทองคำ','อินต๊ะ','ศรีวงค์','บุญเรือง','จันทร์แก้ว'];
  const comments=['อยากให้จัดอบรมอีก','ได้ความรู้มาก นำไปทำขายได้','อยากให้สอนเรื่องการขายออนไลน์','ระยะเวลาสั้นไปนิด','วิทยากรสอนเข้าใจง่าย'];
  const R={}, T={};
  for(let k=0;k<23;k++){
    const female=rnd()<0.75; const name=(female?pick(['นาง','นางสาว']):'นาย')+fn[k]+' '+pick(ln);
    const room=roomLabel(DEFAULT_CLASSES[[2,10,0][k%3]]); const level=pick([EDU_LEVELS[0],EDU_LEVELS[1],EDU_LEVELS[1],EDU_LEVELS[2],EDU_LEVELS[2],EDU_LEVELS[2]]);
    const sid=String(6710000000+k*137+11);
    const base=rnd()<0.6?5:4;
    const scores=Array.from({length:nq},()=>{ const r=rnd(); return Math.max(3,Math.min(5, r<0.65?base:(r<0.85?base-1:5))); });
    const t0=Date.now()-86400000;
    R['r'+k]={ name, gender:female?'หญิง':'ชาย',
      age:pick([AGES[1],AGES[1],AGES[1],AGES[2],AGES[2],AGES[3]]), level, room,
      scores, comment:rnd()<0.3?pick(comments):'', at:t0+86400000*2+k*60000 };
    const ans=p=>test.map(q=>rnd()<p?q.ans:(q.ans+1+Math.floor(rnd()*3))%4);
    T['a'+k]={kind:'pre',name,sid,level,room,answers:ans(0.42),at:t0+k*60000};
    if(k<21) T['b'+k]={kind:'post',name,sid,level,room,answers:ans(0.76),at:t0+86400000*2+k*60000};
  }
  mem.responses[id]=R; mem.tests[id]=T;
}

/* ------------------------------------------------------------------ */
/* สถิติ                                                               */
/* ------------------------------------------------------------------ */
function msd(vals){
  const n=vals.length; if(!n) return {n:0,mean:0,sd:0};
  const mean=vals.reduce((a,b)=>a+b,0)/n;
  const sd=n>1 ? Math.sqrt(vals.reduce((a,b)=>a+(b-mean)**2,0)/(n-1)) : 0;
  return {n,mean,sd};
}
function computeStats(p, resps){
  const items=p.items||[]; const rows=[]; let qi=0, cur=null; const all=[];
  const valid=v=>Number.isFinite(v)&&v>=1&&v<=5;
  for(const it of items){
    if(it.t==='h'){ cur={t:'h',text:it.text,vals:[]}; rows.push(cur); continue; }
    const vals=resps.map(r=>r.scores?.[qi]).filter(valid);
    const s=msd(vals); rows.push({t:'q',text:it.text,qi,...s,lvl:level(s.mean)});
    if(cur) cur.vals.push(...vals); all.push(...vals); qi++;
  }
  for(const r of rows) if(r.t==='h'){ Object.assign(r,msd(r.vals)); r.lvl=level(r.mean); delete r.vals; }
  const overall=msd(all); overall.lvl=level(overall.mean);
  const perPerson=resps.map(r=>msd((r.scores||[]).filter(valid)).mean).filter(x=>x>0);
  const good=perPerson.filter(m=>m>=3.51).length;
  const dist=(key,labels)=>{ const c={}; resps.forEach(r=>{ const v=r[key]||'ไม่ระบุ'; c[v]=(c[v]||0)+1; });
    const keys=[...labels.filter(l=>c[l]), ...Object.keys(c).filter(k=>!labels.includes(k))];
    return keys.map(k=>({label:k,n:c[k],pct:pct(c[k],resps.length)})); };
  const n=resps.length;
  const actual = p.actualQty!=='' && p.actualQty!=null ? num(p.actualQty) : n;
  return { n, rows, overall, pctGood:pct(good,perPerson.length), actual,
    gender:dist('gender',GENDERS), age:dist('age',AGES), level:dist('level',EDU_LEVELS), room:dist('room',[]),
    // ข้อเสนอแนะ: ถ้าผู้ดูแลแก้ไขไว้ ใช้ฉบับที่แก้ ไม่เช่นนั้นตัดคำตอบที่ไม่มีความหมาย เช่น 0, -, ไม่มี
    comments:(typeof p.commentsEdit==='string')?lines(p.commentsEdit):resps.map(r=>(r.comment||'').trim()).filter(c=>c && !JUNK_COMMENT.test(c)),
    rawComments:resps.map(r=>(r.comment||'').trim()).filter(c=>c && !JUNK_COMMENT.test(c)) };
}
/* จับคู่ก่อน-หลังเรียนด้วยรหัสนักศึกษา (ถ้าเป็นตัวเลขอย่างน้อย 5 หลัก) ไม่เช่นนั้นใช้ชื่อ
   ป้องกันกรณีหลายคนกรอกรหัสเดียวกัน เช่น "0" หรือ "-" แล้วถูกนับรวมเป็นคนเดียว */
const learnerKey=r=>{ const sid=String(r.sid||'').replace(/[\s-]/g,''); return /^\d{5,}$/.test(sid)?'id:'+sid:'n:'+nameKey(r.name); };
function testStats(p, rows, classes){
  const Q=p.test?.questions||[], N=Q.length, cut=num(p.test?.passPct)||60;
  const sc=r=>Q.reduce((s,q,i)=>s+((r.answers||[])[i]===q.ans?1:0),0);
  const lk=learnerKey;
  const tries={}; rows.forEach(r=>{ const k=r.kind+'|'+lk(r); tries[k]=(tries[k]||0)+1; });
  // ก่อนเรียน: ใช้ครั้งล่าสุด · หลังเรียน: ใช้คะแนนครั้งที่ดีที่สุด (ทำซ้ำได้ไม่จำกัด)
  const latest=k=>{ const m=new Map(); rows.filter(r=>r.kind===k).sort((a,b)=>a.at-b.at).forEach(r=>{ const x={...r,score:sc(r)}, cur=m.get(lk(r));
    if(k==='post' && cur && cur.score>x.score) return; m.set(lk(r),x); }); return [...m.values()]; };
  const pre=latest('pre'), post=latest('post');
  const sum=a=>{ const s=msd(a.map(x=>x.score)); const pass=a.filter(x=>N&&pct(x.score,N)>=cut).length; return {...s,pm:pct(s.mean,N),pass,passP:pct(pass,a.length)}; };
  const preM=new Map(pre.map(x=>[lk(x),x])), postM=new Map(post.map(x=>[lk(x),x]));
  const keys=[...new Set([...preM.keys(),...postM.keys()])];
  const learners=keys.map(k=>{ const a=preM.get(k), b=postM.get(k), x=b||a; return {key:k, postTries:tries['post|'+k]||0, name:x.name, sid:x.sid||'', room:x.room||'', level:x.level||'', pre:a?a.score:null, post:b?b.score:null}; })
    .sort((a,b)=>(a.room||'').localeCompare(b.room||'','th')||String(a.sid).localeCompare(String(b.sid)));
  // แสดงทุกห้องในรายการห้องเรียน (รวมห้องที่ยังไม่มีผู้ทำ = 0) แล้วต่อด้วยห้องอื่นที่พบในข้อมูล
  const roomNames=[]; const rk=new Set();
  [...(classes||[]).map(roomLabel), ...learners.map(l=>l.room||'ไม่ระบุ')].forEach(r=>{ const k=roomKey(r); if(!rk.has(k)){ rk.add(k); roomNames.push(r); } });
  const rooms=roomNames.map(r=>{ const L=learners.filter(l=>roomKey(l.room||'ไม่ระบุ')===roomKey(r)); const a=msd(L.filter(l=>l.pre!=null).map(l=>l.pre)), b=msd(L.filter(l=>l.post!=null).map(l=>l.post));
    return {room:r, preN:a.n, preM:a.mean, postN:b.n, postM:b.mean}; });
  const pairs=learners.filter(l=>l.pre!=null&&l.post!=null);
  const improved=pairs.filter(l=>l.post>l.pre).length;
  const diff=msd(pairs.map(l=>l.post-l.pre));
  const items=Q.map((q,i)=>({q:q.q, pre:pct(pre.filter(r=>(r.answers||[])[i]===q.ans).length,pre.length), post:pct(post.filter(r=>(r.answers||[])[i]===q.ans).length,post.length)}));
  return {N,cut,pre,post,preS:sum(pre),postS:sum(post),learners,rooms,pairs,improved,diff,items,has:N>0&&(pre.length+post.length)>0};
}
function testText(ts){
  if(!ts.has) return '';
  const parts=[`ผลการทดสอบความรู้ (คะแนนเต็ม ${ts.N} คะแนน) พบว่า`];
  if(ts.pre.length) parts.push(`ก่อนเรียนมีผู้ทำแบบทดสอบ ${ts.pre.length} คน คะแนนเฉลี่ย ${f2(ts.preS.mean)} คะแนน (ร้อยละ ${f2(ts.preS.pm)})`);
  if(ts.post.length) parts.push(`${ts.pre.length?'และ':''}หลังเรียนมีผู้ทำแบบทดสอบ ${ts.post.length} คน คะแนนเฉลี่ย ${f2(ts.postS.mean)} คะแนน (ร้อยละ ${f2(ts.postS.pm)}) ผ่านเกณฑ์ร้อยละ ${ts.cut} จำนวน ${ts.postS.pass} คน คิดเป็นร้อยละ ${f2(ts.postS.passP)}`);
  let s=parts.join(' ');
  if(ts.pairs.length) s+=` เมื่อเปรียบเทียบผู้เรียนที่ทำแบบทดสอบทั้งสองครั้งจำนวน ${ts.pairs.length} คน พบว่าคะแนนหลังเรียน${ts.diff.mean>=0?'สูงกว่า':'ต่ำกว่า'}ก่อนเรียนเฉลี่ย ${f2(Math.abs(ts.diff.mean))} คะแนน และมีผู้เรียนที่มีคะแนนเพิ่มขึ้น ${ts.improved} คน คิดเป็นร้อยละ ${f2(pct(ts.improved,ts.pairs.length))}`;
  return s;
}
function satisfactionText(p, st){
  const tq=num(p.targetQualPct)||80; const parts=[];
  parts.push(`ผู้เข้าร่วมโครงการมีความพึงพอใจโดยรวมอยู่ในระดับ${st.overall.lvl} (x̄ = ${f2(st.overall.mean)}, S.D. = ${f2(st.overall.sd)}, คิดเป็นร้อยละ ${f2(st.overall.mean*20)}) และผู้เข้าร่วมร้อยละ ${f2(st.pctGood)} มีความพึงพอใจในระดับมากขึ้นไป ซึ่ง${st.pctGood>=tq?'บรรลุ':'ยังไม่บรรลุ'}เป้าหมายเชิงคุณภาพที่กำหนดไว้ร้อยละ ${tq}`);
  const secs=st.rows.filter(r=>r.t==='h'&&r.n); const qs=st.rows.filter(r=>r.t==='q'&&r.n);
  if(secs.length>1){ const s=[...secs].sort((a,b)=>b.mean-a.mean);
    parts.push(`เมื่อพิจารณาเป็นรายด้าน พบว่า ${s[0].text}มีค่าเฉลี่ยสูงสุด (x̄ = ${f2(s[0].mean)}) ส่วน${s.at(-1).text}มีค่าเฉลี่ยต่ำสุด (x̄ = ${f2(s.at(-1).mean)})`); }
  if(qs.length>1){ const s=[...qs].sort((a,b)=>b.mean-a.mean);
    parts.push(`เมื่อพิจารณาเป็นรายข้อ พบว่า ข้อที่มีค่าเฉลี่ยสูงสุด คือ ${s[0].text} (x̄ = ${f2(s[0].mean)}) และข้อที่มีค่าเฉลี่ยต่ำสุด คือ ${s.at(-1).text} (x̄ = ${f2(s.at(-1).mean)})`); }
  return parts.join(' ');
}
function autoSummary(p, st, ts){
  const t=num(p.targetQty); const parts=[];
  let s=`จากการดำเนิน${p.name||'โครงการ'}${p.startDate?' ระหว่าง'+dateRange(p):''}${p.location?' ณ '+p.location:''} มีผู้เข้าร่วมโครงการจำนวน ${st.actual} คน`;
  if(t) s+=` จากเป้าหมาย ${t} คน คิดเป็นร้อยละ ${f2(pct(st.actual,t))} ซึ่ง${st.actual>=t?'บรรลุ':'ยังไม่บรรลุ'}เป้าหมายเชิงปริมาณ`;
  parts.push(s);
  if(ts && ts.has) parts.push(testText(ts));
  if(st.n) parts.push(`จากการประเมินความพึงพอใจของผู้เข้าร่วมโครงการจำนวน ${st.n} คน พบว่า ` + satisfactionText(p,st));
  return parts.join(' ');
}

/* ------------------------------------------------------------------ */
/* สถานะแอปและการนำทาง                                                 */
/* ------------------------------------------------------------------ */
const S={ store:null, settings:{...DEFAULT_SETTINGS}, user:null, firebase:!!FIREBASE_CONFIG, ready:false };
const isAdmin = () => S.user?.role==='admin';
const inFrame = (()=>{ try{ return window.self!==window.top; }catch(e){ return true; } })();

const withTimeout=(p,ms,msg)=>Promise.race([p,new Promise((_,rej)=>setTimeout(()=>rej(new Error(msg)),ms))]);
function showRetry(msg){
  app.innerHTML=`<div class="card sv" style="text-align:center;padding:30px 18px"><div style="font-size:40px">📶</div><h2>โหลดไม่สำเร็จ</h2>
    <p>${esc(msg)}</p><p class="muted small">ตรวจสอบสัญญาณอินเทอร์เน็ต แล้วกดลองใหม่ ถ้าเปิดจากแอป LINE ให้กด ⋯ แล้วเลือก "เปิดในเบราว์เซอร์"</p>
    <button class="btn" onclick="location.reload()" style="font-size:17px;padding:10px 26px">🔄 ลองใหม่</button></div>`;
}
function showQuota(){
  app.innerHTML=`<div class="card sv" style="text-align:center;padding:30px 18px"><div style="font-size:40px">⏳</div><h2>ระบบใช้งานเกินโควตาของวันนี้</h2>
    <p>Firebase แบบฟรีจำกัดจำนวนการอ่านข้อมูลต่อวัน ตอนนี้ใช้ครบแล้ว<br><b>ระบบจะกลับมาใช้ได้เองประมาณ 15:00 น.</b> (รีเซ็ตทุกวัน)</p>
    <p class="muted small">ข้อมูลที่บันทึกไว้แล้วไม่หาย · ผู้ดูแลระบบสามารถเปลี่ยนเป็นแผน Blaze เพื่อไม่ให้ติดโควตาได้</p>
    <button class="btn" onclick="location.reload()">🔄 ลองใหม่</button></div>`;
}
async function boot(){
  try{
    S.store = S.firebase ? new FireStore() : new LocalStore();
    await withTimeout(S.store.init(), 25000, 'เชื่อมต่อระบบช้าเกินไป');
    if(PAGE_MODE==='admin'){
      S.user=await withTimeout(S.store.currentUser(), 20000, 'ตรวจสอบการเข้าสู่ระบบไม่สำเร็จ');
      if(!S.firebase || S.user) S.settings=await withTimeout(S.store.getSettings(), 15000, 'โหลดข้อมูลหน่วยงานไม่สำเร็จ');
    }
  }catch(e){ drawHeader(); if(e.code==='quota') showQuota(); else showRetry(e.message); return; }
  S.ready=true; drawHeader(); route();
}
window.addEventListener('hashchange',()=>S.ready&&route());

function drawHeader(){
  const h=$('#hdr'); if(!h) return;
  const org=S.settings.org;
  h.classList.toggle('glow', MODE==='learner');
  let mb=$('#menubar');
  if(!mb){ mb=document.createElement('nav'); mb.id='menubar'; mb.className='menubar'; h.after(mb); }
  mb.innerHTML=''; mb.style.display='none'; document.body.classList.toggle('hasside', MODE!=='learner' && !!S.user);
  if(MODE==='learner'){
    h.innerHTML=`${!S.firebase?'<span class="badge" style="position:absolute;right:8px;bottom:6px;z-index:3;background:#b23a3a;font-size:11px">โหมดทดลอง</span>':''}<img class="logo" src="logo.png" alt=""><div class="brand brand-lg"><span class="shine"><span class="shine-text">${esc(org)}</span></span><small>แบบทดสอบและแบบประเมินสำหรับผู้เรียน</small></div>`;
    return;
  }
  h.innerHTML=`<img class="logo" src="logo.png" alt=""><div class="brand">ระบบสรุปผลการดำเนินโครงการ<small>${esc(org)}</small></div>
    <nav>${S.user?`<span class="who">👤 ${esc(S.user.name)}${isAdmin()?' (ผู้ดูแล)':''}</span><a href="#password">🔑 เปลี่ยนรหัสผ่าน</a><button id="logoutBtn">ออกจากระบบ</button>`:''}
      ${!S.firebase?'<span class="badge">โหมดทดลอง</span>':''}</nav>`;
  if(S.user){
    mb.innerHTML=`<div class="mbin"><a href="#home" data-v="home">โครงการ</a>${typeof renderWriter==='function'?'<a href="#write" data-v="write">📝 เขียนโครงการ</a>':''}${typeof renderPlan==='function'?'<a href="#aplan" data-v="aplan">📘 แผนปฏิบัติการประจำปี</a>':''}${typeof renderAnnual==='function'?'<a href="#arep" data-v="arep">📗 สรุปผลการดำเนินงานประจำปี</a>':''}<a href="#summary" data-v="summary">สรุปรายปี</a><a href="#find" data-v="find">🔍 ค้นหาผู้เรียน</a>${isAdmin()?'<a href="#staff" data-v="staff">บุคลากร</a><a href="#rooms" data-v="rooms">ห้องเรียน</a><a href="#org" data-v="org">ตั้งค่าหน่วยงาน</a>':''}</div>`;
    mb.style.display=''; markMenu();
    mb.insertAdjacentHTML('afterbegin','<div class="mbhead">เมนู</div>');
  }
  if($('#logoutBtn')) $('#logoutBtn').onclick=async()=>{ await S.store.logout(); S.user=null; drawHeader(); location.hash='login'; route(); };
}

function markMenu(){
  const v=(location.hash.slice(1).split('-')[0])||'home';
  const map={p:'home',edit:'home',r:'home',test:'home',sumpdf:'summary',wpdf:'write',apdata:'aplan'};
  $$('#menubar a').forEach(a=>a.classList.toggle('on', a.dataset.v===(map[v]||v)));
}
async function route(){
  const h=decodeURIComponent(location.hash.slice(1));
  markMenu();
  const i=h.indexOf('-'); const view=i<0?h:h.slice(0,i); const id=i<0?'':h.slice(i+1);
  if(S.unsub){ try{ S.unsub(); }catch(e){} S.unsub=null; } S.watchPid=null; window.onbeforeunload=null;
  document.getElementById('app')?.classList.toggle('wide', view==='summary');
  setMbh();
  window.scrollTo(0,0);
  const want = PAGE_MODE==='admin' || ADMIN_VIEWS.includes(view) ? 'admin' : (['pre','post','sat'].includes(view) && MODE==='admin' ? 'admin' : 'learner');
  if(want!==MODE){ MODE=want; if(MODE==='admin' && !S.user){ S.user=await S.store.currentUser(); if(S.user) S.settings=await S.store.getSettings(); } drawHeader(); }
  try{
    if(view==='pre'||view==='post') return await renderTest(id, view);
    if(view==='sat') return await renderSurvey(id);
    if(MODE==='learner'){
      if(view==='j') return await renderJoin(id);
      return await renderLearnerHome(view==='teacher'?'staff':'learner');
    }
    if(view==='setup') return await renderSetup();
    if(!S.user){ if(!S.firebase && !S.store.hasStaff()) return renderSetup(); return renderLogin(); }
    if(view==='new') return await renderEdit(null);
    if(view==='edit') return await renderEdit(id);
    if(view==='p') return await renderProject(id);
    if(view==='r') return await renderReport(id);
    if(view==='test') return await renderTestEditor(id);
    if(view==='org' && isAdmin()) return await renderSettings();
    if(view==='staff' && isAdmin()) return await renderStaff();
    if(view==='rooms' && isAdmin()) return await renderRooms();
    if(view==='password') return renderPassword();
    if(view==='find') return await renderFind();
    if(view==='summary') return await renderSummary();
    if(view==='sumpdf') return await renderSummaryPdf(id);
    if(view==='write' && typeof renderWriter==='function') return await renderWriter(id);
    if(view==='wpdf' && typeof renderWriterPdf==='function') return await renderWriterPdf(id);
    if(view==='aplan' && typeof renderPlan==='function') return await renderPlan();
    if(view==='apdata' && typeof renderPlanData==='function') return await renderPlanData();
    if(view==='arep' && typeof renderAnnual==='function') return await renderAnnual();
    return await renderHome();
  }catch(e){
    console.error(e);
    if(e.code==='quota') return showQuota();
    if(/unavailable|network|timeout|ช้าเกินไป|offline/i.test((e.code||'')+' '+e.message)) return showRetry('เชื่อมต่อฐานข้อมูลไม่ได้');
    app.innerHTML=`<div class="card"><h2>เกิดข้อผิดพลาด</h2><p>${esc(e.message||e)}</p><a class="btn ghost" href="#">กลับหน้าหลัก</a></div>`;
  }
}

/* ================================================================== */
/*                         หน้าสำหรับผู้เรียน                           */
/* ================================================================== */
/* รหัสเข้าส่วนครูและบุคลากร (เก็บเป็นค่าแฮช ไม่เก็บรหัสจริงในโค้ด) — กันผู้เรียนกดเข้าไปทำเล่น */
const TGATE_HASH='f261990dc988d2f97d2a8826623123cf06e70a24befa98bbaa14e6a04cde1e84';
const TGATE_KEY='psum-tgate';
async function sha256hex(t){ const b=await crypto.subtle.digest('SHA-256',new TextEncoder().encode(t)); return [...new Uint8Array(b)].map(x=>x.toString(16).padStart(2,'0')).join(''); }
function tgateOk(){ if(MODE==='admin'&&S.user) return true; try{ const v=JSON.parse(localStorage.getItem(TGATE_KEY)||'null'); return !!v && v.h===TGATE_HASH && Date.now()<v.until; }catch(e){ return false; } }
// แสดงช่องกรอกรหัส แล้วคืนค่า true เมื่อผ่าน (ถ้ายังไม่ผ่าน จะวาดหน้ากรอกรหัสแทนและคืนค่า false)
function teacherGate(){
  if(tgateOk()) return true;
  app.innerHTML=`<div class="sv"><div class="row" style="margin-bottom:8px"><a href="#" class="backbtn">← กลับหน้าผู้เรียน</a></div>
    <form class="card" id="tgf" style="text-align:center;padding:28px 20px;border-top:6px solid #4a3f8f">
      <div style="font-size:42px">👩‍🏫🔒</div><h2 style="margin:6px 0">สำหรับครูและบุคลากร</h2>
      <p class="muted">กรุณากรอกรหัสเข้าใช้งานส่วนของครูและบุคลากร</p>
      <div style="position:relative;max-width:260px;margin:0 auto 10px"><input type="password" id="tgin" inputmode="numeric" autocomplete="off" placeholder="รหัสเข้าใช้งาน" style="width:100%;margin:0;text-align:center;font-size:20px;letter-spacing:2px;padding-right:44px;padding-left:44px">
        <button type="button" id="tgeye" title="แสดงรหัส" aria-label="แสดงรหัส" style="position:absolute;right:6px;top:50%;transform:translateY(-50%);background:none;border:0;font-size:22px;cursor:pointer;padding:4px 6px;line-height:1">👁️</button></div>
      <div><button class="btn" style="background:#4a3f8f;border-color:#4a3f8f;font-size:17px;padding:10px 28px">เข้าสู่ส่วนครู</button></div>
      <div class="err" id="tgerr" style="margin-top:8px"></div>
      <p class="muted small" style="margin-top:12px">ผู้เรียน ไม่ต้องเข้าส่วนนี้ — กด "กลับหน้าผู้เรียน"</p></form></div>`;
  $('#tgin').focus();
  $('#tgeye').onclick=()=>{ const i=$('#tgin'); const show=i.type==='password'; i.type=show?'text':'password'; $('#tgeye').textContent=show?'🙈':'👁️'; $('#tgeye').title=show?'ซ่อนรหัส':'แสดงรหัส'; i.focus(); };
  $('#tgf').onsubmit=async e=>{ e.preventDefault();
    const v=$('#tgin').value.replace(/[\s-]/g,'');
    if(v && await sha256hex('psum-teacher:'+v)===TGATE_HASH){
      try{ const eod=new Date(); eod.setHours(23,59,59,999); localStorage.setItem(TGATE_KEY,JSON.stringify({h:TGATE_HASH,until:eod.getTime()})); /* ใช้ได้ถึงสิ้นวัน — กรอกรหัสใหม่ทุกวัน */ }catch(x){}
      route(); }
    else { $('#tgerr').textContent='รหัสไม่ถูกต้อง'; $('#tgin').select(); } };
  return false;
}
async function renderLearnerHome(aud='learner'){
  if(aud==='staff' && !teacherGate()) return;
  app.innerHTML='<div class="empty">กำลังโหลด…</div>';
  let all=await S.store.listPublic(); const pick=l=>l.filter(d=>(d.aud||'learner')===aud); let list=pick(all);
  const nStaff=all.filter(d=>d.aud==='staff').length;
  const tabs=`<div class="audtabs"><a href="#" class="${aud==='learner'?'on':''}">👩‍🎓 สำหรับผู้เรียน</a><a href="#teacher" class="${aud==='staff'?'on staff':''}">👩‍🏫 สำหรับครูและบุคลากร${nStaff?` <span class="pill">${nStaff}</span>`:''}</a></div>`;
  if(aud==='staff'){
    app.innerHTML=`${tabs}
    <div class="lhero staff"><h1>สำหรับครูและบุคลากร</h1><div>โครงการพัฒนาบุคลากร — เลือกโครงการที่ท่านเข้าร่วม แล้วทำแบบประเมินความพึงพอใจ (และแบบทดสอบ ถ้ามี)</div></div>
    ${!S.firebase?'<div class="note"><b>โหมดทดลอง:</b> ข้อมูลเก็บในเบราว์เซอร์เครื่องนี้เท่านั้น</div>':''}
    <input type="search" id="lq" placeholder="🔍 ค้นหาชื่อโครงการ" style="margin-bottom:14px">
    <div class="lcards" id="lc"></div>`;
  } else app.innerHTML=`${tabs}
    <div class="lhero"><h1>สวัสดีครับ/ค่ะ ผู้เรียนทุกท่าน</h1><div>เลือกโครงการหรือกิจกรรมที่เข้าร่วม แล้วทำแบบทดสอบก่อนเรียน หลังเรียน และแบบประเมินความพึงพอใจ</div></div>
    ${!S.firebase?'<div class="note"><b>โหมดทดลอง:</b> ข้อมูลเก็บในเบราว์เซอร์เครื่องนี้เท่านั้น</div>':''}
    <input type="search" id="lq" placeholder="🔍 ค้นหาชื่อโครงการ" style="margin-bottom:14px">
    <div class="lcards" id="lc"></div>`;
  const pills=d=>`${d.test.preOpen?'<span class="pill">ก่อนเรียน</span>':''}${d.test.postOpen?'<span class="pill">หลังเรียน</span>':''}${d.sat.open?'<span class="pill">ประเมินความพึงพอใจ</span>':''}`;
  const draw=()=>{
    const q=$('#lq').value.trim().toLowerCase();
    const rows=list.filter(d=>(!q||d.title.toLowerCase().includes(q)) && !(d.closeAt && Date.now()>d.closeAt+30*86400000))
      .sort((a,b)=>(isExpired(a)-isExpired(b))||byNewest(a,b));
    $('#lc').innerHTML=rows.length?rows.map(d=>isExpired(d)
      ? `<div class="lcard off"><b>${esc(d.title)}</b><div class="muted small">${esc(d.dateText)}${d.location?' · '+esc(d.location):''}</div>
         <div class="row" style="margin-top:8px"><span class="pill off">ปิดรับแล้ว</span></div></div>`
      : `<a class="lcard" href="#j-${esc(d.id)}"><b>${esc(d.title)}</b>
      <div class="muted small">${esc(d.dateText)}${d.location?' · '+esc(d.location):''}</div>
      <div class="row" style="margin-top:8px;gap:6px">${pills(d)}</div></a>`).join('')
      :`<div class="empty" style="grid-column:1/-1">${aud==='staff'?'ยังไม่มีโครงการพัฒนาบุคลากรที่เปิดให้ทำแบบประเมิน':'ยังไม่มีโครงการที่เปิดให้ทำแบบทดสอบหรือแบบประเมิน'}</div>`;
  };
  $('#lq').oninput=draw; draw();
  S.unsub=S.store.watchPublicList(l=>{ all=l; list=pick(l); draw(); });
}
async function renderJoin(id){
  app.innerHTML='<div class="empty">กำลังโหลด…</div>';
  let d=await S.store.getPublic(id);
  if(!d){ app.innerHTML='<div class="card sv"><h2>ไม่พบโครงการ</h2><p>ลิงก์อาจไม่ถูกต้อง กรุณาสแกน QR Code อีกครั้ง</p><a href="#" class="backbtn">← โครงการทั้งหมด</a></div>'; return; }
  if(d.aud==='staff' && !teacherGate()) return;
  setAud(d.aud); saveInfo({lastProject:id});
  let exp=false;
  const btn=(href,ic,t,open,sub,done)=>`<a class="bigbtn ${open?'':'off'}" href="${href}"><span class="ic">${ic}</span><span style="flex:1">${t}<small>${open?sub:(exp?'ปิดรับแล้ว':'ยังไม่เปิดให้ทำ · หน้านี้จะอัปเดตเองเมื่อครูเปิด')}</small></span>${done?'<span class="donetag">✓ ทำแล้ว</span>':''}</a>`;
  let prev=null;
  const draw=()=>{
    const nq=(d.test.questions||[]).length; const done=(savedInfo().done||{})[id]||{};
    exp=isExpired(d)&&!(MODE==='admin'&&S.user);
    if(exp){ d={...d,test:{...d.test,preOpen:false,postOpen:false},sat:{...d.sat,open:false}}; }
    app.innerHTML=`<div class="sv">
      <div class="row" style="margin-bottom:8px"><a href="#${d.aud==='staff'?'teacher':''}" class="backbtn">← โครงการทั้งหมด</a></div>
      ${d.aud==='staff'?'<div class="audnote">👩‍🏫 โครงการสำหรับ<b>ครูและบุคลากร</b> — ผู้เรียนไม่ต้องทำแบบประเมินนี้</div>':''}
      <div class="card"><div class="muted small">${esc(d.org)}</div><h1>${esc(d.title)}</h1><div class="muted small">${esc(d.dateText)}${d.location?' · '+esc(d.location):''}</div></div>
      ${exp?'<div class="note" style="font-size:16px">โครงการนี้<b>ปิดรับแล้ว</b> เนื่องจากเลยวันจัดกิจกรรมมาเกิน 3 วัน หากมีข้อสงสัยกรุณาติดต่อครูผู้รับผิดชอบ</div>':''}
      <div class="big">
        ${btn('#pre-'+esc(id),'📝','แบบทดสอบก่อนเรียน',d.test.preOpen,`${nq} ข้อ · ทำก่อนเริ่มกิจกรรม`,done.pre)}
        ${btn('#post-'+esc(id),'✅','แบบทดสอบหลังเรียน',d.test.postOpen,`${nq} ข้อ · ทำหลังจบกิจกรรม`,done.post)}
        ${btn('#sat-'+esc(id),'⭐','แบบประเมินความพึงพอใจ',d.sat.open,'ใช้เวลาประมาณ 3 นาที',done.sat)}
      </div></div>`;
    if(prev){ const opened=[[!prev.test.preOpen&&d.test.preOpen,'แบบทดสอบก่อนเรียน'],[!prev.test.postOpen&&d.test.postOpen,'แบบทดสอบหลังเรียน'],[!prev.sat.open&&d.sat.open,'แบบประเมินความพึงพอใจ']].filter(x=>x[0]).map(x=>x[1]);
      if(opened.length) toast('ครูเปิด '+opened.join(' และ ')+' แล้ว'); }
    prev=d;
  };
  draw();
  S.unsub=S.store.watchPublic(id, nd=>{ if(nd){ d=nd; draw(); } });
}
const markDone=(id,kind)=>{ const i=savedInfo(); const done=i.done||{}; done[id]={...(done[id]||{}),[kind]:true}; saveInfo({done}); };
// ข้อมูลผู้ตอบที่จำไว้ในเครื่อง แยกระหว่างผู้เรียนกับครู/บุคลากร (ไม่ให้ข้อมูลปนกันเมื่อใช้เครื่องเดียวกัน)
let INFO_KEY='psum-learner2';
const setAud=a=>{ INFO_KEY=a==='staff'?'psum-staff1':'psum-learner2'; };
const savedInfo=()=>{ try{ return JSON.parse(localStorage.getItem(INFO_KEY)||'{}'); }catch(e){ return {}; } };
const saveInfo=o=>{ try{ localStorage.setItem(INFO_KEY,JSON.stringify({...savedInfo(),...o})); }catch(e){} };
const chipsHTML=(name,opts,sel)=>`<div class="chips">${opts.map((o,i)=>`<input type="radio" name="${name}" id="${name}${i}" value="${esc(o)}" ${o===sel?'checked':''}><label for="${name}${i}">${esc(o)}</label>`).join('')}</div>`;
function roomSelect(classes, sel){
  return `<select name="room"><option value="">-- เลือกศูนย์ / ครูประจำกลุ่ม --</option>${classes.map(c=>{ const l=roomLabel(c); return `<option ${l===sel?'selected':''}>${esc(l)}</option>`; }).join('')}</select>`;
}
/* ช่องข้อมูลผู้เรียน (ใช้ทั้งแบบทดสอบและแบบประเมิน) */
function learnerFields(classes, pre, opt){
  const v=pre||{};
  return `${opt.noName?'':`<div class="q" data-req="prefix"><div class="qt">คำนำหน้า</div>${chipsHTML('prefix',PREFIXES,v.prefix)}</div>`}
    ${opt.noName?'':`<div class="q" data-req="name"><div class="qt">ชื่อ-สกุล <span class="muted small">(ไม่ต้องพิมพ์คำนำหน้า)</span></div><input type="text" name="name" maxlength="150" value="${esc(v.name||'')}" autocomplete="name" placeholder="เช่น สมชาย ใจดี"></div>`}
    ${opt.sid?`<div class="q" data-req="sid"><div class="qt">รหัสนักศึกษา</div><input type="text" name="sid" maxlength="30" inputmode="numeric" value="${esc(v.sid||'')}"></div>`:''}
    ${opt.gender?`<div class="q" data-req="gender"><div class="qt">เพศ</div>${chipsHTML('gender',GENDERS,v.gender)}</div>`:''}
    ${opt.age?`<div class="q" data-req="age"><div class="qt">อายุ</div>${chipsHTML('age',AGES,v.age)}</div>`:''}
    ${opt.staff?`<div class="q" data-req="level"><div class="qt">ตำแหน่ง</div>${chipsHTML('level',STAFF_POS,v.level)}</div>`
    :`<div class="q" data-req="level"><div class="qt">ระดับชั้น</div>${chipsHTML('level',EDU_LEVELS,v.level)}</div>
    <div class="q" data-req="room"><div class="qt">เรียนอยู่ห้องเรียน</div>${roomSelect(classes,v.room)}</div>`}`;
}
function bindLearnerFields(f){
  const clr=e=>{ const q=e.target.closest('.q'); if(q) q.classList.remove('miss'); };
  f.addEventListener('change',clr); f.addEventListener('input',clr);
  $$('input[name=prefix]',f).forEach(r=>r.addEventListener('change',()=>{ const g=PREFIX_GENDER[r.value]; const gi=g&&$(`input[name=gender][value="${g}"]`,f); if(gi) gi.checked=true; }));
}
function checkRequired(f){
  let first=null;
  $$('.q[data-req]',f).forEach(q=>{ const k=q.dataset.req; const el=f.elements[k];
    const ok = el && (el.tagName==='SELECT'||el.type==='text') ? !!el.value.trim() : !!$(`input[name="${k}"]:checked`,f);
    q.classList.toggle('miss',!ok); if(!ok&&!first) first=q; });
  return first;
}
function backLink(id){ return `<a class="backbtn" href="#${MODE==='admin'&&S.user?'p':'j'}-${esc(id)}">กลับไปหน้าโครงการ</a>`; }

async function renderTest(id, kind){
  app.innerHTML='<div class="empty">กำลังโหลดแบบทดสอบ…</div>';
  const [d, classes]=await Promise.all([S.store.getPublic(id), S.store.getClasses()]);
  const label=kind==='pre'?'แบบทดสอบก่อนเรียน':'แบบทดสอบหลังเรียน';
  if(!d){ app.innerHTML='<div class="card sv"><h2>ไม่พบแบบทดสอบ</h2></div>'; return; }
  const forStaff=d.aud==='staff'; if(forStaff && !teacherGate()) return; setAud(d.aud);
  const staffEntry = MODE==='admin' && S.user;
  if(isExpired(d) && !staffEntry){ app.innerHTML=`<div class="card sv"><h2>${label}</h2><p>${esc(d.title)}</p><p>ปิดรับแล้ว เนื่องจากเลยวันจัดกิจกรรมมาเกิน 3 วัน</p>${backLink(id)}</div>`; return; }
  if(!d.test[kind+'Open'] && !staffEntry){ app.innerHTML=`<div class="card sv"><h2>${label}</h2><p>${esc(d.title)}</p><p>แบบทดสอบนี้ยังไม่เปิดหรือปิดรับแล้ว</p>${backLink(id)}</div>`; return; }
  const Q=d.test.questions||[];
  if(!Q.length){ app.innerHTML=`<div class="card sv"><h2>${label}</h2><p>ยังไม่มีข้อสอบ</p>${backLink(id)}</div>`; return; }
  app.innerHTML=`<form class="sv" id="tf" novalidate>
    <div class="row" style="margin-bottom:8px">${backLink(id).replace('กลับไปหน้าโครงการ','← กลับ')}</div>
    <div class="card"><div class="muted small">${label}${staffEntry?' · <b>ครูบันทึกแทนผู้เรียน</b>':''}</div><h1>${esc(d.title)}</h1><div class="muted small">${Q.length} ข้อ · เลือกคำตอบที่ถูกที่สุดเพียงข้อเดียว</div></div>
    ${forStaff?'<div class="audnote">👩‍🏫 แบบทดสอบสำหรับ<b>ครูและบุคลากร</b></div>':''}
    <h3>${forStaff?'ข้อมูลผู้ทำแบบทดสอบ':'ข้อมูลผู้เรียน'}</h3>
    ${!staffEntry&&!S.fresh&&savedInfo().name?`<div class="note" style="display:flex;gap:8px;align-items:center;flex-wrap:wrap">เครื่องนี้กรอกข้อมูลของ <b>${esc((savedInfo().prefix||'')+savedInfo().name)}</b> ไว้ให้ <span class="spacer"></span><button type="button" class="btn ghost sm" id="clearMe">👥 ไม่ใช่ฉัน / ให้คนอื่นทำ</button></div>`:''}
    ${learnerFields(classes, S.prefill || (staffEntry||S.fresh?{}:savedInfo()), forStaff?{staff:true}:{sid:true})}
    <h3>คำถาม</h3>
    ${(()=>{ const L=testLayout(id,kind,d.test,staffEntry); return L.qOrder.map((i,k)=>{ const q=Q[i];
      return `<div class="q" data-req="a${i}"><div class="qt">${k+1}. ${esc(q.q)}</div><div class="opts">
      ${L.optOrders[i].map((j,m)=>`<input type="radio" name="a${i}" id="a${i}_${j}" value="${j}"><label for="a${i}_${j}"><i>${OPT_LABELS[m]||m+1}.</i><span>${esc(q.opts[j])}</span></label>`).join('')}</div></div>`; }).join(''); })()}
    <div class="row" style="margin:16px 0"><button class="btn" id="tbtn" style="font-size:17px;padding:10px 26px">ส่งคำตอบ</button><span class="err" id="terr"></span></div>
  </form>`;
  const f=$('#tf'); bindLearnerFields(f); S.fresh=false; S.prefill=null;
  if($('#clearMe')) $('#clearMe').onclick=()=>{ S.fresh=true; renderTest(id,kind); };
  f.onsubmit=async e=>{
    e.preventDefault();
    const first=checkRequired(f);
    if(first){ first.scrollIntoView({behavior:'smooth',block:'center'}); $('#terr').textContent='กรุณากรอกและตอบให้ครบทุกข้อ'; return; }
    const val=n=>$(`input[name="${n}"]:checked`,f)?.value||'';
    const info={prefix:val('prefix'), name:normName(f.name.value), sid:f.sid?f.sid.value.trim():'', level:val('level'), room:f.room?f.room.value:''};
    const answers=Q.map((_,i)=>+val('a'+i));
    $('#tbtn').disabled=true; $('#terr').textContent='กำลังส่ง…';
    try{
      await S.store.addTest(id,{kind,name:info.prefix+info.name,sid:info.sid,level:info.level,room:info.room,answers,at:Date.now()});
      if(!staffEntry){ saveInfo(info); markDone(id,kind); }
      const key=d.test.key; let scoreHtml='';
      if(key){ const sc=answers.reduce((s,a,i)=>s+(a===key[i]?1:0),0); const pc=pct(sc,Q.length);
        scoreHtml=`<div class="scorebig">${sc} / ${Q.length}</div><p>คิดเป็นร้อยละ ${f2(pc)} ${kind==='post'?(pc>=d.test.passPct?'· <b class="opt-ok">ผ่านเกณฑ์</b>':'· ยังไม่ผ่านเกณฑ์'):''}</p>`; }
      const failed = kind==='post' && key && pct(answers.reduce((s,a,i)=>s+(a===key[i]?1:0),0),Q.length) < d.test.passPct;
      app.innerHTML=`<div class="card sv" style="text-align:center;padding:36px 20px"><div style="font-size:44px">${failed?'📚':kind==='pre'?'📝':'🏆'}</div>
        <h2>ส่ง${label}แล้ว</h2><p class="muted">${esc(info.prefix+info.name)}${info.sid?' · รหัส '+esc(info.sid):''}</p>${scoreHtml}
        ${failed?`<div class="resmsg fail">ทำแบบทดสอบหลังเรียนใหม่อีกครั้ง</div>
          <button class="btn" id="retry" style="background:#b4541f;border-color:#b4541f;margin-bottom:8px;font-size:17px;padding:10px 26px">🔁 ทำอีกครั้ง</button>`
         : (kind==='post' && key ? `<div class="resmsg pass">🎉 ยินดีด้วย ทำแบบทดสอบหลังเรียนผ่านแล้ว</div>` : '')}
        <div class="row" style="justify-content:center;margin-top:10px">${staffEntry?`<button class="btn ghost" id="again">บันทึกของผู้เรียนคนถัดไป</button>`:`<button class="btn" id="again">👥 ให้คนถัดไปทำต่อ (เครื่องนี้)</button>`}${backLink(id)}</div></div>`;
      if($('#again')) $('#again').onclick=()=>{ S.fresh=true; renderTest(id,kind); };
      if($('#retry')) $('#retry').onclick=()=>{ if(staffEntry) S.prefill=info; renderTest(id,'post'); };
      window.scrollTo(0,0);
    }catch(err){ $('#tbtn').disabled=false; $('#terr').textContent='ส่งไม่สำเร็จ กรุณาลองใหม่ ('+err.message+')'; }
  };
}

async function renderSurvey(id){
  app.innerHTML='<div class="empty">กำลังโหลดแบบประเมิน…</div>';
  const [d, classes]=await Promise.all([S.store.getPublic(id), S.store.getClasses()]);
  if(!d){ app.innerHTML='<div class="card sv"><h2>ไม่พบแบบประเมิน</h2><p>ลิงก์อาจไม่ถูกต้อง กรุณาสแกน QR Code อีกครั้ง</p></div>'; return; }
  const forStaff=d.aud==='staff'; if(forStaff && !teacherGate()) return; setAud(d.aud);
  const staffEntry = MODE==='admin' && S.user;
  if(isExpired(d) && !staffEntry){ app.innerHTML=`<div class="card sv"><h2>${esc(d.title)}</h2><p>แบบประเมินนี้ปิดรับแล้ว เนื่องจากเลยวันจัดกิจกรรมมาเกิน 3 วัน</p>${backLink(id)}</div>`; return; }
  if(!d.sat.open && !staffEntry){ app.innerHTML=`<div class="card sv"><h2>${esc(d.title)}</h2><p>แบบประเมินนี้ปิดรับคำตอบแล้ว ขอบคุณที่ให้ความสนใจ</p>${backLink(id)}</div>`; return; }
  let qi=0;
  const saved=staffEntry||S.fresh?{}:savedInfo();
  if(!saved.gender && saved.prefix) saved.gender=PREFIX_GENDER[saved.prefix];
  app.innerHTML=`<form class="sv" id="sf" novalidate>
    <div class="row" style="margin-bottom:8px">${backLink(id).replace('กลับไปหน้าโครงการ','← กลับ')}</div>
    <div class="card"><div class="muted small">แบบประเมินความพึงพอใจ${staffEntry?' · <b>ครูบันทึกจากแบบประเมินกระดาษ</b>':''}</div><h1>${esc(d.title)}</h1>
      <div class="muted small">${esc(d.dateText)}${d.location?' · '+esc(d.location):''}</div></div>
    ${forStaff?'<div class="audnote">👩‍🏫 แบบประเมินสำหรับ<b>ครูและบุคลากร</b></div>':''}
    <h3>ตอนที่ 1 ข้อมูลผู้ตอบแบบประเมิน</h3>
    ${!forStaff&&!staffEntry&&!S.fresh&&saved.name?`<div class="note" style="display:flex;gap:8px;align-items:center;flex-wrap:wrap">เครื่องนี้กรอกข้อมูลของ <b>${esc((saved.prefix||'')+saved.name)}</b> ไว้ให้ <span class="spacer"></span><button type="button" class="btn ghost sm" id="clearMe">👥 ไม่ใช่ฉัน / ให้คนอื่นทำ</button></div>`:''}
    ${learnerFields(classes, S.fresh?{}:saved, {gender:true, age:true, staff:forStaff, noName:forStaff})}
    <h3>ตอนที่ 2 ความพึงพอใจต่อโครงการ</h3>
    <p class="muted small" style="margin-top:0">5 = มากที่สุด · 4 = มาก · 3 = ปานกลาง · 2 = น้อย · 1 = น้อยที่สุด</p>
    ${d.sat.items.map(it=>{ if(it.t==='h') return `<div style="font-weight:700;margin:14px 0 6px">${esc(it.text)}</div>`;
      const k=qi++; return `<div class="q" data-req="s${k}"><div class="qt">${k+1}. ${esc(it.text)}</div><div class="scale">
        ${[5,4,3,2,1].map(v=>`<input type="radio" name="s${k}" id="s${k}_${v}" value="${v}"><label for="s${k}_${v}"><b>${v}</b>${SCALE_LABELS[v]}</label>`).join('')}</div></div>`; }).join('')}
    <h3>ตอนที่ 3 ข้อเสนอแนะ</h3>
    <div class="q"><textarea name="comment" maxlength="2000" placeholder="(ไม่บังคับ)"></textarea></div>
    <div class="row" style="margin:16px 0"><button class="btn" id="sbtn" style="font-size:17px;padding:10px 26px">ส่งแบบประเมิน</button><span class="err" id="serr"></span></div>
  </form>`;
  const nq=qi; const f=$('#sf'); bindLearnerFields(f); S.fresh=false;
  if($('#clearMe')) $('#clearMe').onclick=()=>{ S.fresh=true; renderSurvey(id); };
  f.onsubmit=async e=>{
    e.preventDefault();
    const first=checkRequired(f);
    if(first){ first.scrollIntoView({behavior:'smooth',block:'center'}); $('#serr').textContent='กรุณาตอบให้ครบทุกข้อ'; return; }
    const val=n=>$(`input[name="${n}"]:checked`,f)?.value||'';
    const info={prefix:val('prefix'), name:f.name?normName(f.name.value):'', level:val('level'), room:f.room?f.room.value:''};
    const r={ name:info.prefix+info.name, gender:val('gender'), age:val('age'), level:info.level, room:info.room,
      scores:Array.from({length:nq},(_,k)=>+val('s'+k)), comment:f.comment.value.trim(), at:Date.now() };
    $('#sbtn').disabled=true; $('#serr').textContent='กำลังส่ง…';
    try{
      await S.store.addResponse(id,r); if(!staffEntry){ saveInfo(forStaff?{level:info.level}:info); markDone(id,'sat'); }
      app.innerHTML=`<div class="card sv" style="text-align:center;padding:40px 20px"><div style="font-size:48px">🙏</div><h2>ขอบคุณที่ตอบแบบประเมิน</h2>
        <p class="muted">${esc(d.title)}</p><div class="row" style="justify-content:center">${staffEntry?'<button class="btn ghost" id="again">บันทึกของผู้เข้าร่วมคนถัดไป</button>':'<button class="btn" id="again">👥 ให้คนถัดไปทำต่อ (เครื่องนี้)</button>'}${backLink(id)}</div></div>`;
      if($('#again')) $('#again').onclick=()=>{ S.fresh=true; renderSurvey(id); }; window.scrollTo(0,0);
    }catch(err){ $('#sbtn').disabled=false; $('#serr').textContent='ส่งไม่สำเร็จ กรุณาลองใหม่ ('+err.message+')'; }
  };
}

/* ================================================================== */
/*                       หน้าสำหรับครูและแอดมิน                         */
/* ================================================================== */
function renderLogin(){
  app.innerHTML=`<div class="card login">
    <div style="text-align:center"><img src="logo.png" alt="" style="width:110px;height:110px"></div>
    <h2 style="text-align:center">เข้าสู่ระบบ (ครูและเจ้าหน้าที่)</h2>
    ${!S.firebase?'<div class="note">โหมดทดลอง: ใช้ชื่อและเบอร์โทรตามไฟล์รายชื่อที่นำเข้า หรือบัญชีทดลอง ชื่อ <b>ทดลอง</b> รหัส <b>1234</b> (ถ้าสร้างไว้)</div>':''}
    <form id="lf"><label>ชื่อ <span class="hint">(พิมพ์เฉพาะชื่อ ไม่ต้องมีคำนำหน้าและนามสกุล)</span></label><input type="text" name="name" required autocomplete="username" placeholder="เช่น วนศาสตร์">
    <label>รหัสผ่าน <span class="hint">(ครั้งแรกใช้เบอร์โทรศัพท์ 10 หลัก)</span></label><div class="pwwrap"><input type="password" name="pw" id="pw" required inputmode="numeric" autocomplete="current-password" placeholder="0xxxxxxxxx"><button type="button" class="eye" id="eye" aria-label="แสดงรหัสผ่าน" title="แสดง/ซ่อนรหัสผ่าน">👁</button></div>
    <div class="row" style="margin-top:16px"><button class="btn" id="lbtn">เข้าสู่ระบบ</button><span class="err" id="lerr"></span></div></form>
    <div style="margin-top:14px"><a href="#" id="forgot">ลืมรหัสผ่าน?</a></div>
    <div id="fbox" class="note" style="display:none;margin-top:8px;font-size:15px"></div>
</div>`;
  $('#forgot').onclick=async e=>{
    e.preventDefault(); const name=$('input[name=name]').value.trim(); const box=$('#fbox'); box.style.display='';
    if(!name){ box.innerHTML='พิมพ์<b>ชื่อ</b>ของคุณในช่องด้านบนก่อน แล้วกด "ลืมรหัสผ่าน?" อีกครั้ง'; $('input[name=name]').focus(); return; }
    box.textContent='กำลังส่ง…';
    try{ const r=await S.store.forgotPassword(name);
      box.innerHTML=r.demo?`โหมดทดลอง: ระบบจริงจะส่งลิงก์ตั้งรหัสผ่านใหม่ไปที่ <b>${esc(maskEmail(r.email))}</b> (โหมดทดลองไม่ได้ส่งอีเมลจริง)`
        :`ส่งลิงก์ตั้งรหัสผ่านใหม่ไปที่ <b>${esc(maskEmail(r.email))}</b> แล้ว<br>เปิดอีเมล กดลิงก์ แล้วตั้งรหัสใหม่ จากนั้นกลับมาเข้าสู่ระบบด้วย<b>ชื่อ</b>และรหัสใหม่<br><span class="muted small">ถ้าไม่เห็นอีเมล ให้ดูในกล่อง <b>จดหมายขยะ / สแปม</b></span>`; }
    catch(x){ box.innerHTML=`<span class="err">${esc(x.message)}</span>`; }
  };
  $('#eye').onclick=()=>{ const p=$('#pw'); const show=p.type==='password'; p.type=show?'text':'password'; $('#eye').textContent=show?'🙈':'👁'; $('#eye').setAttribute('aria-label',show?'ซ่อนรหัสผ่าน':'แสดงรหัสผ่าน'); };
  $('#lf').onsubmit=async e=>{
    e.preventDefault(); const f=e.target; $('#lerr').textContent='กำลังตรวจสอบ…'; $('#lbtn').disabled=true;
    try{ S.user=await S.store.login(f.name.value, f.pw.value); S.settings=await S.store.getSettings(); drawHeader(); location.hash='home'; route(); }
    catch(err){ $('#lerr').textContent=err.message; $('#lbtn').disabled=false; }
  };
}

function staffPreview(rows){
  return `<table class="t"><thead><tr><th>ชื่อ (ใช้ล็อกอิน)</th><th>สกุล</th><th>ตำแหน่ง</th><th>รหัสผ่าน</th><th>สิทธิ์</th></tr></thead><tbody>
    ${rows.map((r,i)=>`<tr><td><b>${esc(r.name)}</b></td><td>${esc(r.surname)}</td><td>${esc(r.position)}</td>
      <td class="small">${r.phone?esc(r.phone.slice(0,3))+'••••'+esc(r.phone.slice(-3)):'<span class="err">ไม่มี</span>'}</td>
      <td><select data-i="${i}" class="rolesel" style="width:auto;padding:4px 6px"><option value="teacher" ${r.role==='teacher'?'selected':''}>ครู</option><option value="admin" ${r.role==='admin'?'selected':''}>ผู้ดูแลระบบ</option></select></td></tr>`).join('')}
    </tbody></table>`;
}

async function renderSetup(){
  app.innerHTML=`<div class="card" style="max-width:860px;margin:0 auto">
    <h2>ตั้งค่าระบบครั้งแรก: นำเข้ารายชื่อบุคลากร</h2>
    <p>เลือกไฟล์ Excel รายชื่อบุคลากร ไฟล์ต้องมีหัวตาราง <b>ชื่อ</b> และ <b>เบอร์โทร</b> (มีคำนำหน้า สกุล และตำแหน่งได้) ระบบจะสร้างบัญชีให้ทุกคน
    <b>ล็อกอินด้วยชื่ออย่างเดียว และใช้เบอร์โทรเป็นรหัสผ่าน</b> ผู้ที่มีตำแหน่ง "ผู้บริหาร" จะได้สิทธิ์ผู้ดูแลระบบ (เปลี่ยนได้ในตาราง)</p>
    <p class="muted small">เบอร์โทรจะไม่ถูกบันทึกเป็นข้อความในระบบ${S.firebase?' แต่ใช้ตั้งเป็นรหัสผ่านในระบบล็อกอินของ Firebase':' โหมดทดลองจะเก็บไว้ในรูปที่เข้ารหัสแบบทางเดียว'}</p>
    <label class="btn" style="width:auto;display:inline-flex">📂 เลือกไฟล์ Excel<input type="file" id="xf" accept=".xlsx,.xls,.csv" hidden></label>
    ${!S.firebase?'<button class="btn ghost" id="demoAcc" style="margin-left:8px">ข้ามไปใช้บัญชีทดลอง</button>':''}
    <div id="pv" style="margin-top:16px;overflow-x:auto"></div></div>`;
  let rows=[];
  if($('#demoAcc')) $('#demoAcc').onclick=async()=>{
    await S.store.addStaff([{name:'ทดลอง',surname:'ระบบ',position:'ผู้ดูแลระบบ (ทดลอง)',phone:'1234',role:'admin'}]);
    toast('สร้างบัญชีทดลองแล้ว: ชื่อ ทดลอง รหัส 1234'); location.hash='login'; route();
  };
  $('#xf').onchange=async e=>{
    const file=e.target.files[0]; if(!file) return;
    $('#pv').innerHTML='<div class="muted">กำลังอ่านไฟล์…</div>';
    try{ rows=await readStaffExcel(file); }catch(err){ $('#pv').innerHTML=`<p class="err">${esc(err.message)}</p>`; return; }
    const draw=()=>{
      const errs=checkStaffRows(rows);
      $('#pv').innerHTML=`<p>พบ <b>${rows.length}</b> คน</p>${staffPreview(rows)}
        ${errs.length?`<div class="note" style="margin-top:12px">${errs.map(esc).join('<br>')}</div>`:''}
        <div class="row end" style="margin-top:14px"><span class="muted small" id="prog"></span><button class="btn" id="mk" ${errs.length?'disabled':''}>สร้างบัญชีทั้งหมด</button></div>`;
      $$('.rolesel').forEach(s=>s.onchange=()=>{ rows[+s.dataset.i].role=s.value; draw(); });
      $('#mk').onclick=async()=>{
        $('#mk').disabled=true;
        try{
          const rep=await S.store.setupStaff(rows, n=>{ $('#prog').textContent='กำลังสร้างบัญชี: '+n; });
          $('#pv').innerHTML=`<div class="note" style="background:#eaf5ef;border-color:#bfe0cc">สร้างบัญชีเรียบร้อย ${rep.length} คน</div>
            <table class="t"><tbody>${rep.map(r=>`<tr><td>${esc(r.name)}</td><td>${esc(r.status)}</td></tr>`).join('')}</tbody></table>
            <div class="row end" style="margin-top:12px"><a class="btn" href="#login">ไปหน้าเข้าสู่ระบบ</a></div>`;
        }catch(err){ $('#prog').textContent=''; toast(err.message); $('#mk').disabled=false; $('#pv').insertAdjacentHTML('afterbegin',`<p class="err">${esc(err.message)}</p>`); }
      };
    };
    draw();
  };
}

async function renderStaff(){
  app.innerHTML='<div class="empty">กำลังโหลด…</div>';
  const list=(await S.store.listStaff()).sort((a,b)=>(a.role===b.role?0:a.role==='admin'?-1:1)||a.name.localeCompare(b.name,'th'));
  app.innerHTML=`<div class="row" style="margin-bottom:12px"><h1>บุคลากร (${list.length} คน)</h1><span class="spacer"></span>
      <label class="btn ghost" style="margin:0;font-weight:400">📂 นำเข้าเพิ่มจาก Excel<input type="file" id="xf" accept=".xlsx,.xls,.csv" hidden></label></div>
    <div class="card" style="overflow-x:auto"><table class="t"><thead><tr><th>ชื่อ (ใช้ล็อกอิน)</th><th>สกุล</th><th>ตำแหน่ง</th><th>สิทธิ์</th><th></th></tr></thead><tbody>
      ${list.map(m=>`<tr><td><span class="muted small">${esc(m.prefix||'')}</span><b>${esc(m.name)}</b></td><td>${esc(m.surname)}</td><td>${esc(m.position)}</td>
        <td><select data-e="${esc(m.email)}" class="rolesel" style="width:auto;padding:4px 6px" ${m.email===S.user.email?'disabled':''}><option value="teacher" ${m.role!=='admin'?'selected':''}>ครู</option><option value="admin" ${m.role==='admin'?'selected':''}>ผู้ดูแลระบบ</option></select></td>
        <td class="num">${m.email===S.user.email?'<span class="muted small">(คุณ)</span>':`<button class="btn ghost danger sm del" data-e="${esc(m.email)}" data-n="${esc(m.name)}">ลบ</button>`}</td></tr>`).join('')}
    </tbody></table></div>
    <form class="card" id="af"><h2>เพิ่มบุคลากร</h2>
      <div class="grid g4"><div><label>คำนำหน้า</label><input type="text" name="prefix"></div><div><label>ชื่อ *</label><input type="text" name="name" required></div>
      <div><label>สกุล</label><input type="text" name="surname"></div><div><label>ตำแหน่ง</label><input type="text" name="position"></div>
      <div><label>เบอร์โทร (รหัสผ่าน) *</label><input type="text" name="phone" inputmode="numeric" required></div>
      <div><label>สิทธิ์</label><select name="role"><option value="teacher">ครู</option><option value="admin">ผู้ดูแลระบบ</option></select></div></div>
      <div class="row end" style="margin-top:12px"><span class="muted small" id="prog"></span><button class="btn">เพิ่ม</button></div>
      ${S.firebase?'<p class="muted small">หมายเหตุ: ถ้าบุคลากรเปลี่ยนเบอร์โทร ต้องลบบัญชีเดิมใน Firebase Console → Authentication ก่อน แล้วจึงเพิ่มใหม่</p>':''}</form>`;
  const doAdd=async rows=>{
    const all=[...list.map(m=>({...m,phone:'000000'})),...rows]; const errs=checkStaffRows(all).filter(x=>!x.includes('ผู้ดูแลระบบ'));
    if(errs.length){ toast(errs[0]); return false; }
    const rep=await S.store.addStaff(rows, n=>{ $('#prog').textContent='กำลังสร้างบัญชี: '+n; });
    toast(`เพิ่มแล้ว ${rep.length} คน`); renderStaff(); return true;
  };
  $('#af').onsubmit=async e=>{ e.preventDefault(); const f=e.target;
    await doAdd([{prefix:f.prefix.value.trim(),name:normName(f.name.value),surname:f.surname.value.trim(),position:f.position.value.trim(),phone:normPhone(f.phone.value),role:f.role.value}]); };
  $('#xf').onchange=async e=>{ const file=e.target.files[0]; if(!file) return;
    try{ const rows=(await readStaffExcel(file)).filter(r=>!list.some(m=>nameKey(m.name)===nameKey(r.name)));
      if(!rows.length){ toast('ไม่มีรายชื่อใหม่ในไฟล์'); return; }
      if(await ask(`พบรายชื่อใหม่ ${rows.length} คน: ${rows.map(r=>r.name).join(', ')} — เพิ่มทั้งหมด?`,'เพิ่ม',false)) await doAdd(rows);
    }catch(err){ toast(err.message); } };
  $$('.rolesel').forEach(s=>s.onchange=async()=>{ await S.store.updateStaff(s.dataset.e,{role:s.value}); toast('เปลี่ยนสิทธิ์แล้ว'); });
  $$('.del').forEach(b=>b.onclick=async()=>{ if(await ask(`ลบ ${b.dataset.n} ออกจากระบบ? (จะเข้าสู่ระบบไม่ได้อีก)`,'ลบ')){ await S.store.removeStaff(b.dataset.e); renderStaff(); } });
}

/* ------------------------------------------------------------------ */
/* สรุปรายปีงบประมาณ (แอดมิน)                                          */
/* ------------------------------------------------------------------ */
const PT_ORDER=['life','self','quality','staff','qa'];
const PT_NAMES={life:'โครงการ การเรียนรู้ตลอดชีวิต',self:'โครงการ การเรียนรู้เพื่อพัฒนาตนเอง',quality:'โครงการ การเรียนรู้เพื่อคุณวุฒิตามระดับ',staff:'โครงการ พัฒนาบุคลากร',qa:'โครงการ ประกันคุณภาพการเรียนรู้'};
const ptName=k=>PT_NAMES[k]||PT_NAMES.quality;
// ปุ่มเลือกดูรวม / แยกตามประเภทโครงการ (types = ประเภทของแต่ละรายการ, cur = ประเภทที่เลือก)
function ptTabsHTML(types,cur){ const n=k=>types.filter(t=>t===k).length;
  return `<div class="pttabs"><button type="button" class="${cur?'':'on'}" data-t="">รวมทุกโครงการ <b>${types.length}</b></button>${PT_ORDER.map(k=>`<button type="button" class="${cur===k?'on':''}" data-t="${k}">${esc(ptShort(k))} <b>${n(k)}</b></button>`).join('')}</div>`; }
const ptShort=k=>({life:'การเรียนรู้ตลอดชีวิต',self:'การเรียนรู้เพื่อพัฒนาตนเอง',quality:'การเรียนรู้เพื่อคุณวุฒิตามระดับ',staff:'พัฒนาบุคลากร',qa:'ประกันคุณภาพการเรียนรู้'})[k]||'การเรียนรู้เพื่อคุณวุฒิตามระดับ';
// ประเภทโครงการ: ใช้ค่าที่ตั้งไว้ → ค่าจากโครงการที่เขียนไว้ → โครงการเดิม (ไม่มีประเภท) ถือเป็นคุณวุฒิตามระดับ
function projPtype(p, propT){ const t=p.ptype||(p.proposalId&&propT?.get(p.proposalId))||'quality'; return PT_ORDER.includes(t)?t:'quality'; }
async function renderSummary(){
  app.innerHTML='<div class="empty">กำลังรวบรวมข้อมูลทุกโครงการ…</div>';
  const [ps,yrs,props]=await Promise.all([S.store.listProjects(),S.store.getYears(),S.store.listProposals().catch(()=>[])]);
  const years=yearList(yrs, ps);
  let fy = S.sfy ?? (years.includes(String(currentFY()))?String(currentFY()):years[0]);
  let ty = S.stype ?? '';
  const propT=new Map(props.map(x=>[x.id,x.ptype]));
  ps.forEach(p=>{ p._pt=projPtype(p,propT); });
  // โหลดผลประเมิน/แบบทดสอบเฉพาะโครงการของปีที่เลือก (เก็บไว้ใช้ซ้ำ 2 นาที) — ไม่ต้องโหลดทุกปีทุกครั้ง
  const C=(S.sumCache && Date.now()-S.sumCache.t<120000)?S.sumCache:(S.sumCache={t:Date.now(),m:new Map()});
  const detail=C.m;
  const ensure=async()=>{
    const need=ps.filter(p=>(!fy||String(p.fiscalYear)===fy) && !detail.has(p.id+':'+(p.updatedAt||'')));
    if(!need.length) return;
    let done=0; const msg=()=>{ const el=$('#sumLoad')||(()=>{ app.insertAdjacentHTML('afterbegin','<div class="empty" id="sumLoad"></div>'); return $('#sumLoad'); })(); el.textContent=`กำลังรวบรวมข้อมูล ${done} / ${need.length} โครงการ…`; };
    msg();
    const q=[...need]; const worker=async()=>{ while(q.length){ const p=q.shift();
      const [resps,trows]=await Promise.all([S.store.listResponses(p.id),S.store.listTests(p.id)]);
      detail.set(p.id+':'+(p.updatedAt||''),{st:computeStats(p,resps),ts:testStats(p,trows)}); done++; msg(); } };
    await Promise.all(Array.from({length:Math.min(8,q.length)},worker));
  };
  const show=async()=>{ await ensure(); draw(); };
  const draw=()=>{
    const fyRows=ps.filter(p=>!fy||String(p.fiscalYear)===fy);
    const rows=fyRows.filter(p=>!ty||p._pt===ty).sort((a,b)=>(PT_ORDER.indexOf(a._pt)-PT_ORDER.indexOf(b._pt))||String(a.startDate||'9').localeCompare(String(b.startDate||'9')));
    const D=p=>detail.get(p.id+':'+(p.updatedAt||''));
    const tot={n:rows.length, people:0, target:0, bp:0, bs:0, sat:[], pre:[], post:[]};
    rows.forEach(p=>{ const d=D(p); tot.people+=d.st.actual; tot.target+=num(p.targetQty); tot.bp+=num(p.budgetPlanned); tot.bs+=num(p.budgetSpent);
      if(d.st.n) tot.sat.push(d.st.overall.mean); if(d.ts.has){ if(d.ts.pre.length) tot.pre.push(d.ts.preS.pm); if(d.ts.post.length) tot.post.push(d.ts.postS.pm); } });
    const avg=a=>a.length?a.reduce((x,y)=>x+y,0)/a.length:null;
    const satAvg=avg(tot.sat), preAvg=avg(tot.pre), postAvg=avg(tot.post);
    S.summaryRows=rows.map((p,i)=>{ const d=D(p); return {i:i+1,p,d}; }); S.summaryTot={...tot,satAvg,preAvg,postAvg,fy,ty};
    app.innerHTML=`<div class="row" style="margin-bottom:10px"><h1>สรุปรายปีงบประมาณ</h1><span class="spacer"></span><a class="btn" href="#sumpdf-${esc(fy||'all')}">📄 ดู / พิมพ์ PDF</a><button class="btn ghost" id="xls">⬇ ดาวน์โหลด Excel</button></div>
      <div style="margin-bottom:10px">${yearPills(years, fy)}</div>
      <div class="tabs" id="tyTabs" style="margin-bottom:14px"><button type="button" class="btn sm ${ty?'ghost':''}" data-t="">รวมทุกประเภท (${fyRows.length})</button>${PT_ORDER.map(k=>`<button type="button" class="btn sm ${ty===k?'':'ghost'}" data-t="${k}">${esc(ptShort(k))} (${fyRows.filter(p=>p._pt===k).length})</button>`).join('')}</div>
      <div class="grid g4" style="margin-bottom:16px">
        <div class="stat"><div class="k">จำนวนโครงการ</div><div class="v">${tot.n}</div><div class="s">${fy?'ปีงบประมาณ '+esc(fy):'ทุกปีงบประมาณ'}${ty?' · '+esc(ptShort(ty)):''}</div></div>
        <div class="stat"><div class="k">ผู้เข้าร่วมโครงการ</div><div class="v">${tot.people.toLocaleString('th-TH')} คน</div><div class="s">${tot.target?`จากเป้าหมาย ${tot.target.toLocaleString('th-TH')} คน (ร้อยละ ${f2(pct(tot.people,tot.target))})`:'ยังไม่กำหนดเป้าหมาย'}</div></div>
        <div class="stat"><div class="k">งบประมาณที่ใช้</div><div class="v">${money(tot.bs)}</div><div class="s">จากที่ได้รับ ${money(tot.bp)} บาท (ร้อยละ ${f2(pct(tot.bs,tot.bp))}) · คงเหลือ ${money(tot.bp-tot.bs)}</div></div>
        <div class="stat"><div class="k">ความพึงพอใจเฉลี่ย</div><div class="v">${satAvg!=null?f2(satAvg):'–'}</div><div class="s">${satAvg!=null?'ระดับ'+level(satAvg):'ยังไม่มีผลประเมิน'}${preAvg!=null||postAvg!=null?` · คะแนนสอบเฉลี่ย ร้อยละ ${preAvg!=null?f2(preAvg):'-'} → ${postAvg!=null?f2(postAvg):'-'}`:''}</div></div>
      </div>
      ${!ty&&fyRows.length?`<div class="card" style="overflow-x:auto"><h2>สรุปแยกตามประเภทโครงการ</h2><table class="t"><thead><tr><th>ประเภทโครงการ</th><th class="num">จำนวนโครงการ</th><th class="num">ผู้เข้าร่วม (คน)</th><th class="num">งบได้รับ</th><th class="num">ใช้จริง</th><th class="num">พึงพอใจ x̄</th></tr></thead><tbody>
        ${PT_ORDER.map(k=>{ const r=fyRows.filter(p=>p._pt===k); const sat=r.map(p=>D(p)).filter(d=>d.st.n).map(d=>d.st.overall.mean); const sa=avg(sat);
          return `<tr class="link" data-t="${k}"><td>${esc(ptName(k))}</td><td class="num">${r.length}</td><td class="num">${r.reduce((a,p)=>a+D(p).st.actual,0)}${r.reduce((a,p)=>a+num(p.targetQty),0)?' / '+r.reduce((a,p)=>a+num(p.targetQty),0):''}</td><td class="num">${money(r.reduce((a,p)=>a+num(p.budgetPlanned),0))}</td><td class="num">${money(r.reduce((a,p)=>a+num(p.budgetSpent),0))}</td><td class="num">${sa!=null?f2(sa):'-'}</td></tr>`; }).join('')}
        <tr class="tot"><td>รวม</td><td class="num">${tot.n}</td><td class="num">${tot.people}${tot.target?` / ${tot.target}`:''}</td><td class="num">${money(tot.bp)}</td><td class="num">${money(tot.bs)}</td><td class="num">${satAvg!=null?f2(satAvg):'-'}</td></tr></tbody></table>
        <div class="muted small" style="margin-top:6px">คลิกที่ประเภทเพื่อดูเฉพาะโครงการประเภทนั้น</div></div>`:''}
      <div class="card"><h2>รายละเอียดแต่ละโครงการ${ty?' — '+esc(ptName(ty)):''}</h2>
      ${rows.length?`<div class="stickywrap"><table class="t sticky"><thead><tr><th class="c">ที่</th><th style="min-width:220px">โครงการ</th><th style="min-width:130px">วันที่</th><th>สถานที่</th><th style="white-space:nowrap">ผู้รับผิดชอบ</th><th class="num">ผู้เข้าร่วม (คน)</th><th class="num">งบได้รับ</th><th class="num">ใช้จริง</th><th class="num">พึงพอใจ x̄</th><th class="num">สอบ ก่อน→หลัง (%)</th></tr></thead><tbody>
        ${S.summaryRows.map(({i,p,d})=>`<tr class="link" data-id="${esc(p.id)}"><td class="c">${i}</td><td><b>${esc(p.name)}</b>${ty?'':`<div class="muted small">${esc(ptShort(p._pt))}</div>`}</td>
          <td class="small">${esc(dateOnly(p).replace(/^วันที่ /,''))}</td><td class="small">${esc(p.location||'-')}</td><td class="small">${esc(p.responsible||'-')}</td>
          <td class="num">${d.st.actual}${num(p.targetQty)?` / ${num(p.targetQty)}`:''}</td><td class="num">${money(p.budgetPlanned)}</td><td class="num">${money(p.budgetSpent)}</td>
          <td class="num">${d.st.n?f2(d.st.overall.mean):'-'}</td><td class="num">${d.ts.has?`${d.ts.pre.length?f2(d.ts.preS.pm):'-'} → ${d.ts.post.length?f2(d.ts.postS.pm):'-'}`:'-'}</td></tr>`).join('')}
        <tr class="tot"><td></td><td>รวม ${tot.n} โครงการ</td><td></td><td></td><td></td><td class="num">${tot.people}${tot.target?` / ${tot.target}`:''}</td><td class="num">${money(tot.bp)}</td><td class="num">${money(tot.bs)}</td><td class="num">${satAvg!=null?f2(satAvg):'-'}</td><td></td></tr>
      </tbody></table></div>`:`<div class="empty">ยังไม่มีโครงการในปีงบประมาณนี้</div>`}</div>`;
    $$('#fyTabs [data-y]').forEach(b=>b.onclick=()=>{ fy=b.dataset.y; S.sfy=fy; show(); });
    setMbh();
    $$('#tyTabs [data-t], tr.link[data-t]').forEach(b=>b.onclick=()=>{ ty=b.dataset.t; S.stype=ty; draw(); });
    if($('#addY')) $('#addY').onclick=async()=>{ const y=await addYear(years); if(y){ years.push(y); years.sort((a,b)=>b-a); fy=y; S.sfy=y; show(); } };
    $$('tr.link[data-id]').forEach(tr=>tr.onclick=()=>location.hash='p-'+tr.dataset.id);
    $('#xls').onclick=async()=>{
      try{
        if(!window.XLSX) await loadScript(XLSX_URL);
        const head=['ที่','โครงการ','ประเภทโครงการ','ปีงบประมาณ','วันที่','สถานที่','ผู้รับผิดชอบ','เป้าหมาย (คน)','ผู้เข้าร่วม (คน)','งบได้รับ (บาท)','ใช้จริง (บาท)','ความพึงพอใจ (x̄)','ระดับ','ก่อนเรียน (%)','หลังเรียน (%)'];
        const data=S.summaryRows.map(({i,p,d})=>[i,p.name,ptName(p._pt),p.fiscalYear,dateOnly(p).replace(/^วันที่ /,''),p.location||'',p.responsible||'',num(p.targetQty)||'',d.st.actual,num(p.budgetPlanned),num(p.budgetSpent),
          d.st.n?+f2(d.st.overall.mean):'',d.st.n?d.st.overall.lvl:'',d.ts.has&&d.ts.pre.length?+f2(d.ts.preS.pm):'',d.ts.has&&d.ts.post.length?+f2(d.ts.postS.pm):'']);
        data.push(['','รวม','','','','','',tot.target||'',tot.people,tot.bp,tot.bs,satAvg!=null?+f2(satAvg):'','','','']);
        const ws=XLSX.utils.aoa_to_sheet([[`สรุปผลการดำเนินโครงการ${ty?' '+ptName(ty).replace(/^โครงการ /,''):''} ${fy?'ปีงบประมาณ '+fy:'ทุกปีงบประมาณ'} — ${S.settings.org}`],[],head,...data]);
        ws['!cols']=[6,50,30,10,30,36,26,10,10,14,14,12,10,10,10].map(w=>({wch:w}));
        const wb=XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb,ws,fy?'ปีงบ '+fy:'ทุกปี');
        const out=XLSX.write(wb,{bookType:'xlsx',type:'array'});
        await download(new Blob([out],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}),`สรุปโครงการ_${fy||'ทุกปี'}${ty?'_'+ptShort(ty):''}.xlsx`);
      }catch(e){ toast('สร้างไฟล์ไม่สำเร็จ: '+e.message); }
    };
  };
  await show();
}

async function renderSummaryPdf(fyKey){
  const fy=fyKey==='all'?'':fyKey;
  if(!S.summaryRows || (S.summaryTot?.fy||'')!==fy || (S.summaryTot?.ty||'')!==(S.stype||'')){ S.sfy=fy; await renderSummary(); }
  const rows=S.summaryRows, t=S.summaryTot;
  const B=[
    {k:'title',text:'สรุปผลการดำเนินโครงการ'+(fy?' ประจำปีงบประมาณ '+fy:''),size:20},
    ...(t.ty?[{k:'title',text:ptName(t.ty),size:17}]:[]),
    {k:'title',text:S.settings.org,size:17},
    {k:'space',n:1},
    {k:'raw',html:`<p class="rp-p">จำนวนโครงการทั้งหมด ${t.n} โครงการ มีผู้เข้าร่วมโครงการรวม ${t.people.toLocaleString('th-TH')} คน${t.target?` จากเป้าหมาย ${t.target.toLocaleString('th-TH')} คน คิดเป็นร้อยละ ${f2(pct(t.people,t.target))}`:''} ได้รับงบประมาณรวม ${money(t.bp)} บาท ใช้จ่ายจริง ${money(t.bs)} บาท คิดเป็นร้อยละ ${f2(pct(t.bs,t.bp))} คงเหลือ ${money(t.bp-t.bs)} บาท${t.satAvg!=null?` ความพึงพอใจเฉลี่ยของผู้เข้าร่วมทุกโครงการอยู่ในระดับ${level(t.satAvg)} (x̄ = ${f2(t.satAvg)})`:''}</p>`},
    {k:'table',head:['ที่','โครงการ','วันที่','สถานที่','ผู้รับผิดชอบ','ผู้เข้าร่วม (คน)','งบได้รับ (บาท)','ใช้จริง (บาท)','พึงพอใจ x̄'],
      widths:[5,22,13,15,12,8,9.5,9.5,6],align:['c','l','l','l','l','c','r','r','c'],
      rows:[...rows.map(({i,p,d})=>[i,p.name,dateOnly(p).replace(/^วันที่ /,''),p.location||'-',p.responsible||'-',`${d.st.actual}${num(p.targetQty)?' / '+num(p.targetQty):''}`,money(p.budgetPlanned),money(p.budgetSpent),d.st.n?f2(d.st.overall.mean):'-']),
        ['','รวม '+t.n+' โครงการ','','','',`${t.people}${t.target?' / '+t.target:''}`,money(t.bp),money(t.bs),t.satAvg!=null?f2(t.satAvg):'-']],
      bold:[rows.length]}
  ];
  await renderPdfView({back:'#summary', backText:'กลับไปหน้าสรุปรายปี', B, opt:{landscape:true}, fname:'สรุปโครงการ_'+(fy||'ทุกปี')+(t.ty?'_'+ptShort(t.ty):'')});
}

/* ------------------------------------------------------------------ */
/* ห้องเรียน / ครูประจำกลุ่ม (แอดมินแก้ไขได้)                          */
/* ------------------------------------------------------------------ */
async function renderRooms(){
  let list=(await S.store.getClasses()).map(c=>({...c}));
  app.innerHTML=`<div class="row" style="margin-bottom:6px"><h1>ห้องเรียน / ครูประจำกลุ่ม</h1></div>
    <p class="muted">รายการนี้ใช้เป็นตัวเลือก "เรียนอยู่ห้องเรียน" ในแบบทดสอบและแบบประเมินของผู้เรียน แก้ไขแล้วกดบันทึก</p>
    <div class="card" style="overflow-x:auto"><table class="t"><thead><tr><th class="c" style="width:40px">ที่</th><th>ศูนย์ / ห้องเรียน</th><th>ชื่อครู (ไม่ต้องใส่คำว่า "ครู")</th><th style="width:150px"></th></tr></thead><tbody id="rb"></tbody></table>
      <div class="row" style="margin-top:10px"><button class="btn ghost sm" id="addR">+ เพิ่มห้องเรียน</button><span class="spacer"></span><button class="btn ghost sm" id="defR">คืนค่าเริ่มต้น</button><button class="btn" id="saveR">บันทึก</button></div></div>
    <div class="card"><h2>ตัวอย่างที่ผู้เรียนเห็น</h2><div id="pvR"></div></div>`;
  const draw=()=>{
    $('#rb').innerHTML=list.map((c,i)=>`<tr><td class="c">${i+1}</td>
      <td><input type="text" data-i="${i}" data-k="center" value="${esc(c.center)}" placeholder="เช่น ศกร.ระดับตำบลเวียง"></td>
      <td><input type="text" data-i="${i}" data-k="teacher" value="${esc(c.teacher)}" placeholder="ชื่อ สกุล"></td>
      <td class="num" style="white-space:nowrap"><button class="btn ghost sm mv" data-i="${i}" data-d="-1" ${i?'':'disabled'}>↑</button><button class="btn ghost sm mv" data-i="${i}" data-d="1" ${i<list.length-1?'':'disabled'}>↓</button><button class="btn ghost danger sm rm" data-i="${i}">ลบ</button></td></tr>`).join('');
    $('#pvR').innerHTML=roomSelect(list.filter(c=>c.center.trim()),'');
    $$('#rb input').forEach(inp=>inp.oninput=()=>{ list[+inp.dataset.i][inp.dataset.k]=inp.value; $('#pvR').innerHTML=roomSelect(list.filter(c=>c.center.trim()),''); });
    $$('#rb .rm').forEach(b=>b.onclick=()=>{ list.splice(+b.dataset.i,1); draw(); });
    $$('#rb .mv').forEach(b=>b.onclick=()=>{ const i=+b.dataset.i, j=i+(+b.dataset.d); [list[i],list[j]]=[list[j],list[i]]; draw(); });
  };
  draw();
  $('#addR').onclick=()=>{ list.push({center:'',teacher:''}); draw(); $$('#rb input[data-k=center]').at(-1).focus(); };
  $('#defR').onclick=async()=>{ if(await ask('คืนค่ารายการห้องเรียนเป็นค่าเริ่มต้น? (ยังไม่บันทึกจนกว่าจะกดบันทึก)','คืนค่า',false)){ list=DEFAULT_CLASSES.map(c=>({...c})); draw(); } };
  $('#saveR').onclick=async()=>{
    const clean=list.map(c=>({center:c.center.trim(),teacher:c.teacher.trim().replace(/^ครู\s*/,'')})).filter(c=>c.center);
    await S.store.saveClasses(clean); list=clean; draw(); toast(`บันทึกแล้ว ${clean.length} ห้องเรียน`);
  };
}

/* ------------------------------------------------------------------ */
/* ค้นหาผู้เรียน (ชื่อ / รหัสนักศึกษา) ในทุกโครงการ                      */
/* ------------------------------------------------------------------ */
async function renderFind(){
  app.innerHTML=`<h1>🔍 ค้นหาผู้เรียน</h1><p class="muted">ค้นจากชื่อ นามสกุล รหัสนักศึกษา หรือชื่อศูนย์/ห้องเรียน ในแบบทดสอบก่อน/หลังเรียน และแบบประเมินความพึงพอใจของทุกโครงการ</p>
    <div class="card"><div class="row"><input type="search" id="fq" placeholder="พิมพ์ชื่อ รหัสนักศึกษา หรือชื่อศูนย์/ห้องเรียน (อย่างน้อย 2 ตัวอักษร)" style="flex:1;min-width:220px;font-size:17px">
      <select id="ffy" style="width:auto"></select><select id="fk" style="width:auto"><option value="">ทุกประเภท</option><option value="pre">ก่อนเรียน</option><option value="post">หลังเรียน</option><option value="sat">ประเมินความพึงพอใจ</option></select></div>
      <div class="muted small" id="fmsg" style="margin-top:8px">กำลังรวบรวมข้อมูล…</div></div>
    <div class="card" style="overflow-x:auto"><div id="fres"></div></div>`;
  const ps=await S.store.listProjects();
  const years=yearList(await S.store.getYears(), ps);
  $('#ffy').innerHTML='<option value="">ทุกปีงบประมาณ</option>'+years.map(y=>`<option value="${esc(y)}">${esc(y)}</option>`).join('');
  const rows=[];
  await Promise.all(ps.map(async p=>{
    const [resps,trows]=await Promise.all([S.store.listResponses(p.id),S.store.listTests(p.id)]);
    const N=(p.test?.questions||[]).length, Q=p.test?.questions||[];
    trows.forEach(r=>{ const sc=Q.reduce((a,q,i)=>a+((r.answers||[])[i]===q.ans?1:0),0);
      rows.push({kind:r.kind,name:r.name||'',sid:r.sid||'',room:r.room||'',level:r.level||'',at:r.at,p,result:N?`${sc}/${N} (${f2(pct(sc,N))}%)`:'-'}); });
    resps.forEach(r=>{ const m=msd((r.scores||[]).filter(x=>x>=1&&x<=5)).mean;
      rows.push({kind:'sat',name:r.name||'',sid:'',room:r.room||'',level:r.level||'',at:r.at,p,result:m?`x̄ ${f2(m)} (${level(m)})`:'-'}); });
  }));
  rows.sort((a,b)=>b.at-a.at);
  $('#fmsg').textContent=`มีข้อมูลทั้งหมด ${rows.length.toLocaleString('th-TH')} รายการ จาก ${ps.length} โครงการ`;
  const KL={pre:'ก่อนเรียน',post:'หลังเรียน',sat:'ประเมินความพึงพอใจ'};
  const draw=()=>{
    const q=$('#fq').value.trim().toLowerCase().replace(/\s+/g,''), fy=$('#ffy').value, k=$('#fk').value;
    if(q.length<2){ $('#fres').innerHTML='<div class="empty">พิมพ์ชื่อหรือรหัสนักศึกษาเพื่อค้นหา</div>'; return; }
    const hit=rows.filter(r=>(!fy||String(r.p.fiscalYear)===fy)&&(!k||r.kind===k)&&(nameKey(r.name).includes(nameKey(q))||r.name.toLowerCase().replace(/\s+/g,'').includes(q)||String(r.sid).includes(q)||String(r.room).toLowerCase().replace(/\s+/g,'').includes(q)));
    $('#fres').innerHTML=hit.length?`<div class="muted small" style="margin-bottom:6px">พบ ${hit.length} รายการ</div>
      <table class="t"><thead><tr><th>ชื่อ-สกุล</th><th>รหัส</th><th>ประเภท</th><th>ผล</th><th>โครงการ</th><th>ห้องเรียน</th><th>วันที่ส่ง</th></tr></thead><tbody>
      ${hit.slice(0,300).map(r=>`<tr class="link" data-id="${esc(r.p.id)}"><td><b>${esc(r.name)}</b></td><td class="small">${esc(r.sid)}</td>
        <td><span class="pill ${r.kind==='sat'?'gray':''}">${KL[r.kind]}</span></td><td class="small">${esc(r.result)}</td>
        <td class="small">${esc(r.p.name)}</td><td class="small">${esc(r.room)}</td><td class="small">${new Date(r.at).toLocaleDateString('th-TH',{day:'numeric',month:'short',year:'2-digit'})}</td></tr>`).join('')}
      </tbody></table>${hit.length>300?'<p class="muted small">แสดง 300 รายการแรก — พิมพ์ให้เจาะจงขึ้น</p>':''}`
      :'<div class="empty">ไม่พบผู้เรียนที่ตรงกับคำค้น</div>';
    $$('#fres tr.link').forEach(tr=>tr.onclick=()=>location.hash='p-'+tr.dataset.id);
  };
  $('#fq').oninput=draw; $('#ffy').onchange=draw; $('#fk').onchange=draw; draw(); $('#fq').focus();
}

/* ------------------------------------------------------------------ */
/* เปลี่ยนรหัสผ่าน (ครูและแอดมิน)                                        */
/* ------------------------------------------------------------------ */
function renderPassword(){
  const pw=(id,label,hint='')=>`<label>${label} ${hint?`<span class="hint">${hint}</span>`:''}</label>
    <div class="pwwrap"><input type="password" id="${id}" autocomplete="${id==='op'?'current-password':'new-password'}" required><button type="button" class="eye" data-for="${id}" aria-label="แสดงรหัสผ่าน">👁</button></div>`;
  app.innerHTML=`<div class="card login" style="max-width:460px">
    <h2>🔑 เปลี่ยนรหัสผ่าน</h2>
    <p class="muted small" style="margin-top:-4px">บัญชี: <b>${esc(S.user.name)}</b> · เวลาเข้าสู่ระบบยังใช้ชื่อเหมือนเดิม เปลี่ยนแค่รหัสผ่าน</p>
    <form id="pf">
      ${pw('op','รหัสผ่านเดิม','(ถ้ายังไม่เคยเปลี่ยน คือเบอร์โทร)')}
      ${pw('np','รหัสผ่านใหม่','(อย่างน้อย 6 ตัว ใช้ตัวเลข ตัวอักษร หรือผสมก็ได้)')}
      ${pw('cp','ยืนยันรหัสผ่านใหม่')}
      <div class="row" style="margin-top:16px"><button class="btn" id="pbtn">บันทึกรหัสผ่านใหม่</button><a class="btn ghost" href="#home">ยกเลิก</a></div>
      <div class="err" id="perr" style="margin-top:8px"></div>
    </form>
    </div>
    <div class="card login" style="max-width:460px">
      <h2>📧 อีเมลสำหรับกู้รหัสผ่าน</h2>
      <p class="muted small" style="margin-top:-4px">ถ้าลืมรหัสผ่าน กด "ลืมรหัสผ่าน?" ที่หน้าเข้าสู่ระบบ ระบบจะส่งลิงก์ตั้งรหัสใหม่ไปที่อีเมลนี้</p>
      <div id="recInfo" class="small" style="margin-bottom:6px">กำลังตรวจสอบ…</div>
      <form id="ef">
        <label>อีเมลของคุณ</label><input type="email" id="em" placeholder="เช่น yourname@gmail.com" autocomplete="email" required>
        ${pw('ep','รหัสผ่านปัจจุบัน','(เพื่อยืนยันว่าเป็นเจ้าของบัญชี)')}
        <div class="row" style="margin-top:14px"><button class="btn" id="ebtn">บันทึกและส่งอีเมลยืนยัน</button></div>
        <div class="err" id="eerr" style="margin-top:8px"></div>
      </form>
      <p class="muted small" style="margin-top:14px">ยังไม่ได้ผูกอีเมลและลืมรหัสผ่าน? ให้แอดมินลบบัญชีใน Firebase Console → Authentication แล้วเพิ่มชื่อใหม่ในเมนูบุคลากร (รหัสจะกลับเป็นเบอร์โทร)</p></div>`;
  (async()=>{ try{ const r=await S.store.recoveryInfo(); $('#em').value=r.email||'';
    $('#recInfo').innerHTML = !r.email ? '<span class="pill off">ยังไม่ได้ผูกอีเมล</span>'
      : r.verified ? `<span class="pill">✓ ใช้งานได้</span> ${esc(r.email)}`
      : `<span class="pill gray">รอยืนยัน</span> ${esc(r.email)} — เปิดอีเมลแล้วกดลิงก์ยืนยัน จากนั้นออกจากระบบแล้วเข้าใหม่`; }catch(e){ $('#recInfo').textContent=''; } })();
  $('#ef').onsubmit=async e=>{
    e.preventDefault(); const em=$('#em').value.trim().toLowerCase(), ep=$('#ep').value.trim(); const err=m=>{ $('#eerr').innerHTML=m; };
    if(!EMAIL_RE.test(em)) return err('รูปแบบอีเมลไม่ถูกต้อง');
    if(!ep) return err('กรุณากรอกรหัสผ่านปัจจุบัน');
    $('#ebtn').disabled=true; err('กำลังบันทึก…');
    try{ await S.store.setRecoveryEmail(ep, em);
      err(S.firebase?`<span style="color:var(--acc)">ส่งอีเมลยืนยันไปที่ <b>${esc(em)}</b> แล้ว — เปิดอีเมลแล้วกดลิงก์ยืนยัน (ถ้าไม่เห็น ดูในกล่องสแปม) หลังยืนยันแล้วให้ออกจากระบบและเข้าใหม่ด้วยชื่อเดิม</span>`
        :`<span style="color:var(--acc)">บันทึกแล้ว (โหมดทดลองไม่ได้ส่งอีเมลจริง)</span>`);
      $('#recInfo').innerHTML=S.firebase?`<span class="pill gray">รอยืนยัน</span> ${esc(em)}`:`<span class="pill">✓ ใช้งานได้</span> ${esc(em)}`; $('#ep').value='';
    }catch(x){ err(esc(x.message)); }
    $('#ebtn').disabled=false;
  };
  $$('.eye').forEach(b=>b.onclick=()=>{ const p=$('#'+b.dataset.for); const show=p.type==='password'; p.type=show?'text':'password'; b.textContent=show?'🙈':'👁'; });
  $('#pf').onsubmit=async e=>{
    e.preventDefault(); const op=$('#op').value.trim(), np=$('#np').value.trim(), cp=$('#cp').value.trim();
    const err=m=>{ $('#perr').textContent=m; };
    if(np.length<6) return err('รหัสผ่านใหม่ต้องมีอย่างน้อย 6 ตัวอักษร');
    if(np!==cp) return err('รหัสผ่านใหม่กับช่องยืนยันไม่ตรงกัน');
    if(np===op) return err('รหัสผ่านใหม่ต้องไม่ซ้ำกับรหัสเดิม');
    $('#pbtn').disabled=true; err('กำลังบันทึก…');
    try{ await S.store.changePassword(op,np); toast('เปลี่ยนรหัสผ่านเรียบร้อย ครั้งหน้าใช้รหัสใหม่เข้าสู่ระบบ'); location.hash='home'; }
    catch(x){ err(x.message); $('#pbtn').disabled=false; }
  };
}

/* ------------------------------------------------------------------ */
/* หน้าหลัก: รายการโครงการ                                             */
/* ------------------------------------------------------------------ */
async function renderHome(){
  app.innerHTML='<div class="empty">กำลังโหลด…</div>';
  const [ps,yrs,props]=await Promise.all([S.store.listProjects(),S.store.getYears(),S.store.listProposals?S.store.listProposals().catch(()=>[]):[]]);
  const propT=new Map(props.map(x=>[x.id,x.ptype])); ps.forEach(p=>{ p._pt=projPtype(p,propT); });
  // ซ่อม: โครงการที่ยังไม่ได้บันทึกประเภท (สร้างก่อนมีระบบประเภท) → บันทึกประเภทจากโครงการที่เขียน และปรับการแสดงหน้าผู้เรียนให้ตรงประเภท
  if(isAdmin()){ const want=t=>t==='quality'||t==='staff'; const fix=ps.filter(p=>(p.proposalId && !p.ptype && p._pt!=='quality') || (p.ptype && p.ptype!=='subsidy' && (p.showLearner!==false)!==want(p.ptype)));
    const selfFix=ps.filter(p=>p._pt==='self' && !isSelfItems(p.items));
    const ids=new Set([...fix,...selfFix].map(p=>p.id));
    if(ids.size){ (async()=>{ let a=0,b=0; for(const p of ps.filter(x=>ids.has(x.id))){ try{ const {_pt,...d}=p; let ch=false;
        if(fix.includes(p)){ d.ptype=_pt; d.showLearner=want(_pt); ch=true; a++; }
        if(selfFix.includes(p) && !(await S.store.listResponses(p.id)).length){ d.items=parseItems(SELF_ITEMS); ch=true; b++; }
        if(ch) await S.store.saveProject(d); }catch(e){ console.warn(e); } }
      if(a) toast(`ปรับการแสดงผลหน้าผู้เรียนตามประเภทโครงการแล้ว ${a} โครงการ`);
      if(b) setTimeout(()=>toast(`ใช้แบบประเมินความพึงพอใจมาตรฐาน (พัฒนาตนเอง) กับ ${b} โครงการที่ยังไม่มีผู้ตอบแล้ว`),a?2500:0); })(); } }
  const years=yearList(yrs, ps);
  if(S.fy==null) S.fy = years.includes(String(currentFY())) ? String(currentFY()) : '';
  app.innerHTML=`
    ${!S.firebase?`<div class="note"><b>โหมดทดลอง:</b> ข้อมูลเก็บในเบราว์เซอร์เครื่องนี้เท่านั้น และมีโครงการตัวอย่างให้ลองใช้${inFrame?' · หน้าตัวอย่างนี้ดาวน์โหลดรายงาน Word ได้ แต่ปุ่มพิมพ์จะใช้ได้เมื่อติดตั้งบน GitHub Pages':''}</div>`:''}
    <div class="row" style="margin-bottom:12px"><h1>โครงการ</h1><span class="spacer"></span><a class="btn ghost" href="${PAGE_MODE==='learner'?'#':'index.html'}">หน้าผู้เรียน ↗</a><a class="btn" href="#write-new">📝 เขียนโครงการใหม่</a></div>
    <div style="margin-bottom:10px" id="fyBox"></div>
    <div id="ptBox" style="margin-bottom:14px"></div>
    <div class="grid g4" id="sum" style="margin-bottom:16px"></div>
    <div class="card">
      <div class="row" style="margin-bottom:10px">
        <input type="search" id="q" placeholder="ค้นหาชื่อโครงการ / สถานที่ / ผู้รับผิดชอบ" style="flex:1;min-width:220px">
        <label style="margin:0;font-weight:400;display:flex;gap:6px;align-items:center"><input type="checkbox" id="mine"> เฉพาะโครงการของฉัน</label>
      </div>
      <div id="list" style="overflow-x:auto"></div>
    </div>`;
  const draw=()=>{
    const q=$('#q').value.trim().toLowerCase(), fy=S.fy, mine=$('#mine').checked;
    $('#fyBox').innerHTML=yearPills(years, fy);
    $$('#fyTabs [data-y]').forEach(b=>b.onclick=()=>{ S.fy=b.dataset.y; draw(); });
    if($('#addY')) $('#addY').onclick=async()=>{ const y=await addYear(years); if(y){ years.push(y); years.sort((a,b)=>b-a); S.fy=y; draw(); } };
    const base=ps.filter(p=>(!fy||p.fiscalYear===fy) && (!mine||!p.owner||p.owner===S.user.email) && (!q||[p.name,p.location,p.responsible,p.ownerName].join(' ').toLowerCase().includes(q)));
    const ty=S.htype||''; $('#ptBox').innerHTML=ptTabsHTML(base.map(p=>p._pt),ty);
    $$('#ptBox [data-t]').forEach(b=>b.onclick=()=>{ S.htype=b.dataset.t; draw(); });
    const rows=base.filter(p=>!ty||p._pt===ty).sort((a,b)=>(PT_ORDER.indexOf(a._pt)-PT_ORDER.indexOf(b._pt))||String(b.startDate||'').localeCompare(String(a.startDate||'')));
    const bp=rows.reduce((a,p)=>a+num(p.budgetPlanned),0), bs=rows.reduce((a,p)=>a+num(p.budgetSpent),0);
    const openCount=rows.filter(p=>p.surveyOpen!==false||p.test?.preOpen||p.test?.postOpen).length;
    $('#sum').innerHTML=`
      <div class="stat"><div class="k">จำนวนโครงการ</div><div class="v">${rows.length}</div><div class="s">${fy?'ปีงบประมาณ '+esc(fy):'ทุกปีงบประมาณ'}</div></div>
      <div class="stat"><div class="k">งบประมาณที่ได้รับ</div><div class="v">${money(bp)}</div><div class="s">บาท</div></div>
      <div class="stat"><div class="k">ใช้จ่ายจริง</div><div class="v">${money(bs)}</div><div class="s">ร้อยละ ${f2(pct(bs,bp))} ของงบที่ได้รับ</div></div>
      <div class="stat"><div class="k">เปิดให้ผู้เรียนทำแบบทดสอบ/ประเมิน</div><div class="v">${openCount}</div><div class="s">โครงการ</div></div>`;
    $('#list').innerHTML = rows.length ? `<table class="t"><thead><tr><th>โครงการ</th><th>ปีงบ</th><th>วันที่</th><th>ผู้รับผิดชอบ</th><th class="num">งบประมาณ (บาท)</th><th class="c">เปิดรับ</th></tr></thead><tbody>
      ${rows.map((p,i)=>`${!ty&&(i===0||rows[i-1]._pt!==p._pt)?`<tr class="ptsec"><td colspan="6">${esc(ptName(p._pt))} <span class="muted small">(${rows.filter(r=>r._pt===p._pt).length} โครงการ)</span></td></tr>`:''}<tr class="link ${isExpired({closeAt:closeAtOf(p)})?'expired':''}" data-id="${esc(p.id)}"><td><b>${esc(p.name)}</b><div class="muted small">${esc(p.location||'')}</div></td>
        <td class="small">${esc(p.fiscalYear||'')}</td><td class="small">${esc(thDate(p.startDate))}</td><td class="small">${esc(p.responsible||p.ownerName||'')}</td>
        <td class="num">${money(p.budgetPlanned)}</td><td class="c small">${isExpired({closeAt:closeAtOf(p)})?(p.closeOverride!=null?'<span class="pill gray">ปิดรับแล้ว</span>':'<span class="pill gray">ปิดรับอัตโนมัติ</span>'):[p.test?.preOpen&&'ก่อน',p.test?.postOpen&&'หลัง',p.surveyOpen!==false&&'ประเมิน'].filter(Boolean).map(x=>`<span class="pill">${x}</span>`).join(' ')||'<span class="pill off">ปิด</span>'}</td></tr>`).join('')}
      </tbody></table>` : `<div class="empty">ยังไม่มีโครงการ${q||fy||mine?'ที่ตรงกับเงื่อนไข':''}<br><br><a class="btn" href="#write-new">📝 เขียนโครงการใหม่</a></div>`;
    $$('#list tr.link').forEach(tr=>tr.onclick=()=>location.hash='p-'+tr.dataset.id);
  };
  $('#q').oninput=draw; $('#mine').onchange=draw;
  draw();
}

/* ------------------------------------------------------------------ */
/* ฟอร์มสร้าง/แก้ไขโครงการ                                             */
/* ------------------------------------------------------------------ */
// สิทธิ์แก้ไขโครงการ (ระบบสรุปผล): ผู้ดูแลระบบ, เจ้าของโครงการ, ผู้เขียนโครงการที่เชื่อมไว้ หรือ (โครงการเดิมที่ไม่มีเจ้าของ) ผู้รับผิดชอบที่ชื่อตรงกัน
const pjNm=t=>String(t||'').replace(/^(นางสาว|นาง|นาย|ว่าที่\s*ร\.?\s*ต\.?\s*(หญิง)?|ดร\.|น\.ส\.)/,'').replace(/\s+/g,'');
async function canEditProject(p){ if(!p||isAdmin()) return true; const u=S.user||{};
  if(p.owner===u.email) return true;
  if(p.proposalId){ try{ const pr=await S.store.getProposal(p.proposalId); if(pr?.owner && pr.owner===u.email) return true; }catch(e){} }
  if(!p.owner){ const me=pjNm((u.name||'')+(u.surname||'')); return !!me && pjNm(p.responsible).includes(me); }
  return false; }
const noEditHTML=(id)=>`<div class="card" style="background:#fff8e1;border-color:#f0c36d">🔒 แก้ไขได้เฉพาะเจ้าของโครงการหรือผู้ดูแลระบบ<div style="margin-top:10px"><a class="btn ghost" href="#p-${esc(id)}">← กลับไปหน้าโครงการ</a></div></div>`;
async function renderEdit(id){
  let p = id ? await S.store.getProject(id) : null;
  if(id && !p) throw new Error('ไม่พบโครงการนี้');
  if(p && !(await canEditProject(p))){ app.innerHTML=noEditHTML(id); return; }
  let hasResp=false;
  if(p){ hasResp=(await S.store.listResponses(id)).length>0; }
  // โครงการที่เชื่อมกับเมนูเขียนโครงการ: เติมประเภท และเป้าหมายเชิงคุณภาพ (= เป้าหมายเชิงผลลัพธ์ของโครงการที่เขียน) ถ้ายังว่าง
  let fromProp=false;
  if(p?.proposalId && (!p.ptype || !String(p.targetQual||'').trim())){ try{ const pr=await S.store.getProposal(p.proposalId);
    if(pr?.ptype && !p.ptype) p.ptype=pr.ptype;
    if(!String(p.targetQual||'').trim() && String(pr?.outcText||'').trim()){ p.targetQual=pr.outcText; fromProp=true; } }catch(e){} }
  const years=yearList(await S.store.getYears(), await S.store.listProjects());
  const pre=S.prefill; S.prefill=null;
  p = p || pre && {...pre, items:parseItems(itemsFor(pre.ptype)), surveyOpen:true, targetQualPct:80, budgetSource:'งบดำเนินงาน', actualQty:'',
    owner:S.user.email, ownerName:S.user.name, test:{questions:[],preOpen:true,postOpen:false,showScore:true,passPct:60}} || { fiscalYear:S.fy||(years.includes(String(currentFY()))?String(currentFY()):years[0]), items:parseItems(DEFAULT_ITEMS), surveyOpen:true, targetQualPct:80, budgetSource:'งบดำเนินงาน', actualQty:'',
    responsible:[S.user.prefix,S.user.name,' ',S.user.surname].join('').trim(), responsiblePos:S.user.position||'',
    owner:S.user.email, ownerName:S.user.name, test:{questions:[],preOpen:true,postOpen:false,showScore:true,passPct:60} };
  const v=k=>esc(p[k]??'');
  app.innerHTML=`
    <div class="row" style="margin-bottom:12px"><h1>${id?'แก้ไขโครงการ':'สร้างโครงการใหม่'}</h1><span class="spacer"></span>
      <a class="btn ghost" href="${id?'#p-'+esc(id):'#home'}">ยกเลิก</a></div>
    <form id="pf">
    <fieldset><legend>ข้อมูลโครงการ</legend>
      <label>ชื่อโครงการ *</label><input type="text" name="name" value="${v('name')}" required placeholder="เช่น โครงการอบรมอาชีพการทำไม้กวาดดอกหญ้า">
      <div class="grid g2">
        <div><label>ปีงบประมาณ</label><div class="row" style="flex-wrap:nowrap;gap:6px"><select name="fiscalYear" id="fySel">${fyOptions(years, p.fiscalYear)}</select>${S.user?'<button type="button" class="btn ghost sm" id="addY" title="เพิ่มปีงบประมาณ" style="white-space:nowrap">+ ปี</button>':''}</div></div>
        <div><label>ประเภทโครงการ</label>${p.proposalId?`<select disabled title="ตั้งจากหน้าเขียนโครงการ"><option>${esc(ptName(p.ptype))}</option></select>`:`<select name="ptype">${PT_ORDER.map(k=>`<option value="${k}" ${projPtype(p)===k?'selected':''}>${esc(ptName(k))}</option>`).join('')}</select>`}</div>
        <div><label>ผู้รับผิดชอบโครงการ</label><input type="text" name="responsible" value="${v('responsible')}" placeholder="ชื่อ-สกุล"></div>
        <div><label>ตำแหน่งผู้รับผิดชอบ</label><input type="text" name="responsiblePos" value="${v('responsiblePos')}"></div>
      </div>
      <label>หลักการและเหตุผล</label><textarea name="rationale" rows="5">${v('rationale')}</textarea>
      <label>วัตถุประสงค์ <span class="hint">(บรรทัดละ 1 ข้อ)</span></label><textarea name="objectives">${v('objectives')}</textarea>
    </fieldset>
    <fieldset><legend>เป้าหมาย</legend>
      <div class="grid g2">
        <div><label>กลุ่มเป้าหมาย</label><input type="text" name="targetGroup" value="${v('targetGroup')}" placeholder="เช่น ประชาชนทั่วไปในตำบล…"></div>
        <div><label>จำนวนเป้าหมาย (คน)</label><input type="number" min="0" name="targetQty" value="${v('targetQty')}"></div>
      </div>
      <label>เป้าหมายเชิงคุณภาพ${fromProp?' <span class="hint">(ดึงจากเป้าหมายเชิงผลลัพธ์ของโครงการที่เขียนไว้ — กดบันทึกเพื่อเก็บ)</span>':''}</label><textarea name="targetQual" rows="2">${v('targetQual')}</textarea>
      <label>เกณฑ์ความสำเร็จเชิงคุณภาพ <span class="hint">(ร้อยละของผู้ตอบที่พึงพอใจระดับมากขึ้นไป)</span></label>
      <input type="number" min="0" max="100" name="targetQualPct" value="${v('targetQualPct')}" style="max-width:160px">
    </fieldset>
    <fieldset><legend>ระยะเวลา สถานที่ และงบประมาณ</legend>
      <div class="grid g2">
        <div><label>วันเริ่ม</label><input type="date" name="startDate" value="${v('startDate')}"></div>
        <div><label>วันสิ้นสุด</label><input type="date" name="endDate" value="${v('endDate')}"></div>
      </div>
      <label>สถานที่ดำเนินการ</label><input type="text" name="location" value="${v('location')}">
      <div class="grid g2">
        <div><label>แหล่งงบประมาณ</label><input type="text" name="budgetSource" value="${v('budgetSource')}"></div>
        <div><label>งบประมาณที่ได้รับ (บาท)</label><input type="number" step="0.01" min="0" name="budgetPlanned" value="${v('budgetPlanned')}"></div>
        <div><label>ใช้จ่ายจริง (บาท)</label><input type="number" step="0.01" min="0" name="budgetSpent" value="${v('budgetSpent')}"></div>
      </div>
    </fieldset>
    <fieldset><legend>การดำเนินงานและผลที่ได้ <span class="muted small">(กรอกหลังจัดกิจกรรมได้)</span></legend>
      <label>ขั้นตอน/วิธีการดำเนินงาน <span class="hint">(บรรทัดละ 1 ขั้นตอน)</span></label><textarea name="method">${v('method')}</textarea>
      <label>จำนวนผู้เข้าร่วมจริง (คน) <span class="hint">— เว้นว่างไว้เพื่อใช้จำนวนผู้ตอบแบบประเมิน</span></label>
      <input type="number" min="0" name="actualQty" value="${v('actualQty')}" style="max-width:160px">
      <label>ผลการดำเนินงานเชิงคุณภาพ <span class="hint">(สิ่งที่เกิดขึ้นจริง เช่น ผลงาน การนำไปใช้)</span></label><textarea name="results">${v('results')}</textarea>
      <label>ปัญหาและอุปสรรค <span class="hint">(บรรทัดละ 1 ข้อ)</span></label><textarea name="problems" rows="3">${v('problems')}</textarea>
      <label>ข้อเสนอแนะ <span class="hint">(บรรทัดละ 1 ข้อ)</span></label><textarea name="suggestions" rows="3">${v('suggestions')}</textarea>
    </fieldset>
    <fieldset><legend>แบบประเมินความพึงพอใจ (มาตราส่วน 5 ระดับ)</legend>
      ${hasResp?'<div class="note">โครงการนี้มีผู้ตอบแบบประเมินแล้ว การเพิ่ม ลบ หรือสลับลำดับข้อคำถามจะทำให้คะแนนเดิมไม่ตรงข้อ ควรแก้แค่ถ้อยคำเท่านั้น</div>':''}
      <label>ข้อคำถาม <span class="hint">(บรรทัดละ 1 ข้อ · ขึ้นต้นด้วย # เพื่อตั้งชื่อด้าน)</span></label>
      <textarea name="items" rows="14" style="font-size:15px">${esc(itemsToText(p.items))}</textarea>
      <div class="row" style="margin-top:6px"><button type="button" class="btn sm" id="copyItems">📋 ใช้แบบประเมินจากโครงการเดิม</button><button type="button" class="btn ghost sm" id="resetItems">ใช้ชุดคำถามมาตรฐาน</button></div>
      <div id="copyNote" class="muted small" style="margin-top:4px"></div>
      <label style="display:flex;gap:8px;align-items:center;font-weight:400"><input type="checkbox" name="surveyOpen" ${p.surveyOpen!==false?'checked':''}> เปิดรับแบบประเมิน</label>
    </fieldset>
    <p class="muted small">แบบทดสอบก่อนเรียน-หลังเรียน ตั้งค่าได้ที่หน้าโครงการหลังบันทึก</p>
    <div class="row end"><a class="btn ghost" href="${id?'#p-'+esc(id):'#home'}">ยกเลิก</a><button class="btn" id="saveBtn">บันทึกโครงการ</button></div>
    </form>`;
  $('#resetItems').onclick=()=>{ $('[name=items]').value=itemsFor($('[name=ptype]')?.value||p?.ptype); $('#copyNote').textContent=''; };
  // เปลี่ยนประเภทเป็น "พัฒนาตนเอง" → ใช้แบบประเมินมาตรฐานของประเภทนี้ (เฉพาะเมื่อยังไม่มีผู้ตอบ)
  if($('[name=ptype]')) $('[name=ptype]').addEventListener('change',e=>{ if(hasResp) return; const ta=$('[name=items]'); const cur=ta.value.trim();
    if(e.target.value==='self' || cur===SELF_ITEMS || cur===DEFAULT_ITEMS){ ta.value=itemsFor(e.target.value); $('#copyNote').textContent=e.target.value==='self'?'ใช้แบบประเมินมาตรฐานของโครงการพัฒนาตนเองแล้ว':''; } });
  $('#copyItems').onclick=async()=>{
    const src=await pickSurveySource(id);
    if(!src) return;
    if(hasResp && !(await ask('โครงการนี้มีผู้ตอบแบบประเมินแล้ว การเปลี่ยนชุดคำถามจะทำให้คะแนนเดิมไม่ตรงข้อ ต้องการเปลี่ยนหรือไม่','เปลี่ยนชุดคำถาม'))) return;
    $('[name=items]').value=itemsToText(src.items);
    $('#copyNote').innerHTML=`✅ ใช้แบบประเมินจาก <b>${esc(src.name||'')}</b> (ปีงบประมาณ ${esc(src.fiscalYear||'-')}) แล้ว · แก้ไขเพิ่มเติมได้ก่อนกดบันทึก`;
    toast('นำข้อคำถามมาใช้แล้ว');
  };
  if($('#addY')) $('#addY').onclick=async()=>{ const y=await addYear(years); if(y){ years.push(y); years.sort((a,b)=>b-a); $('#fySel').innerHTML=fyOptions(years,y); } };
  $('#pf').onsubmit=async e=>{
    e.preventDefault(); const f=e.target; const fd=new FormData(f);
    const data={...p}; for(const [k,val] of fd.entries()) if(k!=='items'&&k!=='surveyOpen') data[k]=String(val).trim();
    if(data.ptype && data.ptype!==projPtype(p)) data.showLearner=data.ptype==='quality'||data.ptype==='staff';
    data.items=parseItems(fd.get('items')); data.surveyOpen=f.surveyOpen.checked;
    if(!data.items.some(i=>i.t==='q')){ toast('ต้องมีข้อคำถามอย่างน้อย 1 ข้อ'); return; }
    $('#saveBtn').disabled=true;
    try{ const nid=await S.store.saveProject(data); toast('บันทึกแล้ว'); location.hash='p-'+nid; }
    catch(err){ toast('บันทึกไม่สำเร็จ: '+err.message); $('#saveBtn').disabled=false; }
  };
}

/* ------------------------------------------------------------------ */
/* ตัวแก้ไขแบบทดสอบก่อน-หลังเรียน                                      */
/* ------------------------------------------------------------------ */
async function renderTestEditor(id){
  const p=await S.store.getProject(id); if(!p) throw new Error('ไม่พบโครงการนี้');
  if(!(await canEditProject(p))){ app.innerHTML=noEditHTML(id); return; }
  const t=p.test||{questions:[],preOpen:true,postOpen:false,showScore:true,passPct:60};
  const hasRows=(await S.store.listTests(id)).length>0;
  app.innerHTML=`<div class="row" style="margin-bottom:6px"><a href="#p-${esc(id)}" class="backbtn">← กลับไปหน้าโครงการ</a></div>
    <h1>แบบทดสอบก่อนเรียน-หลังเรียน</h1><p class="muted">ใส่ข้อสอบชุดเดียว ใช้ทั้งก่อนเรียนและหลังเรียน และเลือกให้ระบบสลับลำดับข้อในหลังเรียนได้ (ตั้งค่าด้านล่างช่องข้อสอบ)</p>
    ${hasRows?'<div class="note">มีผู้เรียนทำแบบทดสอบแล้ว ถ้าเพิ่ม ลบ หรือย้ายข้อในช่องข้อสอบ คะแนนเดิมจะคำนวณผิด ควรแก้เฉพาะถ้อยคำหรือเฉลยเท่านั้น (การเปลี่ยนตัวเลือก "สลับลำดับข้อ" ทำได้ ไม่กระทบคะแนน)</div>':''}
    <div class="grid g2" style="align-items:start">
      <div class="card"><h2>พิมพ์หรือวางข้อสอบ</h2>
        <p class="muted small" style="margin-top:-6px">บรรทัดคำถาม แล้วตามด้วยตัวเลือก ก. ข. ค. ง. บรรทัดละตัวเลือก <b>ใส่ * หน้าตัวเลือกที่ถูก</b> คัดลอกจาก Word มาวางได้</p>
        <textarea id="tx" rows="22" style="font-size:15px">${esc(t.questions?.length?testToText(t.questions):'')}</textarea>
        <div class="row" style="margin-top:6px"><button type="button" class="btn ghost sm" id="sample">ใส่ตัวอย่างรูปแบบ</button></div>
        <label>เกณฑ์ผ่าน (ร้อยละ)</label><input type="number" id="cut" min="0" max="100" value="${esc(t.passPct??60)}" style="max-width:140px">
        <label style="display:flex;gap:8px;align-items:center;font-weight:400"><input type="checkbox" id="pre" ${t.preOpen?'checked':''}> เปิดรับแบบทดสอบก่อนเรียน</label>
        <label style="display:flex;gap:8px;align-items:center;font-weight:400;margin-top:4px"><input type="checkbox" id="post" ${t.postOpen?'checked':''}> เปิดรับแบบทดสอบหลังเรียน</label>
        <label style="display:flex;gap:8px;align-items:center;font-weight:400;margin-top:4px"><input type="checkbox" id="show" ${t.showScore!==false?'checked':''}> แสดงคะแนนให้ผู้เรียนเห็นทันทีหลังส่ง</label>
        <label>การสลับลำดับข้อ</label>
        <select id="shf">${Object.entries(SHUFFLE_MODES).map(([k,v])=>`<option value="${k}" ${(t.shuffle||'none')===k?'selected':''}>${v}</option>`).join('')}</select>
        <label style="display:flex;gap:8px;align-items:center;font-weight:400;margin-top:6px"><input type="checkbox" id="shfo" ${t.shuffleOpt?'checked':''}> สลับตัวเลือก ก ข ค ง ด้วย</label>
        <p class="muted small">ระบบตรวจคำตอบตามข้อเดิมเสมอ คะแนนก่อนและหลังเรียนจึงเปรียบเทียบกันได้ถูกต้อง แม้ลำดับที่ผู้เรียนเห็นจะต่างกัน</p>
        <p class="muted small">ถ้าแสดงคะแนนทันที เฉลยจะถูกส่งไปที่เครื่องผู้เรียนด้วย ผู้ที่ชำนาญคอมพิวเตอร์อาจเปิดดูเฉลยได้</p>
        <div class="row end" style="margin-top:10px"><a class="btn ghost" href="#p-${esc(id)}">ยกเลิก</a><button class="btn" id="sv">บันทึกแบบทดสอบ</button></div>
      </div>
      <div class="card"><h2>ตัวอย่างที่ผู้เรียนจะเห็น <span class="muted small" id="cnt"></span></h2>
        <div class="row" style="margin-bottom:10px"><div class="tabs"><button type="button" class="btn sm" id="tbPre">ก่อนเรียน</button><button type="button" class="btn ghost sm" id="tbPost">หลังเรียน</button></div>
          <span class="spacer"></span><button type="button" class="btn ghost sm" id="cpTest">คัดลอกข้อสอบไปพิมพ์ (ลำดับนี้)</button></div>
        <div class="muted small" id="shNote" style="margin-bottom:8px"></div><div id="err"></div><div id="prev" class="sv"></div></div>
    </div>`;
  let view='pre', layout=null;
  const draw=()=>{
    const {questions,errors}=parseTest($('#tx').value);
    $('#cnt').textContent=`(${questions.length} ข้อ)`;
    $('#err').innerHTML=errors.length?`<div class="note">${errors.slice(0,8).map(esc).join('<br>')}${errors.length>8?'<br>…':''}</div>`:'';
    const mode=$('#shf').value;
    layout=testLayout(id, view, {questions, shuffle:mode, shuffleOpt:$('#shfo').checked}, true);
    $('#tbPre').className='btn sm'+(view==='pre'?'':' ghost'); $('#tbPost').className='btn sm'+(view==='post'?'':' ghost');
    $('#shNote').textContent = mode==='random' ? 'โหมดสุ่ม: ผู้เรียนแต่ละคนจะเห็นลำดับต่างจากนี้ (ตัวอย่างนี้คือลำดับเดิม ใช้สำหรับพิมพ์และบันทึกจากกระดาษ)'
      : mode==='post' && view==='post' ? 'ลำดับหลังเรียนที่สลับแล้ว ทุกคนเห็นเหมือนกัน (หน้าบันทึกจากกระดาษของครูก็ใช้ลำดับนี้)' : '';
    $('#prev').innerHTML=layout.qOrder.map((i,k)=>{ const q=questions[i];
      return `<div class="q"><div class="qt">${k+1}. ${esc(q.q)} ${i!==k?`<span class="muted small">(ข้อเดิม ${i+1})</span>`:''}</div>${layout.optOrders[i].map((j,m)=>`<div class="${j===q.ans?'opt-ok':''}">${OPT_LABELS[m]||m+1}. ${esc(q.opts[j])}${j===q.ans?' ✓':''}</div>`).join('')}</div>`; }).join('')||'<div class="empty">ยังไม่มีข้อสอบ</div>';
    return {questions,errors};
  };
  $('#tx').oninput=draw; $('#shf').onchange=draw; $('#shfo').onchange=draw; draw();
  $('#tbPre').onclick=()=>{ view='pre'; draw(); }; $('#tbPost').onclick=()=>{ view='post'; draw(); };
  $('#cpTest').onclick=()=>{
    const {questions}=draw(); if(!questions.length) return;
    const body=layout.qOrder.map((i,k)=>`${k+1}. ${questions[i].q}\n`+layout.optOrders[i].map((j,m)=>`    ${OPT_LABELS[m]||m+1}. ${questions[i].opts[j]}`).join('\n')).join('\n\n');
    const key=layout.qOrder.map((i,k)=>`${k+1}.${OPT_LABELS[layout.optOrders[i].indexOf(questions[i].ans)]}`).join('  ');
    copyText(`แบบทดสอบ${view==='pre'?'ก่อนเรียน':'หลังเรียน'}\n\n${body}\n\n----- เฉลย -----\n${key}`);
  };
  $('#sample').onclick=()=>{ $('#tx').value=($('#tx').value.trim()?$('#tx').value.trim()+'\n\n':'')+TEST_SAMPLE; draw(); };
  $('#sv').onclick=async()=>{
    const {questions,errors}=draw();
    if(errors.length){ toast('กรุณาแก้ไขข้อสอบให้ถูกต้องก่อนบันทึก'); return; }
    p.test={questions,preOpen:$('#pre').checked,postOpen:$('#post').checked,showScore:$('#show').checked,passPct:num($('#cut').value)||60,
      shuffle:$('#shf').value, shuffleOpt:$('#shfo').checked};
    await S.store.saveProject(p); toast('บันทึกแบบทดสอบแล้ว'); location.hash='p-'+id;
  };
}

/* ------------------------------------------------------------------ */
/* หน้ารายละเอียดโครงการ + ผลวิเคราะห์                                 */
/* ------------------------------------------------------------------ */
/* ปีงบประมาณ: รายการที่แอดมินเพิ่มไว้ + ปีที่มีโครงการอยู่แล้ว */
function yearList(stored, ps=[]){
  const ys=[...new Set([...(stored||[]), ...ps.map(p=>p.fiscalYear)].map(y=>String(y||'').trim()).filter(y=>/^\d{4}$/.test(y)))];
  if(!ys.length) ys.push(String(currentFY()));
  return ys.sort((a,b)=>b-a);
}
const fyTag=y=>{ const c=currentFY(); return +y===c?' (ปีปัจจุบัน)':+y===c+1?' (ปีหน้า)':''; };
function fyOptions(years, sel){
  const c=String(currentFY()); const pick=sel||(years.includes(c)?c:years[0]);
  return years.map(y=>`<option value="${esc(y)}" ${y===String(pick)?'selected':''}>${esc(y)}${fyTag(y)}</option>`).join('');
}
function addYearDialog(years){
  const next=String(Math.max(currentFY(), ...years.map(Number))+1);
  return new Promise(res=>{
    const m=document.createElement('div'); m.className='modal';
    m.innerHTML=`<div class="box"><h2 style="margin-top:0">+ เพิ่มปีงบประมาณ</h2><label>ปีงบประมาณ (พ.ศ.)</label>
      <input type="number" id="ny" value="${next}" min="2500" max="2700"><div class="err" id="nyErr" style="margin-top:4px"></div>
      <div class="row end" style="margin-top:14px"><button class="btn ghost" data-v="0">ยกเลิก</button><button class="btn" data-v="1">เพิ่ม</button></div></div>`;
    m.addEventListener('click',e=>{ const v=e.target.dataset.v; if(v==null) return;
      if(v==='0'){ m.remove(); res(null); return; }
      const y=String($('#ny',m).value).trim();
      if(!/^25\d\d$|^26\d\d$/.test(y)){ $('#nyErr',m).textContent='กรุณาใส่ปี พ.ศ. 4 หลัก เช่น '+next; return; }
      if(years.includes(y)){ $('#nyErr',m).textContent='มีปีนี้อยู่แล้ว'; return; }
      m.remove(); res(y); });
    document.body.appendChild(m); $('#ny',m).focus();
  });
}
async function addYear(years){
  const y=await addYearDialog(years); if(!y) return null;
  const stored=await S.store.getYears(); await S.store.saveYears([...new Set([...stored,...years,y])]);
  toast('เพิ่มปีงบประมาณ '+y+' แล้ว'); return y;
}
function yearPills(years, sel, all=true){
  return `<div class="tabs" id="fyTabs">${all?`<button type="button" class="btn sm ${sel===''?'':'ghost'}" data-y="">ทุกปี</button>`:''}${years.map(y=>`<button type="button" class="btn sm ${sel===y?'':'ghost'}" data-y="${esc(y)}">ปีงบประมาณ ${esc(y)}${fyTag(y)}</button>`).join('')}
    ${S.user?'<button type="button" class="btn ghost sm" id="addY" style="border-style:dashed">+ ปีงบประมาณ</button>':''}</div>`;
}
function distTable(title, rows, total){
  return `<div><h3 style="font-size:16px;margin:0 0 6px">${esc(title)}</h3><table class="t"><thead><tr><th>${esc(title)}</th><th class="num">จำนวน</th><th class="num">ร้อยละ</th></tr></thead><tbody>
    ${rows.map(r=>`<tr><td>${esc(r.label)}</td><td class="num">${r.n}</td><td class="num">${f2(r.pct)}</td></tr>`).join('')}
    <tr class="tot"><td>รวม</td><td class="num">${total}</td><td class="num">${total?'100.00':'-'}</td></tr></tbody></table></div>`;
}
async function renderProject(id, keep=false){
  const keepY=keep?window.scrollY:0; const openDet=keep?$$('#app details').map(d=>d.open):[];
  if(!keep) app.innerHTML='<div class="empty">กำลังโหลด…</div>';
  const p=await S.store.getProject(id); if(!p) throw new Error('ไม่พบโครงการนี้');
  const [resps, photos, trows]=await Promise.all([S.store.listResponses(id), S.store.listPhotos(id), S.store.listTests(id)]);
  const classes=await S.store.getClasses().catch(()=>DEFAULT_CLASSES);
  canonRooms(resps,classes); canonRooms(trows,classes);
  const st=computeStats(p,resps), ts=testStats(p,trows,classes); const t=num(p.targetQty);
  const joinUrl=learnerUrl(id,'j');
  const summary=autoSummary(p,st,ts);
  const T=p.test||{}; const nQ=(T.questions||[]).length;
  const ce=await canEditProject(p);
  const tog=(k,on,label)=>`<button class="btn ${on?'':'ghost'} sm tog" data-k="${k}" ${ce?'':'disabled title="เปิด/ปิดได้เฉพาะเจ้าของโครงการ"'}>${on?'● ':'○ '}${label}: ${on?'เปิด':'ปิด'}</button>`;
  app.innerHTML=`
    <div class="row" style="margin-bottom:6px"><a href="#home" class="backbtn">← โครงการทั้งหมด</a></div>
    <div class="row" style="margin-bottom:14px;align-items:flex-start">
      <div style="flex:1;min-width:260px"><h1>${esc(p.name)}</h1>
        <div class="muted">${esc(dateRange(p))}${p.location?' · '+esc(p.location):''}</div>
        <div class="muted small">ปีงบประมาณ ${esc(p.fiscalYear||'-')} · ผู้รับผิดชอบ ${esc(p.responsible||'-')}</div></div>
      <div class="row"><span id="newBanner" class="pill" style="display:none;cursor:pointer;background:#fff3cd;color:#7a5a00;font-size:14px;padding:6px 12px">📥 มีผลใหม่เข้ามา — กดเพื่อดู</span><button class="btn ghost" id="refP" title="โหลดข้อมูลล่าสุด">🔄 รีเฟรช</button><a class="btn" href="#r-${esc(id)}">📄 รายงานสรุปผล</a>${ce?`<a class="btn ghost" href="#edit-${esc(id)}">แก้ไข</a><button class="btn ghost danger" id="delP">ลบ</button>`:`<span class="pill" title="แก้ไข/ลบได้เฉพาะเจ้าของโครงการหรือผู้ดูแลระบบ">🔒 ${esc(p.ownerName||p.responsible||'ครูท่านอื่น')}</span>`}</div>
    </div>
    <div class="grid g4" style="margin-bottom:16px">
      <div class="stat"><div class="k">ผู้เข้าร่วมโครงการ</div><div class="v">${st.actual}${t?` <span style="font-size:16px;font-weight:400">/ ${t} คน</span>`:''}</div>
        <div class="s">${t?`ร้อยละ ${f2(pct(st.actual,t))} · ${st.actual>=t?'บรรลุเป้าหมาย':'ยังไม่บรรลุเป้าหมาย'}`:'ยังไม่ได้กำหนดเป้าหมาย'}</div></div>
      <div class="stat"><div class="k">คะแนนเฉลี่ย ก่อน → หลังเรียน</div><div class="v">${ts.has?`${f2(ts.preS.mean)} → ${f2(ts.postS.mean)}`:'–'}</div><div class="s">${ts.has?`เต็ม ${ts.N} · ผ่านเกณฑ์หลังเรียน ร้อยละ ${f2(ts.postS.passP)}`:'ยังไม่มีผลการทดสอบ'}</div></div>
      <div class="stat"><div class="k">ความพึงพอใจโดยรวม</div><div class="v">${st.n?f2(st.overall.mean):'–'}</div><div class="s">${st.n?`ระดับ${st.overall.lvl} · ผู้ตอบ ${st.n} คน`:'ยังไม่มีผู้ตอบ'}</div></div>
      <div class="stat"><div class="k">งบประมาณใช้จริง</div><div class="v">${money(p.budgetSpent)}</div><div class="s">จาก ${money(p.budgetPlanned)} บาท (ร้อยละ ${f2(pct(num(p.budgetSpent),num(p.budgetPlanned)))})</div></div>
    </div>

    ${(()=>{ const ca=closeAtOf(p); const exp=isExpired({closeAt:ca}); const fd=t=>new Date(t).toLocaleDateString('th-TH',{day:'numeric',month:'long',year:'numeric'}); const ov=p.closeOverride!=null;
      const adm=isAdmin()?`<div class="row" style="margin-top:8px;gap:6px;align-items:center">${exp
        ?`<b>🔓 เปิดรับต่อ</b> <select id="reopenDays" style="width:auto">${[1,3,7,14,30].map(n=>`<option value="${n}" ${n===7?'selected':''}>${n} วัน</option>`).join('')}</select><button class="btn sm" id="reopenP">เปิดโครงการ</button>`
        :`<button class="btn ghost sm danger" id="closeP">🔒 ปิดโครงการทันที</button>`}${ov?`<button class="btn ghost sm" id="autoP" title="กลับไปปิดอัตโนมัติหลังวันสิ้นสุด 3 วัน">↺ ใช้การปิดอัตโนมัติ</button>`:''}</div>`:'';
      if(exp) return `<div class="note"><b>ปิดรับจากผู้เรียนแล้ว</b> ${ov?`(ผู้ดูแลปิดเมื่อ ${fd(ca)})`:`เนื่องจากเลยวันจัดกิจกรรมมาเกิน 3 วัน (ปิดเมื่อ ${fd(ca)})`} — ครูและแอดมินยังบันทึกผลจากกระดาษ แก้ไข และออกรายงานได้ตามปกติ${isAdmin()?'':' หากต้องการเปิดให้ผู้เรียนอีก ติดต่อผู้ดูแลระบบ'}${adm}</div>`;
      if(ov) return `<div class="note" style="background:#e8f5ee;border-color:#9fd3b8"><b>🔓 ผู้ดูแลเปิดรับต่อ</b> ถึงวันที่ ${fd(ca)} (ปิดอัตโนมัติเมื่อครบกำหนด)${adm}</div>`;
      return isAdmin()&&ca?`<div class="muted small" style="margin:-6px 0 12px">ปิดรับจากผู้เรียนอัตโนมัติ ${fd(ca)}${adm.replace('margin-top:8px','margin-top:4px')}</div>`:''; })()}
    <div class="card">
      <h2>QR Code สำหรับผู้เรียน</h2>
      <div class="qr">
        <div id="qrbox"></div>
        <div style="flex:1;min-width:260px">
          <p style="margin-top:0">ผู้เรียนสแกนแล้วจะเข้าหน้าโครงการนี้ เลือกทำแบบทดสอบก่อนเรียน หลังเรียน หรือแบบประเมินความพึงพอใจได้ (เฉพาะส่วนที่เปิดไว้)${!S.firebase?' <span class="muted small">(โหมดทดลอง: ทำได้เฉพาะในเบราว์เซอร์เครื่องนี้)</span>':''}</p>
          <div class="linkbox">${esc(joinUrl)}</div>
          <div class="row" style="margin-top:8px"><button class="btn ghost sm" id="cpUrl">คัดลอกลิงก์</button><a class="btn ghost sm" href="${PAGE_MODE==='learner'?'#j-'+esc(id):esc(joinUrl)}" ${PAGE_MODE==='learner'?'':'target="_blank"'}>เปิดหน้าผู้เรียน ↗</a></div>
          <div class="row" style="margin-top:12px">${tog('pre',!!T.preOpen&&nQ>0,'ก่อนเรียน')}${tog('post',!!T.postOpen&&nQ>0,'หลังเรียน')}${tog('sat',p.surveyOpen!==false,'ประเมินความพึงพอใจ')}</div>
        </div>
      </div>
    </div>

    <div class="card">
      <div class="row"><h2 style="margin:0">สรุปผลอัตโนมัติ</h2><span class="spacer"></span><button class="btn ghost sm" id="cpSum">คัดลอกข้อความ</button></div>
      <p style="margin-bottom:0;text-indent:2em">${esc(summary)}</p>
    </div>

    <div class="card" style="overflow-x:auto">
      <div class="row"><h2 style="margin:0">แบบทดสอบก่อนเรียน-หลังเรียน ${nQ?`<span class="muted small">(${nQ} ข้อ · เกณฑ์ผ่านร้อยละ ${esc(T.passPct??60)})</span>`:''}</h2><span class="spacer"></span>
        ${ce?`<a class="btn ${nQ?'ghost':''} sm" href="#test-${esc(id)}">${nQ?'แก้ไขข้อสอบ':'+ สร้างแบบทดสอบ'}</a>`:''}
        ${nQ?`<a class="btn ghost sm" href="#pre-${esc(id)}">บันทึกก่อนเรียน (กระดาษ)</a><a class="btn ghost sm" href="#post-${esc(id)}">บันทึกหลังเรียน (กระดาษ)</a>`:''}</div>
      ${!nQ?'<div class="empty">ยังไม่ได้สร้างแบบทดสอบ</div>':!ts.has?'<div class="empty">ยังไม่มีผู้เรียนทำแบบทดสอบ</div>':`
      <table class="t" style="margin-top:12px"><thead><tr><th>การทดสอบ</th><th class="num">ผู้ทำ (คน)</th><th class="num">x̄</th><th class="num">S.D.</th><th class="num">ร้อยละ</th><th class="num">ผ่านเกณฑ์</th></tr></thead><tbody>
        <tr><td>ก่อนเรียน</td><td class="num">${ts.pre.length}</td><td class="num">${f2(ts.preS.mean)}</td><td class="num">${f2(ts.preS.sd)}</td><td class="num">${f2(ts.preS.pm)}</td><td class="num">${ts.preS.pass} (${f2(ts.preS.passP)}%)</td></tr>
        <tr><td>หลังเรียน</td><td class="num">${ts.post.length}</td><td class="num">${f2(ts.postS.mean)}</td><td class="num">${f2(ts.postS.sd)}</td><td class="num">${f2(ts.postS.pm)}</td><td class="num">${ts.postS.pass} (${f2(ts.postS.passP)}%)</td></tr>
        ${ts.pairs.length?`<tr class="tot"><td>ผลต่าง (ทำครบ 2 ครั้ง ${ts.pairs.length} คน)</td><td></td><td class="num">${ts.diff.mean>=0?'+':''}${f2(ts.diff.mean)}</td><td></td><td class="num">${ts.diff.mean>=0?'+':''}${f2(pct(ts.diff.mean,ts.N))}</td><td class="num">คะแนนเพิ่ม ${ts.improved} คน</td></tr>`:''}
      </tbody></table>
      ${(()=>{ const fail=ts.learners.filter(l=>l.post!=null&&pct(l.post,ts.N)<ts.cut); if(!fail.length) return '';
        return `<div class="note" style="margin-top:12px"><b>ยังไม่ผ่านเกณฑ์หลังเรียน ${fail.length} คน</b> — ควรสอนซ่อมเสริม/ทบทวน แล้วให้ทำแบบทดสอบหลังเรียนใหม่ได้ไม่จำกัดครั้ง (ระบบใช้คะแนนครั้งที่ดีที่สุด)
          <div style="margin-top:6px">${fail.map(l=>`<span class="pill off" style="margin:2px">${esc(l.name)} · ${l.post}/${ts.N}${l.postTries>1?` · ครั้งที่ ${l.postTries}`:''}</span>`).join(' ')}</div>
          <button class="btn ghost sm" id="cpFail" style="margin-top:8px">คัดลอกรายชื่อ</button></div>`; })()}
      <details style="margin-top:12px"><summary style="cursor:pointer;font-weight:600">คะแนนรายบุคคล (${ts.learners.length} คน)</summary>
        <table class="t"><thead><tr><th class="c">ที่</th><th>รหัส</th><th>ชื่อ-สกุล</th><th>ห้องเรียน</th><th class="num">ก่อนเรียน</th><th class="num">หลังเรียน</th><th class="num">ผลต่าง</th><th>ผล</th><th></th></tr></thead><tbody>
        ${ts.learners.map((l,i)=>{ const d=l.pre!=null&&l.post!=null?l.post-l.pre:null; const pass=l.post!=null&&pct(l.post,ts.N)>=ts.cut;
          return `<tr><td class="c">${i+1}</td><td class="small">${esc(l.sid)}</td><td>${esc(l.name)}</td><td class="small">${esc(l.room)}</td><td class="num">${l.pre??'-'}</td><td class="num">${l.post??'-'}${l.postTries>1?`<div class="muted small">ดีที่สุดจาก ${l.postTries} ครั้ง</div>`:''}</td><td class="num">${d==null?'-':(d>0?'+':'')+d}</td><td>${l.post==null?'<span class="muted">ยังไม่ทำหลังเรียน</span>':pass?'<span class="pill">ผ่าน</span>':'<span class="pill off">ไม่ผ่าน</span>'}</td><td class="num"><button class="btn ghost danger sm dell" data-k="${esc(l.key)}" data-n="${esc(l.name)}">ลบ</button></td></tr>`; }).join('')}
        </tbody></table></details>
      ${ts.rooms.length>1?`<details style="margin-top:8px"><summary style="cursor:pointer;font-weight:600">สรุปรายห้องเรียน (มีผู้ทำ ${ts.rooms.filter(r=>r.preN||r.postN).length} จาก ${ts.rooms.length} ห้อง)</summary>
        <table class="t"><thead><tr><th>ห้องเรียน</th><th class="num">ก่อนเรียน (คน)</th><th class="num">x̄ ก่อน</th><th class="num">หลังเรียน (คน)</th><th class="num">x̄ หลัง</th></tr></thead><tbody>
        ${ts.rooms.map(r=>`<tr class="${r.preN||r.postN?'':'expired'}"><td>${esc(r.room)}</td><td class="num">${r.preN}</td><td class="num">${r.preN?f2(r.preM):'-'}</td><td class="num">${r.postN}</td><td class="num">${r.postN?f2(r.postM):'-'}</td></tr>`).join('')}</tbody></table></details>`:''}
      <details style="margin-top:8px"><summary style="cursor:pointer;font-weight:600">ร้อยละที่ตอบถูกรายข้อ</summary>
        <table class="t"><thead><tr><th>ข้อ</th><th class="num">ก่อนเรียน</th><th class="num">หลังเรียน</th><th style="width:25%"></th></tr></thead><tbody>
        ${ts.items.map((it,i)=>`<tr><td>${i+1}. ${esc(it.q)}</td><td class="num">${f2(it.pre)}</td><td class="num">${f2(it.post)}</td><td><div class="bar" style="margin-bottom:3px"><i style="width:${it.pre}%;background:#9bb8ad"></i></div><div class="bar"><i style="width:${it.post}%"></i></div></td></tr>`).join('')}
        </tbody></table></details>
      <details style="margin-top:8px"><summary style="cursor:pointer;font-weight:600">รายการส่งทั้งหมด (${trows.length})</summary>
        <table class="t"><tbody>${trows.map(r=>`<tr><td>${r.kind==='pre'?'ก่อนเรียน':'หลังเรียน'}</td><td class="small">${esc(r.sid||'')}</td><td>${esc(r.name)}</td><td class="small muted">${new Date(r.at).toLocaleString('th-TH')}</td><td class="num"><button class="btn ghost danger sm delt" data-id="${esc(r.id)}">ลบ</button></td></tr>`).join('')}</tbody></table></details>`}
    </div>

    <div class="card" style="overflow-x:auto">
      <div class="row"><h2 style="margin:0">ผลการประเมินความพึงพอใจ</h2><span class="spacer"></span><a class="btn ghost sm" href="#sat-${esc(id)}">บันทึกจากแบบประเมินกระดาษ</a></div>
      ${st.n?`<table class="t" style="margin-top:12px"><thead><tr><th>รายการประเมิน</th><th class="num">x̄</th><th class="num">S.D.</th><th class="num">ร้อยละ</th><th>ระดับ</th><th style="width:20%"></th></tr></thead><tbody>
      ${(()=>{ let k=0; return st.rows.map(r=>r.t==='h'
        ? `<tr class="sec"><td>${esc(r.text)}</td><td class="num">${r.n?f2(r.mean):'-'}</td><td class="num">${r.n?f2(r.sd):'-'}</td><td class="num">${r.n?f2(r.mean*20):'-'}</td><td>${r.n?r.lvl:''}</td><td></td></tr>`
        : `<tr><td>${++k}. ${esc(r.text)}</td><td class="num">${f2(r.mean)}</td><td class="num">${f2(r.sd)}</td><td class="num">${f2(r.mean*20)}</td><td>${r.lvl}</td><td><div class="bar"><i style="width:${r.mean/5*100}%"></i></div></td></tr>`).join(''); })()}
      <tr class="tot"><td>ภาพรวม</td><td class="num">${f2(st.overall.mean)}</td><td class="num">${f2(st.overall.sd)}</td><td class="num">${f2(st.overall.mean*20)}</td><td>${st.overall.lvl}</td><td><div class="bar"><i style="width:${st.overall.mean/5*100}%"></i></div></td></tr>
      </tbody></table>
      <p class="muted small">ร้อยละ = ค่าเฉลี่ย × 20 (เทียบกับคะแนนเต็ม 5) · เกณฑ์: 4.51–5.00 มากที่สุด · 3.51–4.50 มาก · 2.51–3.50 ปานกลาง · 1.51–2.50 น้อย · 1.00–1.50 น้อยที่สุด</p>`
      :'<div class="empty">ยังไม่มีผู้ตอบแบบประเมิน</div>'}
    </div>

    ${st.n?`<div class="card"><h2>ข้อมูลทั่วไปของผู้ตอบแบบประเมิน</h2><div class="grid g2" style="grid-template-columns:repeat(auto-fit,minmax(240px,1fr))">
      ${distTable('เพศ',st.gender,st.n)}${distTable('อายุ',st.age,st.n)}${p.ptype==='staff'?distTable('ตำแหน่ง',st.level,st.n):distTable('ระดับชั้น',st.level,st.n)+distTable('ห้องเรียน',st.room,st.n)}</div></div>`:''}

    ${st.comments.length||ce?`<div class="card"><div class="row" style="align-items:center"><h2 style="margin:0">ข้อเสนอแนะจากผู้ตอบ (${st.comments.length})</h2><span class="spacer"></span>${ce?`<button class="btn ghost sm" id="editCm">✏️ แก้ไขข้อเสนอแนะ</button>`:''}</div>
      ${typeof p.commentsEdit==='string'?'<div class="muted small" style="margin:4px 0">ใช้ข้อความที่แก้ไขแล้ว (ใช้ในรายงานสรุปผลด้วย)</div>':''}
      <div id="cmView">${st.comments.length?`<ul style="margin:6px 0 0">${st.comments.map(c=>`<li>${esc(c)}</li>`).join('')}</ul>`:'<div class="muted">- ไม่มี -</div>'}</div>
      <div id="cmEdit" style="display:none;margin-top:8px"><label>ข้อเสนอแนะ <span class="hint">(1 บรรทัด = 1 ข้อ · ลบบรรทัดที่ไม่ต้องการ แก้ถ้อยคำได้)</span></label>
        <textarea id="cmTa" rows="8">${esc(st.comments.join('\n'))}</textarea>
        <div class="row end" style="margin-top:6px"><button class="btn ghost sm" id="cmReset">คืนค่าตามที่ผู้ตอบเขียน</button><button class="btn ghost sm" id="cmCancel">ยกเลิก</button><button class="btn sm" id="cmSave">บันทึก</button></div></div></div>`:''}

    <div class="card">
      <div class="row"><h2 style="margin:0">ภาพกิจกรรม (${photos.length})</h2><span class="spacer"></span>
        <label class="btn ghost sm" style="margin:0;font-weight:400">+ เพิ่มภาพ<input type="file" accept="image/*" multiple id="phIn" hidden></label></div>
      <p class="muted small">ระบบย่อขนาดภาพให้อัตโนมัติ และจะนำภาพไปใส่ในภาคผนวกของรายงานตามลำดับนี้ <b>คลิกค้างที่ภาพแล้วลากเพื่อสลับตำแหน่ง</b> (บนมือถือใช้ปุ่ม ◀ ▶) แนะนำโครงการละ 4–8 ภาพ</p>
      <div class="photos" id="phs">${photos.map((ph,i)=>`<figure data-id="${esc(ph.id)}" draggable="true"><div class="phnum">${i+1}</div><img src="${ph.data}" alt="" draggable="false">
        <figcaption><input type="text" value="${esc(ph.caption||'')}" placeholder="คำบรรยายภาพ" class="cap">
        <div class="row" style="margin-top:4px;gap:4px"><button class="btn ghost sm mvph" data-d="-1" ${i?'':'disabled'} title="เลื่อนไปก่อนหน้า">◀</button><button class="btn ghost sm mvph" data-d="1" ${i<photos.length-1?'':'disabled'} title="เลื่อนไปถัดไป">▶</button><span class="spacer"></span><button class="btn ghost danger sm delph">ลบภาพ</button></div></figcaption></figure>`).join('')}</div>
    </div>

    <div class="card" style="overflow-x:auto">
      <h2>รายชื่อผู้ตอบแบบประเมินความพึงพอใจ (${resps.length})</h2>
      ${resps.length?`<table class="t"><thead><tr><th class="c">ที่</th><th>ชื่อ-สกุล</th><th>เพศ</th><th>อายุ</th><th>${p.ptype==='staff'?'ตำแหน่ง':'ระดับชั้น'}</th><th>ห้องเรียน</th><th class="num">ค่าเฉลี่ย</th><th></th></tr></thead><tbody>
      ${resps.map((r,i)=>`<tr><td class="c">${i+1}</td><td>${esc(r.name)}</td><td>${esc(r.gender)}</td><td>${esc(r.age)}</td><td class="small">${esc(r.level||'')}</td><td class="small">${esc(r.room||r.occ||'')}</td>
        <td class="num">${f2(msd((r.scores||[]).filter(x=>x>=1&&x<=5)).mean)}</td><td class="num"><button class="btn ghost danger sm delr" data-id="${esc(r.id)}">ลบ</button></td></tr>`).join('')}</tbody></table>`
      :'<div class="empty">ยังไม่มีข้อมูล</div>'}
    </div>`;

  if(keep){ $$('#app details').forEach((d,i)=>{ if(openDet[i]) d.open=true; }); window.scrollTo(0,keepY); }
  if(!window.QRCode){ try{ await loadScript('https://cdnjs.cloudflare.com/ajax/libs/qrcodejs/1.0.0/qrcode.min.js'); }catch(e){} }
  try{ if(window.QRCode) new QRCode($('#qrbox'),{text:joinUrl,width:180,height:180,correctLevel:QRCode.CorrectLevel.M}); else $('#qrbox').textContent='โหลด QR ไม่ได้'; }catch(e){}
  $('#cpUrl').onclick=()=>copyText(joinUrl);
  $('#refP').onclick=()=>{ S.store.invalidate?.(`projects/${id}`); S.lastAuto=Date.now(); renderProject(id,true); };
  if($('#newBanner')) $('#newBanner').onclick=()=>$('#refP').click();
  if($('#cpFail')) $('#cpFail').onclick=()=>copyText(ts.learners.filter(l=>l.post!=null&&pct(l.post,ts.N)<ts.cut).map((l,i)=>`${i+1}. ${l.name}${l.sid?' ('+l.sid+')':''} ได้ ${l.post}/${ts.N}`).join('\n'));
  // อัปเดตอัตโนมัติเมื่อผู้เรียนส่งข้อมูลเข้ามา
  if(S.watchPid!==id){
    if(S.unsub){ try{ S.unsub(); }catch(e){} }
    S.watchPid=id; let t=null; S.lastAuto=Date.now();
    const doRefresh=()=>{ if(location.hash!=='#p-'+id || $('.modal') || document.activeElement?.closest('#phs')) return;
      S.store.invalidate?.(`projects/${id}/`); S.lastAuto=Date.now(); toast('📥 มีข้อมูลใหม่จากผู้เรียน'); renderProject(id,true); };
    // โหลดใหม่ทั้งหน้าไม่เกินทุก 60 วินาที (ช่วงที่ผู้เรียนส่งพร้อมกันจำนวนมาก จะไม่อ่านฐานข้อมูลซ้ำ ๆ)
    S.unsub=S.store.watchProject(id, ()=>{ clearTimeout(t); const wait=Math.max(1000, 60000-(Date.now()-S.lastAuto));
      const b=$('#newBanner'); if(b) b.style.display='';
      t=setTimeout(doRefresh, wait); });
  }
  $('#cpSum').onclick=()=>copyText(summary);
  $$('.tog').forEach(b=>b.onclick=async()=>{ if(!ce) return;
    const k=b.dataset.k;
    if(k==='sat') p.surveyOpen=p.surveyOpen===false;
    else { if(!nQ){ toast('ยังไม่มีข้อสอบ — กด "สร้างแบบทดสอบ" ก่อน'); return; } p.test={...T,[k+'Open']:!T[k+'Open']}; }
    await S.store.saveProject(p); renderProject(id,true);
  });
  if($('#editCm')){ const show=e=>{ $('#cmEdit').style.display=e?'':'none'; $('#cmView').style.display=e?'none':''; $('#editCm').style.display=e?'none':''; };
    $('#editCm').onclick=()=>show(true); $('#cmCancel').onclick=()=>show(false);
    $('#cmSave').onclick=async()=>{ p.commentsEdit=$('#cmTa').value.split('\n').map(x=>x.trim()).filter(Boolean).join('\n'); await S.store.saveProject(p); toast('บันทึกข้อเสนอแนะแล้ว'); renderProject(id,true); };
    $('#cmReset').onclick=async()=>{ if(!await ask('คืนข้อเสนอแนะเป็นข้อความที่ผู้ตอบเขียน (ไม่รวมคำตอบอย่าง 0 หรือ -) ?','คืนค่า')) return; p.commentsEdit=null; await S.store.saveProject(p); toast('คืนค่าแล้ว'); renderProject(id,true); }; }
  const setClose=async(v,msg)=>{ p.closeOverride=v; await S.store.saveProject(p); toast(msg); renderProject(id,true); };
  if($('#reopenP')) $('#reopenP').onclick=()=>{ const n=+$('#reopenDays').value||7; const t=new Date(); t.setHours(23,59,59,0); setClose(t.getTime()+n*86400000,`เปิดโครงการให้ผู้เรียนต่ออีก ${n} วันแล้ว`); };
  if($('#closeP')) $('#closeP').onclick=async()=>{ if(await ask('ปิดรับแบบทดสอบและแบบประเมินจากผู้เรียนทันที?','ปิดโครงการ')) setClose(Date.now()-1000,'ปิดโครงการแล้ว'); };
  if($('#autoP')) $('#autoP').onclick=()=>setClose(null,'กลับไปใช้การปิดอัตโนมัติแล้ว');
  if($('#delP')) $('#delP').onclick=async()=>{ if(await ask(`ลบ "${p.name}" รวมทั้งแบบทดสอบ แบบประเมิน และภาพทั้งหมด? ลบแล้วกู้คืนไม่ได้`,'ลบโครงการ')){ await S.store.deleteProject(id); toast('ลบแล้ว'); location.hash='home'; } };
  // ลบผู้เรียน: ถามต่อว่าจะลบข้อมูลของคนเดียวกันในอีกส่วนด้วยหรือไม่ (จับคู่จากชื่อ หรือรหัสนักศึกษา)
  const sameName=(a,b)=>nameKey(a)===nameKey(b);
  $$('.delr').forEach(b=>b.onclick=async()=>{
    const r=resps.find(x=>x.id===b.dataset.id); if(!r) return;
    if(!await ask(`ลบแบบประเมินความพึงพอใจของ ${r.name}?`,'ลบ')) return;
    await S.store.deleteResponse(id,r.id);
    const rel=trows.filter(t=>sameName(t.name,r.name));
    if(rel.length && await ask(`${r.name} มีผลแบบทดสอบก่อน/หลังเรียนอีก ${rel.length} รายการ ลบด้วยหรือไม่?`,'ลบด้วย'))
      for(const t of rel) await S.store.deleteTest(id,t.id);
    renderProject(id,true);
  });
  $$('.dell').forEach(b=>b.onclick=async()=>{
    const rel=trows.filter(t=>learnerKey(t)===b.dataset.k), name=b.dataset.n;
    if(!await ask(`ลบผลแบบทดสอบทั้งก่อนเรียนและหลังเรียนของ ${name} (${rel.length} รายการ)?`,'ลบ')) return;
    for(const t of rel) await S.store.deleteTest(id,t.id);
    const relS=resps.filter(x=>sameName(x.name,name)||rel.some(t=>sameName(t.name,x.name)));
    if(relS.length && await ask(`${name} มีแบบประเมินความพึงพอใจอีก ${relS.length} รายการ ลบด้วยหรือไม่?`,'ลบด้วย'))
      for(const x of relS) await S.store.deleteResponse(id,x.id);
    renderProject(id,true);
  });
  $$('.delt').forEach(b=>b.onclick=async()=>{ if(await ask('ลบผลการทดสอบรายการนี้?','ลบ')){ await S.store.deleteTest(id,b.dataset.id); renderProject(id,true); } });
  $('#phIn').onchange=async e=>{
    const files=[...e.target.files]; if(!files.length) return; toast('กำลังเพิ่มภาพ…');
    for(const f of files){ try{ const im=await compressImage(f, S.firebase?1200:900); await S.store.addPhoto(id,{...im,caption:''}); }catch(err){ toast(err.message); } }
    renderProject(id,true);
  };
  // ลากเพื่อสลับตำแหน่งภาพ แล้วบันทึกลำดับใหม่
  const saveOrder=async ids=>{ await Promise.all(ids.map((pid,i)=>S.store.updatePhoto(id,pid,{order:i}))); toast('บันทึกลำดับภาพแล้ว'); renderProject(id,true); };
  let dragId=null;
  $$('#phs figure').forEach(fg=>{
    fg.addEventListener('dragstart',e=>{ if(e.target.closest('input,button')){ e.preventDefault(); return; } dragId=fg.dataset.id; fg.classList.add('dragging'); e.dataTransfer.effectAllowed='move'; try{ e.dataTransfer.setData('text/plain',dragId); }catch(x){} });
    fg.addEventListener('dragend',()=>{ fg.classList.remove('dragging'); $$('#phs figure').forEach(f=>f.classList.remove('over')); });
    fg.addEventListener('dragover',e=>{ if(!dragId||dragId===fg.dataset.id) return; e.preventDefault(); e.dataTransfer.dropEffect='move'; fg.classList.add('over'); });
    fg.addEventListener('dragleave',()=>fg.classList.remove('over'));
    fg.addEventListener('drop',e=>{ e.preventDefault(); fg.classList.remove('over'); if(!dragId||dragId===fg.dataset.id) return;
      const ids=photos.map(p=>p.id); const from=ids.indexOf(dragId), to=ids.indexOf(fg.dataset.id);
      ids.splice(to,0,ids.splice(from,1)[0]); dragId=null; saveOrder(ids); });
    $$('.mvph',fg).forEach(b=>b.onclick=()=>{ const ids=photos.map(p=>p.id); const i=ids.indexOf(fg.dataset.id), j=i+(+b.dataset.d);
      if(j<0||j>=ids.length) return; [ids[i],ids[j]]=[ids[j],ids[i]]; saveOrder(ids); });
  });
  $$('#phs figure').forEach(fg=>{
    $('.cap',fg).onchange=e=>S.store.updatePhoto(id,fg.dataset.id,{caption:e.target.value.trim()}).then(()=>toast('บันทึกคำบรรยายแล้ว'));
    $('.delph',fg).onclick=async()=>{ if(await ask('ลบภาพนี้?','ลบ')){ await S.store.deletePhoto(id,fg.dataset.id); renderProject(id,true); } };
  });
  if(!ce){ // ไม่ใช่เจ้าของโครงการ → ดูได้อย่างเดียว
    $$('.delr,.delt,.delph,.mvph').forEach(b=>b.remove());
    $$('#phs .cap').forEach(i=>{ i.disabled=true; }); $$('#phs figure').forEach(f=>{ f.draggable=false; });
    $('#phIn')?.closest('label')?.remove(); }
}

/* ------------------------------------------------------------------ */
/* ตั้งค่าหน่วยงาน                                                     */
/* ------------------------------------------------------------------ */
async function renderSettings(){
  const s=S.settings;
  app.innerHTML=`<h1>ตั้งค่าหน่วยงาน</h1><p class="muted">ข้อมูลนี้ใช้บนหน้าปก คำนำ และส่วนลงนามของรายงาน</p>
    <form id="stf" class="card">
      <label>ชื่อหน่วยงาน</label><input type="text" name="org" value="${esc(s.org)}">
      <label>หน่วยงานต้นสังกัด</label><input type="text" name="parent" value="${esc(s.parent)}">
      <div class="grid g2"><div><label>ชื่อผู้อำนวยการ <span class="hint">(ผู้เห็นชอบรายงาน)</span></label><input type="text" name="director" value="${esc(s.director)}"></div>
      <div><label>ตำแหน่ง</label><input type="text" name="directorPos" value="${esc(s.directorPos)}"></div></div>
      <div class="row end" style="margin-top:16px"><button class="btn">บันทึก</button></div>
    </form>
    ${!S.firebase?`<div class="card"><h2>ข้อมูลโหมดทดลอง</h2><p class="muted">ลบข้อมูลทั้งหมดในเบราว์เซอร์เครื่องนี้ (รวมรายชื่อบุคลากร) แล้วเริ่มใหม่ด้วยโครงการตัวอย่าง</p><button class="btn ghost danger" id="rst">ล้างข้อมูลทดลอง</button></div>`:''}`;
  $('#stf').onsubmit=async e=>{ e.preventDefault(); const fd=new FormData(e.target); const ns={}; for(const [k,v] of fd.entries()) ns[k]=String(v).trim();
    await S.store.saveSettings(ns); S.settings={...DEFAULT_SETTINGS,...ns}; drawHeader(); toast('บันทึกแล้ว'); };
  if($('#rst')) $('#rst').onclick=async()=>{ if(await ask('ล้างข้อมูลทดลองทั้งหมด?','ล้างข้อมูล')){ S.store.reset(); await S.store.init(); S.user=null; S.settings=await S.store.getSettings(); drawHeader(); location.hash='setup'; route(); } };
}

/* ------------------------------------------------------------------ */
/* รายงานสรุปผล: สร้างโครงร่างครั้งเดียว ใช้ได้ทั้งพรีวิวและ Word       */
/* ------------------------------------------------------------------ */
function buildReport(p, st, ts, photos, resps, set){
  const B=[]; const add=(k,o={})=>B.push({k,...o});
  let tn=0; const cap=t=>add('cap',{text:`ตารางที่ ${++tn} ${t}`});
  const fy=p.fiscalYear||'';
  const t=num(p.targetQty); const tq=num(p.targetQualPct)||80;
  const textOr=(s,d='-')=>String(s||'').trim()||d;
  let sec=0; const H2=txt=>add('h2',{text:`${++sec}. ${txt}`});

  add('space',{n:1});
  add('logo',{});
  add('space',{n:2});
  add('title',{text:'รายงานผลการดำเนินโครงการ',size:26});
  add('title',{text:p.name||'',size:22});
  if(fy) add('title',{text:`ประจำปีงบประมาณ ${fy}`,size:20});
  add('space',{n:9});
  add('title',{text:set.org,size:20});
  if(set.parent) add('title',{text:set.parent,size:18});

  add('h1',{text:'คำนำ',pb:true});
  add('p',{text:`รายงานผลการดำเนิน${p.name} ฉบับนี้ จัดทำขึ้นเพื่อสรุปผลการดำเนินงานตามวัตถุประสงค์และเป้าหมายของโครงการ${p.startDate?' ซึ่งดำเนินการเมื่อ'+dateRange(p):''}${p.location?' ณ '+p.location:''} โดยนำเสนอหลักการและเหตุผล วิธีการดำเนินงาน ผลการดำเนินงาน${ts.has?' ผลการทดสอบความรู้ก่อนเรียนและหลังเรียน':''} ผลการประเมินความพึงพอใจของผู้เข้าร่วมโครงการ ตลอดจนปัญหาอุปสรรคและข้อเสนอแนะ`});
  add('p',{text:`${set.org} หวังเป็นอย่างยิ่งว่ารายงานฉบับนี้จะเป็นประโยชน์ต่อการวางแผนและพัฒนาการจัดกิจกรรมในครั้งต่อไป`});
  add('sign',{lines:[set.org, monthYearTH()]});

  add('h1',{text:'สารบัญ',pb:true});
  add('ol',{items:['คำนำ','บทที่ 1 บทนำ','บทที่ 2 วิธีการดำเนินงาน','บทที่ 3 ผลการดำเนินงาน','บทที่ 4 สรุปผล ปัญหาอุปสรรค และข้อเสนอแนะ','ภาคผนวก'],plain:true});

  add('h1',{text:'บทที่ 1\nบทนำ',pb:true}); sec=0;
  H2('หลักการและเหตุผล'); lines(p.rationale).forEach(l=>add('p',{text:l})); if(!lines(p.rationale).length) add('p',{text:'-'});
  H2('วัตถุประสงค์'); add('ol',{items:lines(p.objectives).length?lines(p.objectives):['-'],prefix:'2.'});
  H2('เป้าหมาย');
  add('li',{text:`3.1 เชิงปริมาณ: ${textOr(p.targetGroup,'กลุ่มเป้าหมาย')} จำนวน ${t||'-'} คน`});
  add('li',{text:`3.2 เชิงคุณภาพ: ${textOr(p.targetQual)}`});
  H2('ระยะเวลาดำเนินการ'); add('p',{text:textOr(dateRange(p))});
  H2('สถานที่ดำเนินการ'); add('p',{text:textOr(p.location)});
  H2('งบประมาณ'); add('p',{text:`${textOr(p.budgetSource,'งบประมาณ')} จำนวน ${money(p.budgetPlanned)} บาท ${bahtParen(p.budgetPlanned)}`});
  H2('ผู้รับผิดชอบโครงการ'); add('p',{text:[p.responsible,p.responsiblePos].filter(Boolean).join(' ตำแหน่ง ')||'-'});

  add('h1',{text:'บทที่ 2\nวิธีการดำเนินงาน',pb:true}); sec=0;
  H2('ขั้นตอนการดำเนินงาน'); add('ol',{items:lines(p.method).length?lines(p.method):['-'],prefix:'1.'});
  H2('เครื่องมือที่ใช้ในการประเมิน');
  if(ts.has) add('li',{text:`2.1 แบบทดสอบวัดความรู้ก่อนเรียนและหลังเรียน แบบเลือกตอบ จำนวน ${ts.N} ข้อ (ข้อละ 1 คะแนน) เกณฑ์ผ่านร้อยละ ${ts.cut}`});
  add(ts.has?'li':'p',{text:`${ts.has?'2.2 ':''}แบบประเมินความพึงพอใจของผู้เข้าร่วมโครงการ แบ่งออกเป็น 3 ตอน ได้แก่ ตอนที่ 1 ข้อมูลทั่วไปของผู้ตอบแบบประเมิน ตอนที่ 2 ความพึงพอใจต่อการดำเนินโครงการ เป็นแบบมาตราส่วนประมาณค่า 5 ระดับ และตอนที่ 3 ข้อเสนอแนะเพิ่มเติม`});
  H2('การวิเคราะห์ข้อมูล');
  add('p',{text:'วิเคราะห์ข้อมูลด้วยค่าร้อยละ ค่าเฉลี่ย (x̄) และส่วนเบี่ยงเบนมาตรฐาน (S.D.)'+(ts.has?' เปรียบเทียบคะแนนก่อนเรียนและหลังเรียนด้วยผลต่างของคะแนนเฉลี่ย':'')+' โดยร้อยละของความพึงพอใจคำนวณจากค่าเฉลี่ยเทียบกับคะแนนเต็ม 5 (ค่าเฉลี่ย × 20) และใช้เกณฑ์การแปลความหมายค่าเฉลี่ย ดังนี้'});
  add('table',{head:['ค่าเฉลี่ย','ระดับความพึงพอใจ'],widths:[50,50],align:['c','c'],
    rows:[['4.51 – 5.00','มากที่สุด'],['3.51 – 4.50','มาก'],['2.51 – 3.50','ปานกลาง'],['1.51 – 2.50','น้อย'],['1.00 – 1.50','น้อยที่สุด']]});

  add('h1',{text:'บทที่ 3\nผลการดำเนินงาน',pb:true}); sec=0;
  H2('ผลการดำเนินงานเชิงปริมาณ');
  cap('ผลการดำเนินงานเชิงปริมาณ');
  add('table',{head:['เป้าหมาย (คน)','ดำเนินการจริง (คน)','ร้อยละ','ผลการประเมิน'],widths:[25,25,20,30],align:['c','c','c','c'],
    rows:[[t||'-',st.actual,t?f2(pct(st.actual,t)):'-',t?(st.actual>=t?'บรรลุเป้าหมาย':'ไม่บรรลุเป้าหมาย'):'-']]});
  H2('ผลการดำเนินงานเชิงคุณภาพ');
  lines(p.results).forEach(l=>add('p',{text:l}));
  if(st.n) add('p',{text:`ผู้เข้าร่วมโครงการร้อยละ ${f2(st.pctGood)} มีความพึงพอใจในระดับมากขึ้นไป ${st.pctGood>=tq?'บรรลุ':'ไม่บรรลุ'}เป้าหมายเชิงคุณภาพที่กำหนดไว้ร้อยละ ${tq}`});
  else if(!lines(p.results).length) add('p',{text:'-'});
  if(ts.has){
    H2('ผลการทดสอบความรู้ก่อนเรียนและหลังเรียน');
    cap(`ผลการทดสอบความรู้ก่อนเรียนและหลังเรียน (คะแนนเต็ม ${ts.N} คะแนน)`);
    const rows=[];
    if(ts.pre.length) rows.push(['ก่อนเรียน',ts.pre.length,f2(ts.preS.mean),f2(ts.preS.sd),f2(ts.preS.pm),`${ts.preS.pass} (${f2(ts.preS.passP)})`]);
    if(ts.post.length) rows.push(['หลังเรียน',ts.post.length,f2(ts.postS.mean),f2(ts.postS.sd),f2(ts.postS.pm),`${ts.postS.pass} (${f2(ts.postS.passP)})`]);
    add('table',{head:['การทดสอบ','จำนวน (คน)','x̄','S.D.','ร้อยละ','ผ่านเกณฑ์ คน (ร้อยละ)'],widths:[20,14,12,12,14,28],align:['l','c','c','c','c','c'],rows});
    add('p',{text:`จากตารางที่ ${tn} `+testText(ts).replace(/^ผลการทดสอบความรู้ \(คะแนนเต็ม \d+ คะแนน\) พบว่า /,'พบว่า ')});
    if(ts.learners.length){
      cap('คะแนนการทดสอบก่อนเรียนและหลังเรียนรายบุคคล');
      add('table',{head:['ที่','รหัส','ชื่อ-สกุล','ก่อน','หลัง','ผลต่าง','ผล'],widths:[8,20,35,9,9,9,10],align:['c','c','l','c','c','c','c'],
        rows:ts.learners.map((l,i)=>{ const d=l.pre!=null&&l.post!=null?l.post-l.pre:null;
          return [i+1,l.sid||'-',l.name,l.pre??'-',l.post??'-',d==null?'-':(d>0?'+':'')+d,l.post==null?'-':(pct(l.post,ts.N)>=ts.cut?'ผ่าน':'ไม่ผ่าน')]; })});
    }
  }
  H2('ผลการประเมินความพึงพอใจ');
  if(st.n){
    add('p',{text:`ผู้ตอบแบบประเมินทั้งหมด ${st.n} คน วิเคราะห์ผลได้ดังนี้`});
    add('h3',{text:'ตอนที่ 1 ข้อมูลทั่วไปของผู้ตอบแบบประเมิน'});
    for(const [nm,arr] of (p.ptype==='staff'?[['เพศ',st.gender],['อายุ',st.age],['ตำแหน่ง',st.level]]:[['เพศ',st.gender],['อายุ',st.age],['ระดับชั้น',st.level],['ห้องเรียน',st.room]])){
      cap(`จำนวนและร้อยละของผู้ตอบแบบประเมิน จำแนกตาม${nm}`);
      add('table',{head:[nm,'จำนวน (คน)','ร้อยละ'],widths:nm==='ห้องเรียน'?[64,18,18]:[50,25,25],align:['l','c','c'],
        rows:[...arr.map(r=>[r.label,r.n,f2(r.pct)]),['รวม',st.n,'100.00']],bold:[arr.length]});
      const top=[...arr].sort((a,b)=>b.n-a.n)[0];
      if(top) add('p',{text:`จากตารางที่ ${tn} ผู้ตอบแบบประเมินส่วนใหญ่${({'เพศ':'เป็นเพศ','อายุ':'มีอายุ ','ตำแหน่ง':'ดำรงตำแหน่ง','ระดับชั้น':'เรียนระดับ','ห้องเรียน':'เรียนอยู่ที่ '})[nm]}${top.label} จำนวน ${top.n} คน คิดเป็นร้อยละ ${f2(top.pct)}`});
    }
    add('h3',{text:'ตอนที่ 2 ความพึงพอใจของผู้เข้าร่วมโครงการ'});
    cap('ค่าเฉลี่ยและส่วนเบี่ยงเบนมาตรฐานของความพึงพอใจของผู้เข้าร่วมโครงการ');
    let k=0; const bold=[]; const rows=[];
    st.rows.forEach(r=>{ if(r.t==='h'){ bold.push(rows.length); rows.push([r.text,r.n?f2(r.mean):'-',r.n?f2(r.sd):'-',r.n?f2(r.mean*20):'-',r.n?r.lvl:'-']); }
      else rows.push([`${++k}. ${r.text}`,f2(r.mean),f2(r.sd),f2(r.mean*20),r.lvl]); });
    bold.push(rows.length); rows.push(['ภาพรวม',f2(st.overall.mean),f2(st.overall.sd),f2(st.overall.mean*20),st.overall.lvl]);
    add('table',{head:['รายการประเมิน','x̄','S.D.','ร้อยละ','ระดับ'],widths:[50,11,11,12,16],align:['l','c','c','c','c'],rows,bold});
    add('p',{text:`จากตารางที่ ${tn} พบว่า ` + satisfactionText(p,st)});
    add('h3',{text:'ตอนที่ 3 ข้อเสนอแนะจากผู้ตอบแบบประเมิน'});
    if(st.comments.length) add('ol',{items:st.comments,prefix:''}); else add('p',{text:'- ไม่มี -'});
  }else add('p',{text:'ยังไม่มีข้อมูลการประเมินความพึงพอใจ'});

  add('h1',{text:'บทที่ 4\nสรุปผล ปัญหาอุปสรรค และข้อเสนอแนะ',pb:true}); sec=0;
  H2('สรุปผลการดำเนินงาน'); add('p',{text:autoSummary(p,st,ts)});
  H2('การใช้งบประมาณ');
  add('p',{text:`ได้รับงบประมาณ ${money(p.budgetPlanned)} บาท ใช้จ่ายจริง ${money(p.budgetSpent)} บาท ${bahtParen(p.budgetSpent)} คิดเป็นร้อยละ ${f2(pct(num(p.budgetSpent),num(p.budgetPlanned)))} ของงบประมาณที่ได้รับ${num(p.budgetPlanned)-num(p.budgetSpent)>0?` คงเหลือ ${money(num(p.budgetPlanned)-num(p.budgetSpent))} บาท`:''}`});
  H2('ปัญหาและอุปสรรค'); add('ol',{items:lines(p.problems).length?lines(p.problems):['-'],prefix:'3.'});
  // หัวข้อข้อเสนอแนะ + รายการ จะอยู่หน้าเดียวกับส่วนลงนามเสมอ (หน้าลงนามจึงไม่ว่างเปล่า)
  add('h2',{text:`${++sec}. ข้อเสนอแนะ`,keep:true}); add('ol',{items:lines(p.suggestions).length?lines(p.suggestions):['-'],prefix:'4.',keep:true});
  // ผู้รายงานและผู้เห็นชอบอยู่ในบล็อกเดียว จึงไม่ถูกแยกไปคนละหน้า
  add('sign',{lines:['','','ลงชื่อ .............................. ผู้รายงาน',`(${p.responsible||'..............................'})`,p.responsiblePos||'','','','',
    'ลงชื่อ .............................. ผู้เห็นชอบ',`(${set.director||'..............................'})`,set.directorPos||'']});

  add('h1',{text:'ภาคผนวก',pb:true});
  if(photos.length){ add('h2',{text:'ภาพประกอบการดำเนินโครงการ'}); add('imgs',{items:photos}); }
  // ไม่ใส่รายชื่อผู้ตอบแบบประเมินความพึงพอใจในรายงาน (รักษาความลับของผู้ประเมิน) — ครู/แอดมินดูได้ในหน้าเว็บ
  if(ts.has && ts.items.length){
    add('h2',{text:'ร้อยละของผู้ตอบถูกในแบบทดสอบรายข้อ',pb:photos.length>0});
    add('table',{head:['ข้อ','คำถาม','ก่อนเรียน','หลังเรียน'],widths:[8,60,16,16],align:['c','l','c','c'],
      rows:ts.items.map((it,i)=>[i+1,it.q,f2(it.pre),f2(it.post)])});
  }
  if(!photos.length && !ts.has) add('p',{text:'-'});
  return B;
}

const olLabel=(pre,i)=>pre?`${pre}${i+1}`:`${i+1}.`;
function reportToHTML(B){ return B.map(blockHTML).join('\n'); }
function blockHTML(b){
  const o=[];
  {
    switch(b.k){
      case 'space': o.push(`<div style="height:${b.n*1.4}em"></div>`); break;
      case 'logo': o.push(`<div style="text-align:center"><img src="logo.png" alt="" style="width:150px;height:150px"></div>`); break;
      case 'title': o.push(`<div class="rp-title" style="font-size:${b.size}px">${esc(b.text)}</div>`); break;
      case 'h1': if(b.pb) o.push('<div class="rp-pb"></div>'); o.push(`<div class="rp-h1">${esc(b.text).replace(/\n/g,'<br>')}</div>`); break;
      case 'h2': if(b.pb) o.push('<div class="rp-pb"></div>'); o.push(`<div class="rp-h2">${esc(b.text)}</div>`); break;
      case 'h3': o.push(`<div class="rp-h2" style="padding-left:1.5em">${esc(b.text)}</div>`); break;
      case 'cap': o.push(`<div class="rp-cap">${esc(b.text)}</div>`); break;
      case 'p': o.push(`<p class="rp-p">${esc(keepTH(b.text))}</p>`); break;
      case 'li': o.push(`<p class="rp-li">${esc(keepTH(b.text))}</p>`); break;
      case 'ol': b.items.forEach((t,i)=>o.push(`<p class="rp-li">${b.plain?'':esc(olLabel(b.prefix,i)+' ')}${esc(t)}</p>`)); break;
      case 'table': o.push(`<table>${b.widths?`<colgroup>${b.widths.map(w=>`<col style="width:${w}%">`).join('')}</colgroup>`:''}<thead><tr>${b.head.map(h=>`<th>${esc(h)}</th>`).join('')}</tr></thead><tbody>${b.rows.map((r,ri)=>`<tr class="${(b.bold||[]).includes(ri)?'b':''}">${r.map((c,ci)=>`<td style="text-align:${({l:'left',c:'center',r:'right'})[b.align?.[ci]||'l']}">${esc(c)}</td>`).join('')}</tr>`).join('')}</tbody></table>`); break;
      case 'imgs': o.push(`<div class="rp-imgs">${b.items.map(ph=>`<figure><img src="${ph.data}" alt="">${ph.caption?`<figcaption>${esc(ph.caption)}</figcaption>`:''}</figure>`).join('')}</div>`); break;
      case 'sign': o.push(`<div class="rp-sign">${b.lines.map(l=>`<div>${esc(l)||'&nbsp;'}</div>`).join('')}</div>`); break;
      case 'raw': o.push(b.html); break;
    }
  }
  return o.join('\n');
}

/* ------------------------------------------------------------------ */
/* สร้าง PDF: จัดหน้า A4 เอง (ขอบซ้าย 3 ซม. ขวา/บน/ล่าง 2.5 ซม.)        */
/* ไม่มีหัว/ท้ายกระดาษของเบราว์เซอร์ ไม่มีวันที่พิมพ์ ไม่มีชื่อระบบ        */
/* ------------------------------------------------------------------ */
const JSPDF_URL='https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js';
const H2C_URL='https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js';
const CM=37.795; // px ต่อ 1 ซม. (96 dpi)
function paginate(B, opt={}){
  const land=!!opt.landscape;
  const W=land?1123:794, H=land?794:1123, ML=3*CM, MR=2.5*CM, MT=2.5*CM, MB=2.5*CM;
  const host=document.createElement('div'); host.className='pdfhost'; document.body.appendChild(host);
  const pages=[]; let cur=null;
  const newPage=()=>{ const pg=document.createElement('div'); pg.className='pg paper'; pg.style.cssText=`width:${W}px;height:${H}px;padding:${MT}px ${MR}px ${MB}px ${ML}px`;
    const c=document.createElement('div'); c.className='pgc'; c.style.height=(H-MT-MB)+'px'; pg.appendChild(c); host.appendChild(pg); pages.push(pg); cur=c; return c; };
  const over=()=>cur.scrollHeight>cur.clientHeight+1;
  const keepWithNext=el=>el && /rp-h1|rp-h2|rp-cap/.test(el.className||'');
  const toEl=html=>{ const t=document.createElement('div'); t.innerHTML=html; return [...t.children]; };
  newPage();
  // แตกรูปเป็นแถวละ 2 รูป
  const blocks=[]; B.forEach(b=>{ if(b.k==='imgs'){ for(let i=0;i<b.items.length;i+=2) blocks.push({k:'imgs',items:b.items.slice(i,i+2)}); } else blocks.push(b); });
  for(const b of blocks){
    if(b.pb && cur.children.length) newPage();
    const els=toEl(blockHTML({...b,pb:false}).replace('<div class="rp-pb"></div>',''));
    if(b.keep) els.forEach(e=>e.dataset.keep='1');
    for(const el of els){
      if(el.tagName==='TABLE'){
        const head=el.tHead, cg=el.querySelector('colgroup'), rows=[...el.tBodies[0].rows];
        let tb=null;
        const startTable=()=>{ const t=document.createElement('table'); if(cg) t.appendChild(cg.cloneNode(true)); t.appendChild(head.cloneNode(true)); tb=document.createElement('tbody'); t.appendChild(tb); cur.appendChild(t); return t; };
        let t=startTable();
        for(const r of rows){ tb.appendChild(r); if(over()){ tb.removeChild(r);
          if(!tb.rows.length){ cur.removeChild(t); const prev=cur.lastElementChild; newPage(); if(keepWithNext(prev)) cur.appendChild(prev); }
          else newPage();
          t=startTable(); tb.appendChild(r); } }
        continue;
      }
      cur.appendChild(el);
      if(typeof wrJustify==='function' && el.matches?.('.rp-p,.rp-li')) wrJustify(el); // กระจายบรรทัดให้ชิดกั้นหลัง
      if(over()){ cur.removeChild(el);
        // ย้ายเนื้อหาที่ต้องอยู่คู่กัน (หัวข้อ หรือส่วนที่ทำเครื่องหมาย keep) ไปหน้าใหม่ด้วย
        const carry=[]; let prev=cur.lastElementChild;
        if(/rp-sign/.test(el.className)) while(prev && prev.dataset.keep){ carry.unshift(prev); prev=prev.previousElementSibling; }
        else if(keepWithNext(prev)) carry.push(prev);
        newPage(); carry.forEach(c=>cur.appendChild(c)); cur.appendChild(el); }
    }
  }
  // เลขหน้า มุมขวาบน (ไม่ใส่หน้าปก)
  if(opt.pageNumbers!==false && pages.length>1) pages.forEach((pg,i)=>{ if(i===0 && opt.cover) return; const n=document.createElement('div'); n.className='pgno'; n.style.cssText=`top:${1.3*CM}px;right:${MR}px`; n.textContent=String(i+1); pg.appendChild(n); });
  return {host,pages,W,H,land};
}
async function buildPdf(B, opt={}, onProgress=()=>{}){
  if(!window.html2canvas) await loadScript(H2C_URL);
  if(!window.jspdf) await loadScript(JSPDF_URL);
  try{ await document.fonts.ready; }catch(e){}
  const {host,pages,land}=paginate(B,opt);
  await Promise.all([...host.querySelectorAll('img')].map(i=>i.decode?i.decode().catch(()=>{}):null));
  const pdf=new window.jspdf.jsPDF({unit:'mm',format:'a4',orientation:land?'landscape':'portrait',compress:true});
  const imgs=[];
  for(let i=0;i<pages.length;i++){
    onProgress(i+1,pages.length);
    const cv=await html2canvas(pages[i],{scale:2,backgroundColor:'#ffffff',useCORS:true,logging:false});
    const url=cv.toDataURL('image/jpeg',0.9); imgs.push(url);
    if(i) pdf.addPage('a4',land?'landscape':'portrait');
    pdf.addImage(url,'JPEG',0,0,land?297:210,land?210:297,undefined,'FAST');
  }
  host.remove();
  return {blob:pdf.output('blob'), imgs};
}
function printPdfBlob(blob){
  const url=URL.createObjectURL(blob);
  const f=document.createElement('iframe'); f.style.cssText='position:fixed;right:0;bottom:0;width:1px;height:1px;border:0;opacity:0';
  f.src=url; document.body.appendChild(f);
  f.onload=()=>{ setTimeout(()=>{ try{ f.contentWindow.focus(); f.contentWindow.print(); }catch(e){ try{ window.open(url,'_blank'); }catch(x){ toast('สั่งพิมพ์ไม่ได้ในหน้านี้ — กรุณาดาวน์โหลด PDF แล้วพิมพ์'); } } },300); };
  setTimeout(()=>{ f.remove(); URL.revokeObjectURL(url); },120000);
}
/* หน้าดูตัวอย่าง PDF พร้อมปุ่มพิมพ์และดาวน์โหลด */
async function renderPdfView({back, backText, B, opt, fname, extraBtn=''}){
  app.innerHTML=`<div class="row noprint" style="margin-bottom:14px"><a href="${back}" class="backbtn">← ${esc(backText)}</a><span class="spacer"></span>
      <button class="btn" id="prtPdf" disabled>🖨 พิมพ์</button><button class="btn" id="dlPdf" disabled>⬇ ดาวน์โหลด PDF</button>${extraBtn}</div>
    <div class="pdfview" id="pv"><div class="empty" id="pvMsg">กำลังสร้าง PDF…</div></div>`;
  let res;
  try{ res=await buildPdf(B,opt,(i,n)=>{ const m=$('#pvMsg'); if(m) m.textContent=`กำลังสร้าง PDF… หน้า ${i} / ${n}`; }); }
  catch(e){ console.error(e); $('#pv').innerHTML=`<div class="card"><p class="err">สร้าง PDF ไม่สำเร็จ: ${esc(e.message)}</p></div>`; return null; }
  $('#pv').innerHTML=`<div class="muted small" style="text-align:center;margin-bottom:8px">ตัวอย่าง PDF ${res.imgs.length} หน้า · A4 ขอบซ้าย 3 ซม. ขวา บน ล่าง 2.5 ซม.</div>`+
    res.imgs.map((u,i)=>`<img class="pvpage ${opt?.landscape?'land':''}" src="${u}" alt="หน้า ${i+1}">`).join('');
  $('#prtPdf').disabled=false; $('#dlPdf').disabled=false;
  $('#prtPdf').onclick=()=>printPdfBlob(res.blob);
  $('#dlPdf').onclick=()=>download(res.blob, fname+'.pdf');
  return res;
}

async function reportToDocx(B, filename){
  if(!window.docx) await loadScript(DOCX_URL);
  const D=window.docx, F='TH Sarabun New';
  const R=(text,o={})=>new D.TextRun({text:String(text??''),bold:o.bold,size:o.size||32,font:F});
  const AL={l:D.AlignmentType.LEFT,c:D.AlignmentType.CENTER,r:D.AlignmentType.RIGHT};
  const P=(runs,o={})=>new D.Paragraph({children:runs,alignment:o.align,pageBreakBefore:o.pb,keepNext:o.keepNext,keepLines:o.keepNext,
    indent:o.first?{firstLine:720}:(o.left?{left:o.left}:undefined),spacing:{before:o.before||0,after:o.after||0,line:o.line}});
  const none={style:D.BorderStyle.NONE,size:0,color:'FFFFFF'};
  const thin={style:D.BorderStyle.SINGLE,size:4,color:'666666'};
  const out=[]; const CW=11906-1701-1417;
  for(const b of B){
    switch(b.k){
      case 'space': for(let i=0;i<b.n;i++) out.push(P([R('')])); break;
      case 'logo': try{ const buf=new Uint8Array(await (await fetch('logo.png')).arrayBuffer());
        out.push(P([new D.ImageRun({data:buf,transformation:{width:150,height:150}})],{align:D.AlignmentType.CENTER})); }catch(e){} break;
      case 'title': out.push(P([R(b.text,{bold:true,size:b.size*2})],{align:D.AlignmentType.CENTER,after:80})); break;
      case 'h1': out.push(new D.Paragraph({alignment:D.AlignmentType.CENTER,pageBreakBefore:!!b.pb,spacing:{after:240},
        children:b.text.split('\n').map((l,i)=>new D.TextRun({text:l,bold:true,size:40,font:F,break:i?1:0}))})); break;
      case 'h2': out.push(P([R(b.text,{bold:true})],{before:160,pb:b.pb,keepNext:!!b.keep})); break;
      case 'h3': out.push(P([R(b.text,{bold:true})],{before:120,left:360})); break;
      case 'cap': out.push(P([R(b.text,{bold:true})],{before:120,after:40})); break;
      case 'p': out.push(new D.Paragraph({children:[R(keepTH(b.text))],alignment:D.AlignmentType.THAI_DISTRIBUTE||D.AlignmentType.JUSTIFIED,indent:{firstLine:720}})); break;
      case 'li': out.push(P([R(keepTH(b.text))],{left:720})); break;
      case 'ol': b.items.forEach((t,i)=>out.push(P([R(b.plain?t:`${olLabel(b.prefix,i)} ${t}`)],{left:720,keepNext:!!b.keep}))); break;
      case 'table': {
        const cw=b.widths.map(w=>Math.round(CW*w/100));
        const mk=(cells,isHead,isBold)=>new D.TableRow({tableHeader:isHead,cantSplit:true,children:cells.map((c,ci)=>new D.TableCell({
          width:{size:cw[ci],type:D.WidthType.DXA},
          shading:isHead?{fill:'E7EFEC',type:D.ShadingType.CLEAR,color:'auto'}:undefined,
          borders:{top:thin,bottom:thin,left:thin,right:thin},
          margins:{left:80,right:80},
          children:[P([R(c,{bold:isHead||isBold,size:30})],{align:isHead?D.AlignmentType.CENTER:AL[b.align?.[ci]||'l']})]}))});
        out.push(new D.Table({width:{size:CW,type:D.WidthType.DXA},columnWidths:cw,
          rows:[mk(b.head,true,false), ...b.rows.map((r,ri)=>mk(r,false,(b.bold||[]).includes(ri)))]}));
        out.push(P([R('')]));
        break; }
      case 'imgs': {
        const W=290; const cells=b.items.map(ph=>{
          const bin=atob(ph.data.split(',')[1]); const u=new Uint8Array(bin.length); for(let i=0;i<bin.length;i++) u[i]=bin.charCodeAt(i);
          const h=Math.round(W*(ph.h||3)/(ph.w||4));
          return new D.TableCell({width:{size:CW/2,type:D.WidthType.DXA},borders:{top:none,bottom:none,left:none,right:none},
            children:[P([new D.ImageRun({data:u,transformation:{width:W,height:h}})],{align:D.AlignmentType.CENTER,before:80}),
                      P([R(ph.caption||'',{size:28})],{align:D.AlignmentType.CENTER,after:120})]});
        });
        if(cells.length%2) cells.push(new D.TableCell({width:{size:CW/2,type:D.WidthType.DXA},borders:{top:none,bottom:none,left:none,right:none},children:[P([R('')])]}));
        const rows=[]; for(let i=0;i<cells.length;i+=2) rows.push(new D.TableRow({cantSplit:true,children:[cells[i],cells[i+1]]}));
        out.push(new D.Table({width:{size:CW,type:D.WidthType.DXA},columnWidths:[CW/2,CW/2],rows,
          borders:{top:none,bottom:none,left:none,right:none,insideHorizontal:none,insideVertical:none}}));
        break; }
      case 'sign': out.push(P([R('')],{keepNext:true})); b.lines.forEach((l,i)=>out.push(P([R(l)],{align:D.AlignmentType.CENTER,left:2000,keepNext:i<b.lines.length-1}))); break;
    }
  }
  const doc=new D.Document({
    creator:S.settings.org, title:filename,
    styles:{default:{document:{run:{font:F,size:32}}}},
    sections:[{
      properties:{titlePage:true,page:{size:{width:11906,height:16838},margin:{top:1417,bottom:1417,left:1701,right:1417,header:700}}},
      headers:{default:new D.Header({children:[new D.Paragraph({alignment:D.AlignmentType.RIGHT,children:[new D.TextRun({children:[D.PageNumber.CURRENT],font:F,size:32})]})]}),
               first:new D.Header({children:[P([])]})},
      children:out }]
  });
  const blob=await D.Packer.toBlob(doc);
  await download(blob, filename+'.docx');
}

async function renderReport(id){
  app.innerHTML='<div class="empty">กำลังสร้างรายงาน…</div>';
  const p=await S.store.getProject(id); if(!p) throw new Error('ไม่พบโครงการนี้');
  const [resps,photos,trows,classes]=await Promise.all([S.store.listResponses(id),S.store.listPhotos(id),S.store.listTests(id),S.store.getClasses().catch(()=>DEFAULT_CLASSES)]);
  canonRooms(resps,classes); canonRooms(trows,classes);
  const st=computeStats(p,resps), ts=testStats(p,trows);
  const B=buildReport(p,st,ts,photos,resps,S.settings);
  const fname=('รายงานผล_'+(p.name||'โครงการ')).replace(/[\\/:*?"<>|]/g,'').slice(0,80);
  await renderPdfView({back:'#p-'+id, backText:'กลับไปหน้าโครงการ', B, opt:{cover:true}, fname,
    extraBtn:'<button class="btn ghost" id="dlW">⬇ Word (.docx)</button>'});
  if(!$('#dlW')) return;
  $('#dlW').onclick=async e=>{ e.target.disabled=true; e.target.textContent='กำลังสร้างไฟล์…';
    try{ await reportToDocx(B,fname); }catch(err){ console.error(err); toast('สร้างไฟล์ไม่สำเร็จ: '+err.message); }
    e.target.disabled=false; e.target.textContent='⬇ Word (.docx)'; };
}

boot();

// ความสูงแถบเมนูด้านบน (ใช้ตรึงหัวตาราง) — จอกว้างเมนูอยู่ด้านซ้าย จึงเป็น 0
function setMbh(){ const mb=document.querySelector('.menubar'); const side=mb && getComputedStyle(mb).position==='fixed'; document.documentElement.style.setProperty('--mbh',(mb&&!side?mb.offsetHeight:0)+'px'); }
window.addEventListener('resize',setMbh);
