/* ================================================================== */
/*  เมนู "สรุปผลการดำเนินงานประจำปี" (รายงานผลการดำเนินงาน)             */
/*  ปก · คำนำ · สารบัญ                                                  */
/*  บทที่ 1, 2 = ข้อมูลเดียวกับเล่มแผนปฏิบัติการ (plan-data.js)         */
/*  บทที่ 3 = โครงการที่เขียน + ผลสรุปจากระบบสรุปผล (ผู้เข้าร่วม/ความพึงพอใจ/ภาพ) */
/*  ใช้ตัวจัดหน้า/สร้าง PDF/Word ร่วมกับเล่มแผน (plan.js)                */
/* ================================================================== */
const AR_DOTS='..........';
function arDefaultPreface(fy, org){
  return [`รายงานผลการดำเนินงาน ประจำปีงบประมาณ พ.ศ. ${fy} ของ${org} จัดทำขึ้นเพื่อสรุปผลการดำเนินงานโครงการและกิจกรรมตามแผนปฏิบัติการประจำปีงบประมาณ พ.ศ. ${fy} ระหว่างวันที่ 1 ตุลาคม ${Number(fy)-1} ถึงวันที่ 30 กันยายน ${fy} ให้สอดคล้องกับพระราชบัญญัติส่งเสริมการเรียนรู้ พ.ศ. 2566 นโยบายและจุดเน้นการดำเนินงานของกรมส่งเสริมการเรียนรู้ แผนส่งเสริมการเรียนรู้ของจังหวัดเชียงราย และมาตรฐานการศึกษา`,
    `เนื้อหาของรายงานประกอบด้วย ข้อมูลพื้นฐานของสถานศึกษา ทิศทางการดำเนินงานของสถานศึกษา และผลการดำเนินงานโครงการตามแผนปฏิบัติการ จำแนกตามรูปแบบการเรียนรู้ ได้แก่ การเรียนรู้ตลอดชีวิต การเรียนรู้เพื่อการพัฒนาตนเอง การเรียนรู้เพื่อคุณวุฒิตามระดับ และการพัฒนาบุคลากร พร้อมผลการประเมินความพึงพอใจของผู้เข้าร่วมกิจกรรมและภาพการจัดกิจกรรม`,
    `${org} หวังเป็นอย่างยิ่งว่า รายงานผลการดำเนินงานฉบับนี้จะเป็นประโยชน์ต่อผู้บริหาร ครู บุคลากร และผู้ที่เกี่ยวข้อง ในการนำผลการดำเนินงานไปใช้ปรับปรุงและพัฒนาการจัดการเรียนรู้ในปีงบประมาณต่อไป ขอขอบคุณผู้มีส่วนเกี่ยวข้องทุกท่านที่ให้ความร่วมมือในการดำเนินงานและจัดทำรายงานฉบับนี้มา ณ โอกาสนี้`].join('\n');
}
function arLoadOpts(fy){ const set=S.settings||{}; let o={}; try{ o=JSON.parse(localStorage.getItem('psum-arep-'+fy)||'{}'); }catch(e){}
  return { preface:o.preface??arDefaultPreface(fy,set.org||'ศูนย์ส่งเสริมการเรียนรู้ระดับอำเภอเทิง'), photos:o.photos??4 }; }
function arSaveOpts(fy,o){ try{ localStorage.setItem('psum-arep-'+fy, JSON.stringify(o)); }catch(e){} }

/* รวบรวมรายการของปีงบประมาณ: โครงการที่เขียน (เชื่อมกับผลสรุป ถ้ามี) + โครงการในระบบสรุปผลที่ยังไม่ได้เขียน */
async function arCollect(fy, onProgress=()=>{}){
  const [props, projs]=await Promise.all([S.store.listProposals().catch(()=>[]), S.store.listProjects().catch(()=>[])]);
  const pmap=new Map(projs.map(p=>[p.id,p]));
  const used=new Set(); const items=[];
  props.filter(P=>String(P.fy)===String(fy)).forEach(P=>{ const pr=P.projectId?pmap.get(P.projectId):null; if(pr) used.add(pr.id); items.push({P:{...wrBlank(),...P}, pr, type:apType(P)}); });
  projs.filter(p=>String(p.fiscalYear)===String(fy) && !used.has(p.id) && !(p.proposalId && props.some(x=>x.id===p.proposalId))).forEach(pr=>{
    items.push({P:null, pr, type:projPtype(pr)}); });
  let done=0; const q=items.filter(it=>it.pr);
  const worker=async()=>{ while(q.length){ const it=q.shift();
    try{ const [resps,trows,photos]=await Promise.all([S.store.listResponses(it.pr.id),S.store.listTests(it.pr.id),S.store.listPhotos(it.pr.id)]);
      it.st=computeStats(it.pr,resps); it.ts=testStats(it.pr,trows,[]); it.photos=photos; }catch(e){ console.warn(e); }
    onProgress(++done, items.filter(x=>x.pr).length); } };
  await Promise.all(Array.from({length:Math.min(6,q.length)},worker));
  const key=it=>(it.P?.start||it.pr?.startDate||'9');
  const g=Object.fromEntries(AP_TYPES.map(([id])=>[id,[]]));
  items.sort((a,b)=>key(a).localeCompare(key(b))).forEach(it=>g[AP_TYPES.some(t=>t[0]===it.type)?it.type:'quality'].push(it));
  return g;
}
/* โหลดขนาดภาพไว้ก่อน (ใช้กับไฟล์ Word) */
async function arPrepPhotos(groups, maxN){
  const all=[]; for(const [id] of AP_TYPES) groups[id].forEach(it=>{ it.ph=(it.photos||[]).filter(p=>p.data).slice(0,maxN).map(p=>({data:p.data,caption:p.caption||''})); all.push(...it.ph); });
  await Promise.all(all.map(ph=>new Promise(res=>{ const im=new Image(); im.onload=()=>{ ph.w=im.naturalWidth; ph.h=im.naturalHeight; res(); }; im.onerror=()=>res(); im.src=ph.data; })));
}

/* ผลการดำเนินงานของ 1 โครงการ ตามแบบรายงาน */
function arProject(it, n, groupName, first, fy){
  const P=it.P, pr=it.pr||{}, st=it.st, ts=it.ts; if(P) wrRefocus(P);
  const name=P?wrFull(P.name):wrFull(pr.name);
  const L=(lines,lv=1)=>({k:'lines',items:lines.length?lines:[{lv,t:'-'}]});
  const B=[];
  if(first) B.push({k:'tocmark',t:groupName,lv:1},{k:'c',t:groupName,b:true,sz:18});
  B.push({k:'tocmark',t:`โครงการที่ ${n} ${name}`,lv:2},{k:'h',t:`โครงการที่ ${n}`});
  B.push({k:'h',t:`1. ชื่อโครงการ ${name}`});
  // 2. ความเชื่อมโยง
  B.push({k:'h',t:'2. ความเชื่อมโยง/สอดคล้องกับ ยุทธศาสตร์ แผนงาน นโยบาย และภารกิจ'});
  if(P){
    const sec=(t,lines)=>lines.length?[{k:'lines',items:[{lv:1,t:'■ '+t,b:1}]},{k:'lines',items:lines.map(x=>({...x,lv:x.lv+1}))}]:[];
    const all=[...sec('แผนส่งเสริมการเรียนรู้ของจังหวัดเชียงราย',wrPlanLines(P.plan||[])),...sec(`จุดเน้นการดำเนินงานของกรมส่งเสริมการเรียนรู้ ประจำปีงบประมาณ พ.ศ. ${fy}`,wrFocusLines(P.focus||[])),
      ...sec('พระราชบัญญัติส่งเสริมการเรียนรู้ พ.ศ. 2566',wrActLines(P.act||[])),...sec('มาตรฐานการศึกษา',wrStdLines(P.std||[]))];
    B.push(...(all.length?all:[L([])]));
  } else B.push(L([]));
  // 3. หลักการและเหตุผล
  B.push({k:'h',t:'3. หลักการและเหตุผล'});
  const rat=wrLinesOf(P?P.rationale:pr.rationale); B.push(...(rat.length?rat.map(t=>({k:'p',t})):[L([])]));
  // 4. วัตถุประสงค์
  { const ob=wrLinesOf(P?P.objectives:pr.objectives); B.push({k:'h',t:'4. วัตถุประสงค์'},...(ob.length?ob.map((t,i)=>({k:'p',t:`4.${i+1} ${t.replace(/^\d+[.)]\s*/,'')}`})):[L([])])); }
  // 5. กลุ่มเป้าหมาย
  const tg=P?wrTG(P):(pr.targetGroup||'กลุ่มเป้าหมาย'), tq=num(P?P.n:pr.targetQty);
  B.push({k:'h',t:'5. กลุ่มเป้าหมาย/เป้าหมายและตัวชี้วัด'},{k:'p',t:`5.1 กลุ่มเป้าหมาย ${tg}${tq?` จำนวน ${tq} คน`:''}`});
  if(P){ const o=wrLinesOf(P.outText), oc=wrLinesOf(P.outcText);
    if(o.length) B.push({k:'p',t:'5.2 เชิงผลผลิต (Output) '+o.join(' ')});
    if(oc.length) B.push({k:'p',t:`5.${o.length?3:2} เชิงผลลัพธ์ (Outcomes) `+oc.join(' ')}); }
  // 6. ระยะเวลา
  const s0=P?P.start:pr.startDate, e0=P?P.end:pr.endDate;
  B.push({k:'h',t:'6. ระยะเวลาเริ่มต้นและสิ้นสุดโครงการ'},{k:'p',t:wrRange(s0,e0)||'-'});
  // 7. ผลการจัดกิจกรรม
  B.push({k:'h',t:'7. ผลการจัดกิจกรรมที่ดำเนินการทั้งหมดของโครงการ'});
  const acts=P?(P.acts||[]).map(a=>a.name).filter(Boolean):wrLinesOf(pr.method);
  const loc=pr.location||P?.location||'';
  const who=it.type==='staff'?'ผู้เข้าร่วมกิจกรรม':'ผู้เรียน';
  const org=S.settings.org||'ศูนย์ส่งเสริมการเรียนรู้ระดับอำเภอเทิง';
  B.push({k:'p',t:`ในปีงบประมาณ พ.ศ. ${fy} ${org} ได้ดำเนินการจัดกิจกรรมตาม${name} ให้กับ${tg} ดังนี้`});
  B.push({k:'p',t:`ระหว่างวันที่ ${wrRange(pr.startDate||s0, pr.endDate||e0)||'……………………'} จัดกิจกรรม${name.replace(/^โครงการ/,'')}${loc?` ณ ${loc}`:''} โดยให้${who}${acts.length?`ร่วมกิจกรรม ได้แก่ ${acts.map(a=>a.replace(/^\d+(\.\d+)*[.)]?\s*/,'')).join(' ')}`:'ร่วมกิจกรรมตามโครงการ'} ซึ่งสรุปผลการจัดกิจกรรม ดังนี้`});
  const R=[];
  if(st && (st.actual||st.n)){
    const actual=st.actual||st.n, gi=l=>(st.gender.find(x=>x.label===l)?.n)||0;
    let m=gi('ชาย'), f=gi('หญิง'); if(st.n && actual!==st.n){ m=Math.round(m*actual/st.n); f=actual-m; }
    R.push(`1) ผู้เข้าร่วมกิจกรรม จำนวน ${actual} คน เป็นชาย ${m} คน เป็นหญิง ${f} คน${tq?` คิดเป็นร้อยละ ${f2(pct(actual,tq))} ของเป้าหมาย`:''}`);
    if(ts?.has && ts.post.length){ const pass=Math.round(actual*ts.postS.passP/100);
      R.push(`2) ผู้เข้าร่วมกิจกรรมเป็นไปตามวัตถุประสงค์ของกิจกรรม (ผ่านเกณฑ์การทดสอบหลังเรียนร้อยละ ${ts.cut}) จำนวน ${pass} คน คิดเป็นร้อยละ ${f2(ts.postS.passP)} โดยมีคะแนนเฉลี่ยก่อนเรียน ${f2(ts.preS.mean)} และหลังเรียน ${f2(ts.postS.mean)} จากคะแนนเต็ม ${ts.N} คะแนน`); }
    else if(st.n){ const ok=Math.round(actual*st.pctGood/100); R.push(`2) ผู้เข้าร่วมกิจกรรมเป็นไปตามวัตถุประสงค์ของกิจกรรม จำนวน ${ok} คน คิดเป็นร้อยละ ${f2(st.pctGood)}`); }
    else R.push(`2) ผู้เข้าร่วมกิจกรรมเป็นไปตามวัตถุประสงค์ของกิจกรรม จำนวน ${AR_DOTS} คน คิดเป็นร้อยละ ${AR_DOTS}`);
    R.push(st.n?`3) ความพึงพอใจของผู้ร่วมกิจกรรมระดับดีขึ้นไป ร้อยละ ${f2(st.pctGood)} อยู่ในระดับ${st.overall.lvl} (ค่าเฉลี่ย ${f2(st.overall.mean)} จากผู้ตอบแบบประเมิน ${st.n} คน)`
      :`3) ความพึงพอใจของผู้ร่วมกิจกรรมระดับดีขึ้นไป ร้อยละ ${AR_DOTS} อยู่ในระดับ ${AR_DOTS}`);
  } else {
    R.push(`1) ผู้เข้าร่วมกิจกรรม จำนวน ${AR_DOTS} คน เป็นชาย ${AR_DOTS} คน เป็นหญิง ${AR_DOTS} คน คิดเป็นร้อยละ ${AR_DOTS}`,
      `2) ผู้เข้าร่วมกิจกรรมเป็นไปตามวัตถุประสงค์ของกิจกรรม จำนวน ${AR_DOTS} คน คิดเป็นร้อยละ ${AR_DOTS}`,
      `3) ความพึงพอใจของผู้ร่วมกิจกรรมระดับดีขึ้นไป ร้อยละ ${AR_DOTS} อยู่ในระดับ ${AR_DOTS}`);
  }
  B.push(...R.map(t=>({k:'p',t}))); // ข้อย่อย: ย่อหน้าบรรทัดแรก บรรทัดถัดไปชิดกั้นหน้า
  const ph=it.ph||[];
  B.push({k:'group',blocks:[{k:'p',t:'4) รูปภาพการจัดกิจกรรม'+(ph.length?'':' (ยังไม่มีภาพในระบบสรุปผล)')},...(ph.length?[{k:'apimgs',items:ph.slice(0,2)}]:[])]});
  for(let i=2;i<ph.length;i+=2) B.push({k:'apimgs',items:ph.slice(i,i+2)});
  return B;
}
function arBook(fy, groups, o){
  const org=S.settings.org||'ศูนย์ส่งเสริมการเรียนรู้ระดับอำเภอเทิง';
  let bmN=0; const mark=bl=>bl.forEach(b=>{ if(b.k==='tocmark') b.id='artoc'+(++bmN); if(b.k==='group') mark(b.blocks); });
  const cover=[{k:'apcover',fy,org,title:['รายงานผลการดำเนินงาน',`ปีงบประมาณ พ.ศ. ${fy}`]}];
  const front=[{blocks:[{k:'tocmark',t:'คำนำ',lv:0},{k:'c',t:'คำนำ',b:true,sz:20},{k:'gap',n:1},...wrLinesOf(o.preface).map(t=>({k:'p',t})),
    {k:'gap',n:2},{k:'apright',lines:[org,'วันที่ ......................................']}],m:apM()}];
  const body=[{blocks:apChapter1(fy),m:apM()},{blocks:apChapter2(),m:apM()},
    {blocks:[{k:'tocmark',t:'บทที่ 3 ผลการดำเนินงานโครงการตามแผนปฏิบัติการ',lv:0},
      {k:'chap',n:'บทที่ 3',t:`ผลการดำเนินงานโครงการตามแผนปฏิบัติการ\nประจำปีงบประมาณ พ.ศ. ${fy}\n(1 ตุลาคม ${Number(fy)-1} – 30 กันยายน ${fy})`}],m:apM()}];
  let firstSec=true;
  for(const [id,name] of AP_TYPES) groups[id].forEach((it,i)=>{
    const bl=arProject(it,i+1,name,i===0,fy);
    if(firstSec){ body[body.length-1].blocks.push(...bl); firstSec=false; } else body.push({blocks:bl,m:apM()}); });
  front.forEach(s=>mark(s.blocks)); body.forEach(s=>mark(s.blocks));
  return {cover,front,body,head:`รายงานผลการดำเนินงาน พ.ศ.${fy}`};
}

/* ---------- หน้าเมนู ---------- */
async function renderAnnual(){
  try{ apSetData(await S.store.getPlanData()); }catch(e){ console.warn(e); apSetData(null); }
  const [props,projs,yrs]=await Promise.all([S.store.listProposals().catch(()=>[]),S.store.listProjects().catch(()=>[]),S.store.getYears().catch(()=>[])]);
  const years=[...new Set([...yearList(yrs,projs),...props.map(p=>String(p.fy))])].filter(Boolean).sort().reverse();
  let fy=S.arFy||String(currentFY()); if(!years.includes(fy)) years.unshift(fy);
  let groups=null;
  const load=async()=>{ groups=null; draw(); groups=await arCollect(fy,(i,n)=>{ const m=$('#arLoad'); if(m) m.textContent=`กำลังรวบรวมผลการดำเนินงาน ${i} / ${n} โครงการ…`; }); draw(); };
  const draw=()=>{
    const o=arLoadOpts(fy);
    const badge=it=>!it.pr?'<span class="pill gray">ยังไม่มีผลในระบบสรุปผล</span>':(it.st?.n||it.st?.actual)?`<span class="pill">✓ มีผล · ผู้เข้าร่วม ${it.st.actual||it.st.n} คน${(it.photos||[]).length?` · ภาพ ${it.photos.length}`:''}</span>`:'<span class="pill gray">ยังไม่มีผู้ตอบแบบประเมิน</span>';
    const nm=it=>wrFull(it.P?it.P.name:it.pr.name);
    const link=it=>it.pr?`#p-${esc(it.pr.id)}`:`#write-${esc(it.P.id)}`;
    app.innerHTML=`<div class="row" style="margin-bottom:12px"><h1 style="margin:0">📗 สรุปผลการดำเนินงานประจำปี</h1><span class="spacer"></span>
        ${isAdmin()?'<a class="btn ghost" href="#apdata">✏️ แก้ไขข้อมูลบทที่ 1–2</a>':''}<label class="small" style="margin:0">ปีงบประมาณ</label><select id="arFy" style="width:auto">${years.map(y=>`<option ${y===fy?'selected':''}>${esc(y)}</option>`).join('')}</select></div>
      <p class="muted" style="margin-top:0">รวมเล่มรายงานผลการดำเนินงาน — ปก คำนำ สารบัญ · บทที่ 1–2 ใช้ข้อมูลเดียวกับเล่มแผนปฏิบัติการ · บทที่ 3 ดึงจากโครงการที่เขียน และผลสรุป (ผู้เข้าร่วม ความพึงพอใจ แบบทดสอบ ภาพกิจกรรม) จากระบบสรุปผล</p>
      <div class="card"><h3 style="margin-top:0">บทที่ 3 — โครงการในเล่ม</h3>
        ${!groups?'<div class="empty" id="arLoad">กำลังรวบรวมผลการดำเนินงาน…</div>':AP_TYPES.map(([id,name])=>`<div style="margin:8px 0"><b>${esc(name)}</b> <span class="pill${groups[id].length?'':' off'}">${groups[id].length} โครงการ</span>
          ${groups[id].length?`<ol style="margin:4px 0 0">${groups[id].map(it=>`<li><a class="nolink" href="${link(it)}">${esc(nm(it))}</a> ${badge(it)}</li>`).join('')}</ol>`:''}</div>`).join('')}
        <div class="muted small">ช่องที่ยังไม่มีข้อมูลจะเว้นเป็นจุด (……) ไว้ให้กรอกเองในไฟล์ Word · ภาพกิจกรรมใช้จากหน้าโครงการในระบบสรุปผล</div></div>
      <div class="card"><h3 style="margin-top:0">คำนำ</h3>
        <label>คำนำ <span class="hint">(ขึ้นบรรทัดใหม่ = ย่อหน้าใหม่)</span></label><textarea id="arPre" rows="8">${esc(o.preface)}</textarea>
        <div class="row" style="margin-top:6px;align-items:center"><button class="btn ghost sm" id="arResetPre">คืนค่าคำนำเริ่มต้น</button><span class="spacer"></span>
          <label class="small" style="margin:0">ภาพกิจกรรมต่อโครงการ</label><select id="arPh" style="width:auto">${[0,2,4,6].map(n=>`<option value="${n}" ${n===+o.photos?'selected':''}>${n?n+' ภาพ':'ไม่ใส่ภาพ'}</option>`).join('')}</select></div></div>
      <div class="row end" style="margin:10px 0"><button class="btn" id="arPdf" ${groups?'':'disabled'}>📄 สร้างเล่ม PDF (ดู/พิมพ์)</button><button class="btn ghost" id="arDoc" ${groups?'':'disabled'}>⬇ Word (.docx)</button></div>
      <div id="arOut"></div>`;
    const opts=()=>{ const v={preface:$('#arPre').value,photos:+$('#arPh').value}; arSaveOpts(fy,v); return v; };
    $('#arFy').onchange=e=>{ fy=S.arFy=e.target.value; load(); };
    $('#arResetPre').onclick=()=>{ $('#arPre').value=arDefaultPreface(fy,S.settings.org||'ศูนย์ส่งเสริมการเรียนรู้ระดับอำเภอเทิง'); opts(); };
    ['#arPre','#arPh'].forEach(s=>$(s).onchange=opts);
    if(!groups) return;
    const fname=`รายงานผลการดำเนินงาน_${fy}`;
    $('#arPdf').onclick=async e=>{ const btn=e.target; btn.disabled=true; const out=$('#arOut');
      out.innerHTML='<div class="pdfview"><div class="empty" id="arMsg">กำลังจัดหน้า…</div></div>';
      try{ const op=opts(); await arPrepPhotos(groups,op.photos);
        const res=await apBuildPdf(fy, arBook(fy,groups,op), (i,n)=>{ const m=$('#arMsg'); if(m) m.textContent=`กำลังสร้าง PDF… หน้า ${i} / ${n}`; });
        out.innerHTML=`<div class="row noprint" style="margin:8px 0"><span class="muted small">รายงานผลการดำเนินงาน พ.ศ. ${esc(fy)} · ${res.imgs.length} หน้า</span><span class="spacer"></span>
            <button class="btn" id="arPrt">🖨 พิมพ์</button><button class="btn" id="arDl">⬇ ดาวน์โหลด PDF</button></div>
          <div class="pdfview">${res.imgs.map((u,i)=>`<img class="pvpage" src="${u}" alt="หน้า ${i+1}" loading="lazy">`).join('')}</div>`;
        $('#arPrt').onclick=()=>printPdfBlob(res.blob); $('#arDl').onclick=()=>download(res.blob,fname+'.pdf');
        out.scrollIntoView({behavior:'smooth'}); }
      catch(err){ console.error(err); out.innerHTML=`<div class="card"><p class="err">สร้าง PDF ไม่สำเร็จ: ${esc(err.message)}</p></div>`; }
      btn.disabled=false; };
    $('#arDoc').onclick=async e=>{ const btn=e.target; btn.disabled=true; btn.textContent='กำลังสร้างไฟล์…';
      try{ const op=opts(); await arPrepPhotos(groups,op.photos); await apDocx(fy, arBook(fy,groups,op), fname); }catch(err){ console.error(err); toast('สร้างไฟล์ไม่สำเร็จ: '+err.message); }
      btn.disabled=false; btn.textContent='⬇ Word (.docx)'; };
  };
  await load();
}
