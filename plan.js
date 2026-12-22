/* ================================================================== */
/*  เมนู "แผนปฏิบัติการประจำปี"                                        */
/*  บทที่ 1, 2, 4 = ข้อมูลคงที่ (plan-data.js)                          */
/*  บทที่ 3 = ดึงจากโครงการที่เขียนในเมนู "เขียนโครงการ" ของปีงบประมาณนั้น */
/*  เรียงตามประเภท: ตลอดชีวิต → พัฒนาตนเอง → คุณวุฒิตามระดับ → พัฒนาบุคลากร */
/* ================================================================== */
const AP_TYPES=[['life','การเรียนรู้ตลอดชีวิต'],['self','การเรียนรู้เพื่อการพัฒนาตนเอง'],['quality','การเรียนรู้เพื่อคุณวุฒิตามระดับ'],['staff','การพัฒนาบุคลากร'],['qa','การประกันคุณภาพการเรียนรู้']];
const AP_LET='กขคงจฉชซฌญฎฏฐฑฒณดตถทธนบปผพฟภมยรลวศษสหฬอฮ';
const apType=p=>p.ptype==='subsidy'?'quality':(AP_TYPES.some(t=>t[0]===p.ptype)?p.ptype:'quality');
const apM=()=>({t:2.5*CM,r:2*CM,b:2*CM,l:3*CM});  // CM มาจาก app.js (โหลดทีหลัง) จึงคำนวณตอนเรียกใช้

function apDefaultPreface(fy, org){
  return [`แผนปฏิบัติการประจำปีงบประมาณ พ.ศ. ${fy} ของ${org} จัดทำขึ้นเพื่อใช้เป็นกรอบและแนวทางในการดำเนินงานของสถานศึกษา ให้สอดคล้องกับพระราชบัญญัติส่งเสริมการเรียนรู้ พ.ศ. 2566 นโยบายและจุดเน้นการดำเนินงานของกรมส่งเสริมการเรียนรู้ แผนส่งเสริมการเรียนรู้ของจังหวัดเชียงราย และมาตรฐานการศึกษา ตลอดจนบริบทและความต้องการของประชาชนในพื้นที่อำเภอเทิง`,
    `เนื้อหาของแผนประกอบด้วย ข้อมูลพื้นฐานของสถานศึกษา ทิศทางการดำเนินงานของสถานศึกษา รายละเอียดโครงการ/กิจกรรมตามรูปแบบการเรียนรู้ ได้แก่ การเรียนรู้ตลอดชีวิต การเรียนรู้เพื่อการพัฒนาตนเอง การเรียนรู้เพื่อคุณวุฒิตามระดับ และการพัฒนาบุคลากร รวมทั้งแนวทางการขับเคลื่อนแผนปฏิบัติการประจำปีไปสู่การปฏิบัติและปัจจัยแห่งความสำเร็จ`,
    `${org} หวังเป็นอย่างยิ่งว่า แผนปฏิบัติการประจำปีฉบับนี้จะเป็นประโยชน์ต่อผู้บริหาร ครู บุคลากร และภาคีเครือข่าย ในการร่วมกันขับเคลื่อนการส่งเสริมการเรียนรู้ให้บรรลุเป้าหมายอย่างมีประสิทธิภาพ ขอขอบคุณผู้มีส่วนเกี่ยวข้องทุกท่านที่ให้ความร่วมมือในการจัดทำแผนปฏิบัติการประจำปีฉบับนี้มา ณ โอกาสนี้`].join('\n');
}
function apLoadOpts(fy){ const set=S.settings||{}; let o={}; try{ o=JSON.parse(localStorage.getItem('psum-plan-'+fy)||'{}'); }catch(e){}
  return { preface:o.preface??apDefaultPreface(fy,set.org||'ศูนย์ส่งเสริมการเรียนรู้ระดับอำเภอเทิง'), dirName:o.dirName??(set.director||'นางสาวศุภลักษณ์ เธียรเรืองนนท์'), dirPos:o.dirPos??'ผู้อำนวยการ สกร.ระดับอำเภอเทิง',
    apprName:o.apprName??'', apprPos:o.apprPos??'' }; }
function apSaveOpts(fy,o){ try{ localStorage.setItem('psum-plan-'+fy, JSON.stringify(o)); }catch(e){} }

/* ---------- ส่วนต่าง ๆ ของเล่ม ---------- */
function apApproval(fy,o){
  return [{k:'tocmark',t:`การอนุมัติใช้แผนปฏิบัติการประจำปีงบประมาณ พ.ศ. ${fy} ของ สกร.ระดับอำเภอเทิง`,lv:0},
    {k:'c',t:`การอนุมัติแผนปฏิบัติงานประจำปีงบประมาณ พ.ศ. ${fy}`,b:true,sz:18},{k:'c',t:'สถานศึกษาศูนย์ส่งเสริมการเรียนรู้ระดับอำเภอเทิง',b:true,sz:18},{k:'gap',n:1},
    {k:'p',t:`เพื่อให้การจัดการศึกษาหรือการจัดการเรียนรู้ของสถานศึกษาบรรลุตามเป้าหมายที่กำหนดไว้ และเพื่อเป็นการดำเนินงานที่เป็นไปตามกฎกระทรวงว่าด้วยการประกันคุณภาพการศึกษา พ.ศ. 2561 และระเบียบกรมส่งเสริมการเรียนรู้ ว่าด้วยการประกันคุณภาพการศึกษาสำหรับสถานศึกษาสังกัดกรมส่งเสริมการเรียนรู้ พ.ศ. 2567 ที่ส่วนหนึ่งของการดำเนินงานตามหลักเกณฑ์และแนวปฏิบัติที่เกี่ยวข้องกับระบบประกันคุณภาพภายในสถานศึกษาได้กำหนดให้สถานศึกษาต้องมีการ “จัดทำแผนพัฒนาคุณภาพการเรียนรู้ และแผนปฏิบัติการประจำปีของสถานศึกษา” สถานศึกษาได้พิจารณาโครงการ/กิจกรรมในแผนปฏิบัติงานประจำปี พ.ศ. ${fy} ของศูนย์ส่งเสริมการเรียนรู้ระดับอำเภอเทิง แล้ว`},
    {k:'p',t:`สถานศึกษาจึงได้มีการจัดทำแผนปฏิบัติการประจำปีงบประมาณ พ.ศ. ${fy} ที่เน้นการมีส่วนร่วมของบุคลากรภายในสถานศึกษา และผู้ที่เกี่ยวข้อง ไว้ในที่นี้`},
    {k:'gap',n:2},{k:'sign',role:'ผู้ขออนุมัติใช้',name:o.dirName,pos:o.dirPos,extra:['วันที่…...….เดือน…..............พ.ศ…......……']},
    {k:'gap',n:2},{k:'lines',items:[{lv:4,t:'☐ เห็นชอบ /อนุมัติ'}]},{k:'gap',n:0.5},
    {k:'sign',name:o.apprName,pos:o.apprPos,extra:['วันที่…….เดือน…………………….พ.ศ……..…']}];
}
function apPreface(fy,o,org){
  return [{k:'tocmark',t:'คำนำ',lv:0},{k:'c',t:'คำนำ',b:true,sz:20},{k:'gap',n:1},...wrLinesOf(o.preface).map(t=>({k:'p',t})),
    {k:'gap',n:2},{k:'apright',lines:[org,'วันที่ ......................................']}];
}
function apList(fy, groups){
  const rows=[]; let total=0;
  for(const [id,name] of AP_TYPES){
    rows.push([{t:name,cs:5,b:1}]);
    const list=groups[id];
    if(!list.length) rows.push([{t:'-',al:'c'},'-','','','']);
    list.forEach((p,i)=>{ const amt=wrTotal(p); total+=amt; rows.push([{t:String(i+1),al:'c'},wrFull(p.name),`${wrTG(p)} ${num(p.n)} คน`,{t:amt?wrMoney(amt):'-',al:'r'},'']); });
  }
  rows.push([{t:'รวมงบประมาณทั้งสิ้น',cs:3,b:1,al:'c',bg:1},{t:wrMoney(total),b:1,al:'r',bg:1},{t:'',bg:1}]);
  return [{k:'tocmark',t:'บทที่ 3 รายละเอียดโครงการของสถานศึกษา',lv:0},{k:'chap',n:'บทที่ 3',t:'รายละเอียดโครงการของสถานศึกษา'},
    {k:'tocmark',t:'บัญชีโครงการ/กิจกรรมตามแผนปฏิบัติการประจำปีงบประมาณ',lv:1},{k:'h',t:'บัญชีโครงการ/กิจกรรม ตามแผนปฏิบัติการประจำปีงบประมาณ'},
    {k:'lines',items:[{lv:1,t:`ตารางสรุปโครงการ/กิจกรรม ตามแผนปฏิบัติการประจำปีงบประมาณ พ.ศ. ${fy}`}]},
    {k:'tbl',ext:1.2,widths:[9,42,22,14,13],head:[[{t:'ลำดับที่'},{t:'ชื่อโครงการ/กิจกรรม'},{t:'เป้าหมาย'},{t:'งบประมาณ'},{t:'หมายเหตุ'}]],rows}];
}
/* รายละเอียดโครงการ 1 โครงการ (ตามแบบในแผน) */
function apProject(P, n, groupName, first, firstOfAll){ if(typeof wrRefocus==='function') wrRefocus(P);
  P={...wrBlank(),...P};
  const fy=P.fy, tg=wrTG(P), total=wrTotal(P), q=wrQuarter(P.start);
  const dash=t=>wrLinesOf(t).length?wrLinesOf(t).map(t=>({lv:1,t})):[{lv:1,t:'-'}];
  const L=lines=>({k:'lines',items:lines.length?lines:[{lv:1,t:'-'}]});
  const B=[];
  if(firstOfAll) B.push({k:'tocmark',t:'รายละเอียดโครงการ/กิจกรรม',lv:1},{k:'c',t:'รายละเอียดโครงการ/กิจกรรม',b:true,sz:18});
  if(first) B.push({k:'tocmark',t:groupName,lv:2},{k:'h',t:groupName});
  B.push({k:'tocmark',t:`โครงการที่ ${n} ${wrFull(P.name)}`,lv:3},{k:'h',t:`โครงการที่ ${n}`});
  B.push({k:'bar',c:'green',t:wrFull(P.name),kn:1});
  B.push({k:'bar',c:'green',t:'ความเชื่อมโยง/สอดคล้องกับ ยุทธศาสตร์ แผนงาน นโยบาย และภารกิจ',kn:1});
  B.push({k:'bar',c:'peach',t:'ความสอดคล้องกับยุทธศาสตร์ แผนงาน นโยบาย และข้อสั่งการ',note:'*ต้องมีความสอดคล้องอย่างน้อย 1 ข้อ',kn:1});
  B.push({k:'sq',t:'แผนส่งเสริมการเรียนรู้ของจังหวัดเชียงราย'},L(wrPlanLines(P.plan||[])));
  B.push({k:'sq',t:`จุดเน้นการดำเนินงานของกรมส่งเสริมการเรียนรู้ประจำปีงบประมาณ พ.ศ. ${fy}`},L(wrFocusLines(P.focus||[])));
  B.push({k:'sq',t:'แผนอื่น ๆ ที่เกี่ยวข้อง (ถ้ามี)'},L(dash(P.otherPlan)),{k:'sq',t:'ข้อสั่งการอื่น ๆ (ถ้ามี)'},L(dash(P.orders)));
  B.push({k:'bar',c:'peach',t:'ความสอดคล้องกับภารกิจของหน่วยงานตามที่กำหนด',note:'*ต้องมีความสอดคล้องอย่างน้อย 1 ข้อ',kn:1});
  B.push({k:'sq',t:'พระราชบัญญัติส่งเสริมการเรียนรู้ พ.ศ. 2566'},L(wrActLines(P.act||[])));
  B.push({k:'sq',t:'กฎหมายอื่น เช่น ระเบียบ ประกาศ คำสั่ง (ถ้ามี)'},L(dash(P.otherLaw)));
  B.push({k:'sq',t:'สอดคล้องกับมาตรฐานการศึกษา ประเภท การศึกษาขั้นพื้นฐาน ในประเด็นการพิจารณา'},L(wrStdLines(P.std||[])));
  B.push({k:'bar',c:'green',t:'สรุปเนื้อหาสำคัญของโครงการ',kn:1});
  B.push({k:'h',t:'1. หลักการและเหตุผล'},...wrLinesOf(P.rationale).map(t=>({k:'p',t})));
  B.push({k:'h',t:'2. วัตถุประสงค์'},L(wrLinesOf(P.objectives).map((t,i)=>({lv:1,t:`2.${i+1} ${t}`}))));
  B.push({k:'h',t:'3. กลุ่มเป้าหมาย/เป้าหมายและตัวชี้วัด'},{k:'h',t:'3.1 กลุ่มเป้าหมาย',lv:1},L([{lv:2,t:`${tg} จำนวน ${num(P.n)} คน`}]));
  B.push({k:'h',t:'3.2 เป้าหมายและตัวชี้วัดความสำเร็จ',lv:1},{k:'h',t:'เชิงผลผลิต (Output)',lv:2,nb:1},L(wrLinesOf(P.outText).map(t=>({lv:3,t}))),
    {k:'h',t:'เชิงผลลัพธ์ (Outcomes)',lv:2,nb:1},L(wrLinesOf(P.outcText).map(t=>({lv:3,t}))));
  const ir=t=>(P.ind||[]).filter(x=>x.t===t).map(x=>[x.target,x.ind,{t:x.val,al:'c'}]);
  B.push({k:'h',t:'3.3 เป้าหมายและตัวชี้วัดความสำเร็จ',lv:1});
  B.push({k:'tbl',widths:[44,38,18],head:[[{t:'เป้าหมาย'},{t:'ตัวชี้วัด'},{t:'ค่าเป้าหมาย'}]],rows:[[{t:'เชิงผลผลิต (Output)',cs:3,b:1}],...ir('out'),[{t:'เชิงผลลัพธ์ (Outcomes)',cs:3,b:1}],...ir('outc')]});
  B.push({k:'h',t:'4. ระยะเวลาเริ่มต้นและสิ้นสุดโครงการ'},L([{lv:2,t:wrRange(P.start,P.end)||'-'}]));
  B.push({k:'h',t:'5. วิธีดำเนินการ'});
  const qcol=a=>[0,1,2,3].map(i=>a.bud&&q===i&&total?{t:wrMoney(total),al:'r'}:{t:'-',al:'c'});
  const actRows=(P.acts||[]).map((a,i)=>{ const au=wrActAuto(P,i); return [`5.${i+1} ${a.name}`,a.qty||au.qty,a.qual||'',a.place||au.place,...qcol(a),a.bud&&total?{t:wrMoney(total),al:'r'}:{t:'-',al:'c'}]; });
  B.push({k:'tbl',fs:12,ext:1.2,widths:[14,10,11,10,11,11,11,11,11],
    head:[[{t:'กิจกรรมหลัก',rs:2},{t:'เป้าหมาย',cs:2},{t:'พื้นที่\n(ระยะเวลา)',rs:2},{t:'แผนการใช้จ่ายงบประมาณ (บาท)',cs:4},{t:'งบประมาณรวม\n(บาท)',rs:2}],
          [{t:'เชิงปริมาณ\n(ประเภทเป้าหมาย)'},{t:'เชิงคุณภาพ\n(ผลที่ได้รับ)'},{t:'Q1\n(ตค-ธค)'},{t:'Q2\n(มค-มีค)'},{t:'Q3\n(เมย-มิย)'},{t:'Q4\n(กค-กย)'}]],
    rows:[[{t:'ภารกิจที่ 1',cs:9,b:1}],...actRows,[{t:'งบประมาณรวมทั้งสิ้น',cs:4,b:1,al:'c',bg:1},...[0,1,2,3].map(i=>({t:q===i&&total?wrMoney(total):'',b:1,al:'r',bg:1})),{t:total?wrMoney(total):'',b:1,al:'r',bg:1}]]});
  B.push({k:'note',t:'* ระบุกิจกรรมให้ครบทั้งกระบวนการ ทั้งที่ใช้งบประมาณ และไม่ใช้งบประมาณ'});
  B.push({k:'h',t:'6. วงเงินงบประมาณ (ประมาณการค่าใช้จ่าย)'});
  B.push({k:'p',t:`ใช้เงินรายจ่ายประจำปีงบประมาณ พ.ศ. ${fy} จาก${P.budSrc} ดังนี้`},{k:'p',t:`ประเภทงบประมาณ ${P.budType} จำนวน ${wrMoney(total)} บาท ${bahtParen(total)} รายละเอียด ดังนี้`});
  B.push({k:'money',rows:(P.items||[]).map((it,i)=>({t:`${i+1}) ${it.name}${wrItemDetail(it)}`,amt:wrItemAmt(it)})),total:{t:'รวมทั้งสิ้น',amt:total}});
  B.push({k:'lines',items:[{lv:4,t:'หมายเหตุ ขอถัวจ่ายทุกรายการตามที่จ่ายจริง'}]});
  B.push({k:'h',t:'7. เครือข่าย (ถ้ามี)'},L(wrLinesOf(P.network).map((t,i)=>({lv:2,t:`${i+1}) ${t}`}))));
  B.push({k:'h',t:'8. โครงการที่เกี่ยวข้อง (ถ้ามี)'},L(dash(P.related).map(x=>({...x,lv:2}))));
  B.push({k:'h',t:'9. การติดตามและประเมินผลโครงการ (วิธีการ/เครื่องมือ)'},L(wrLinesOf(P.monitor).map((t,i)=>({lv:2,t:`${i+1}) ${t}`}))));
  B.push({k:'group',blocks:[{k:'h',t:'10. การวิเคราะห์ความเสี่ยงของโครงการ'},
    {k:'tbl',widths:[45,55],head:[[{t:'ความเสี่ยง'},{t:'การบริหารความเสี่ยง'}]],rows:(P.risks||[]).filter(r=>r[0]||r[1]).map(r=>[r[0],r[1]])}]});
  return B;
}
function apGroups(all, fy){
  const g=Object.fromEntries(AP_TYPES.map(([id])=>[id,[]]));
  all.filter(p=>String(p.fy)===String(fy)).sort((a,b)=>(a.start||'9').localeCompare(b.start||'9')||(a.createdAt||0)-(b.createdAt||0)).forEach(p=>g[apType(p)].push(p));
  return g;
}
/* โครงสร้างเล่มทั้งหมด */
function apBook(fy, groups, o){
  const org=S.settings.org||'ศูนย์ส่งเสริมการเรียนรู้ระดับอำเภอเทิง';
  let bmN=0; const mark=bl=>bl.forEach(b=>{ if(b.k==='tocmark') b.id='aptoc'+(++bmN); if(b.k==='group') mark(b.blocks); });
  const cover=[{k:'apcover',fy,org}];
  const front=[{blocks:apApproval(fy,o),m:apM()},{blocks:apPreface(fy,o,org),m:apM()}];
  const body=[{blocks:apChapter1(fy),m:apM()},{blocks:apChapter2(),m:apM()},{blocks:apList(fy,groups),m:apM()}];
  let firstAll=true;
  for(const [id,name] of AP_TYPES) groups[id].forEach((p,i)=>{ body.push({blocks:apProject(p,i+1,name,i===0,firstAll),m:apM()}); firstAll=false; });
  body.push({blocks:apChapter4(),m:apM()},{blocks:[{k:'tocmark',t:'ภาคผนวก',lv:0},{k:'c',t:'ภาคผนวก',b:true,sz:20}],m:apM()});
  front.forEach(s=>mark(s.blocks)); body.forEach(s=>mark(s.blocks));
  return {cover,front,body};
}

/* ---------- HTML ของบล็อกเฉพาะเล่มแผน ---------- */
function apBlockHTML(b){
  switch(b.k){
    case 'tocmark': return `<div class="aptoc kn" data-lv="${b.lv}" data-t="${esc(b.t)}" data-id="${esc(b.id||'')}"></div>`;
    case 'chap': return `<div class="apchap">${esc(b.n)}<br>${esc(b.t).replace(/\n/g,'<br>')}</div>`;
    case 'orgchart': return apOrgHTML();
    case 'apright': return `<div class="apright">${b.lines.map(l=>`<div>${esc(l)}</div>`).join('')}</div>`;
    case 'aptocrow': return `<div class="aptocrow" style="padding-left:${b.lv*1.2}em${b.lv===0?';font-weight:700':''}"><span>${esc(b.t)}</span><span class="dots"></span><span>${esc(b.pg)}</span></div>`;
    case 'aptochead': return `<div style="text-align:right;font-weight:700">หน้า</div>`;
    case 'apcover': return `<div class="apcover"><img src="logo.png" alt="">${(b.title||['แผนปฏิบัติการประจำปีงบประมาณ','พ.ศ. '+b.fy]).map(t=>`<div class="t1">${esc(t)}</div>`).join('')}
      <div class="t2">${esc(b.org)}</div><div class="t3">สำนักงานส่งเสริมการเรียนรู้ประจำจังหวัดเชียงราย</div><div class="t3">กรมส่งเสริมการเรียนรู้ กระทรวงศึกษาธิการ</div></div>`;
    case 'pbreak': return '';
    case 'apimgs': return `<div class="apimgs">${b.items.map(ph=>`<figure><img src="${ph.data}" alt="">${ph.caption?`<figcaption>${esc(ph.caption)}</figcaption>`:''}</figure>`).join('')}</div>`;
  }
  return '';
}
function apOrgHTML(){
  return `<div class="aporg"><div class="top">โครงสร้างการบริหารงาน ศูนย์ส่งเสริมการเรียนรู้ระดับอำเภอเทิง</div>
    <div class="dir">ผู้อำนวยการ สกร.ระดับอำเภอเทิง</div>
    <div class="vline"></div>
    <div class="cols"><div><div class="gname">กลุ่มอำนวยการ</div><div class="box a">${AP_D.orgAdmin.map(t=>`<div>- ${esc(t)}</div>`).join('')}</div></div>
      <div><div class="gname">กลุ่มจัดการเรียนรู้</div><div class="box b">${AP_D.orgLearn.map(t=>`<div>${t.startsWith('*')?'&nbsp;&nbsp;&nbsp;'+esc(t):'- '+esc(t)}</div>`).join('')}</div></div></div></div>`;
}

/* ---------- จัดหน้าทั้งเล่ม + หัวกระดาษ + สารบัญ ---------- */
function apPaginate(fy, book){
  const hosts=[];
  const run=secs=>{ const r=wrPaginate(secs); hosts.push(r.host); return r.pages; };
  const coverP=run([{blocks:book.cover,m:apM()}]);
  const frontP=run(book.front);
  const bodyP=run(book.body);
  const entries=[];
  const collect=(pages,lab)=>pages.forEach((p,i)=>p.el.querySelectorAll('.aptoc').forEach(m=>entries.push({t:m.dataset.t,lv:+m.dataset.lv,pg:lab(i),id:m.dataset.id})));
  // หน้าตอนต้น: ก ข ค ... (สารบัญเริ่มต่อจากคำนำ)
  collect(frontP,i=>AP_LET[i]);
  const tocLabel=AP_LET[frontP.length];
  entries.push({t:'สารบัญ',lv:0,pg:tocLabel,id:'aptoc-toc'});
  const bodyEntries=[]; bodyP.forEach((p,i)=>p.el.querySelectorAll('.aptoc').forEach(m=>bodyEntries.push({t:m.dataset.t,lv:+m.dataset.lv,pg:String(i+1),id:m.dataset.id})));
  const tocBlocks=[{k:'c',t:'สารบัญ',b:true,sz:20},{k:'aptochead'},...[...entries,...bodyEntries].map(e=>({k:'aptocrow',...e}))];
  const tocP=run([{blocks:tocBlocks,m:apM()}]);
  const all=[...coverP.map(p=>({...p,lab:''})),...frontP.map((p,i)=>({...p,lab:AP_LET[i]})),...tocP.map((p,i)=>({...p,lab:AP_LET[frontP.length+i]})),...bodyP.map((p,i)=>({...p,lab:String(i+1)}))];
  all.forEach(p=>{ if(!p.lab) return; const h=document.createElement('div'); h.className='aphead'; h.innerHTML=`${esc(book.head||'แผนปฏิบัติการประจำปี พ.ศ.'+fy)}<span class="apbar"></span><span>${esc(p.lab)}</span>`; p.el.appendChild(h); });
  return {pages:all, hosts, entries:[...entries,...bodyEntries], tocBlocks};
}
async function apBuildPdf(fy, book, onProgress=()=>{}){
  if(!window.html2canvas) await loadScript(H2C_URL);
  if(!window.jspdf) await loadScript(JSPDF_URL);
  try{ await Promise.all(['16pt THSarabunPSK','bold 16pt THSarabunPSK'].map(f=>document.fonts.load(f,'ทดสอบ'))); await document.fonts.ready; }catch(e){}
  const {pages,hosts}=apPaginate(fy, book);
  await Promise.all(hosts.flatMap(h=>[...h.querySelectorAll('img')]).map(i=>i.decode?i.decode().catch(()=>{}):null));
  const pdf=new window.jspdf.jsPDF({unit:'mm',format:'a4',orientation:'portrait',compress:true});
  const imgs=[];
  for(let i=0;i<pages.length;i++){ onProgress(i+1,pages.length);
    const cv=await html2canvas(pages[i].el,{scale:2,backgroundColor:'#ffffff',useCORS:true,logging:false});
    const url=cv.toDataURL('image/jpeg',0.88); imgs.push(url);
    if(i) pdf.addPage('a4','portrait'); pdf.addImage(url,'JPEG',0,0,210,297,undefined,'FAST'); }
  hosts.forEach(h=>h.remove());
  return {blob:pdf.output('blob'),imgs};
}

/* ---------- Word ---------- */
let AP_DOCX_ASSETS=null;
async function apDocx(fy, book, filename){
  if(!window.html2canvas) await loadScript(H2C_URL);
  // ภาพผังโครงสร้าง + โลโก้ สำหรับใส่ในไฟล์ Word
  const host=document.createElement('div'); host.className='pdfhost'; host.innerHTML=`<div class="paper pg wpage" style="width:${794-5*CM}px;padding:0">${apOrgHTML()}</div>`; document.body.appendChild(host);
  try{ await document.fonts.ready; }catch(e){}
  const cv=await html2canvas(host.firstElementChild,{scale:2,backgroundColor:'#ffffff',logging:false}); host.remove();
  const org=new Uint8Array(await (await fetch(cv.toDataURL('image/png'))).arrayBuffer());
  let logo=null; try{ logo=new Uint8Array(await (await fetch('logo.png')).arrayBuffer()); }catch(e){}
  AP_DOCX_ASSETS={org,orgW:cv.width/2,orgH:cv.height/2,logo};
  const tocRows=[{k:'c',t:'สารบัญ',b:true,sz:20},{k:'aptochead'},
    ...book.front.flatMap(s=>s.blocks).filter(b=>b.k==='tocmark').map(b=>({k:'aptocrow',t:b.t,lv:b.lv,id:b.id})),
    {k:'aptocrow',t:'สารบัญ',lv:0,id:'aptoc-toc'},
    ...book.body.flatMap(s=>s.blocks.flatMap(b=>b.k==='group'?b.blocks:[b])).filter(b=>b.k==='tocmark').map(b=>({k:'aptocrow',t:b.t,lv:b.lv,id:b.id}))];
  const join=secs=>secs.flatMap((s,i)=>i?[{k:'pbreak'},...s.blocks]:s.blocks);
  const secs=[{blocks:book.cover,m:apM(),kind:'cover'},
    {blocks:[...join(book.front),{k:'pbreak'},{k:'tocmark',t:'สารบัญ',lv:0,id:'aptoc-toc'},...tocRows],m:apM(),kind:'front'},
    {blocks:join(book.body),m:apM(),kind:'body'}];
  await wrDocx({}, filename, {secs, features:{updateFields:true},
    pageProps:sec=>sec.kind==='cover'?{}:{pageNumbers:{start:1,formatType:sec.kind==='front'?window.docx.NumberFormat.THAI_LETTERS:window.docx.NumberFormat.DECIMAL}},
    secProps:(sec,{D,R,F})=>sec.kind==='cover'?{headers:{default:new D.Header({children:[new D.Paragraph({children:[]})]})}}:
      {headers:{default:new D.Header({children:[new D.Paragraph({alignment:D.AlignmentType.RIGHT,children:[R(`${book.head||'แผนปฏิบัติการประจำปี พ.ศ.'+fy}  `,{sz:28}),R('▌',{sz:28,color:'38A169'}),new D.TextRun({children:['  ',D.PageNumber.CURRENT],font:F,size:28})]})]})}}});
}
function apDocxBlock(b,{D,R,para,tw,AL,cwid,ch}){
  const A=AP_DOCX_ASSETS||{};
  switch(b.k){
    case 'chap': ch.push(para([R(b.n,{b:1,sz:40})],{al:D.AlignmentType.CENTER,kn:1,pb:true})); b.t.split('\n').forEach((t,i,a)=>ch.push(para([R(t,{b:1,sz:40})],{al:D.AlignmentType.CENTER,kn:1,after:i===a.length-1?160:0}))); break;
    case 'orgchart': if(A.org){ const w=Math.min(600,A.orgW), h=Math.round(A.orgH*w/A.orgW); ch.push(new D.Paragraph({alignment:D.AlignmentType.CENTER,children:[new D.ImageRun({data:A.org,transformation:{width:w,height:h}})]})); } break;
    case 'apright': b.lines.forEach(l=>ch.push(para([R(l)],{al:D.AlignmentType.CENTER,left:tw(7)}))); break;
    case 'aptochead': ch.push(para([R('\tหน้า',{b:1})],{tabs:[{type:D.TabStopType.RIGHT,position:cwid}]})); break;
    case 'aptocrow': ch.push(para([R(b.t,{b:b.lv===0}),R('\t'),...(b.id?[new D.PageReference(b.id)]:[R(b.pg||'')])],{left:tw(0.6*b.lv),tabs:[{type:D.TabStopType.RIGHT,position:cwid,leader:'dot'}]})); break;
    case 'apimgs': {
      const NB={style:D.BorderStyle.NONE,size:0,color:'FFFFFF'};
      const cw=Math.floor((cwid/15-12)/2); // พิกเซลต่อรูป (2 รูปต่อแถว)
      const cell=ph=>{ const bin=atob(String(ph.data).split(',')[1]||''); const u=new Uint8Array(bin.length); for(let i=0;i<bin.length;i++) u[i]=bin.charCodeAt(i);
        const w=Math.min(cw,ph.w||cw), h=Math.min(Math.round(w*(ph.h||3)/(ph.w||4)),200), w2=Math.round(h*(ph.w||4)/(ph.h||3));
        return new D.TableCell({borders:{top:NB,bottom:NB,left:NB,right:NB},children:[new D.Paragraph({alignment:D.AlignmentType.CENTER,children:[new D.ImageRun({data:u,transformation:{width:w2,height:h}})]}),
          ...(ph.caption?[para([R(ph.caption,{sz:28})],{al:D.AlignmentType.CENTER})]:[])]}); };
      const rows=[]; for(let i=0;i<b.items.length;i+=2){ const a=b.items.slice(i,i+2); rows.push(new D.TableRow({cantSplit:true,children:[cell(a[0]), a[1]?cell(a[1]):new D.TableCell({borders:{top:NB,bottom:NB,left:NB,right:NB},children:[new D.Paragraph({children:[]})]})]})); }
      ch.push(new D.Table({width:{size:cwid,type:D.WidthType.DXA},columnWidths:[Math.floor(cwid/2),Math.floor(cwid/2)],rows}));
      break; }
    case 'apcover':
      for(let i=0;i<2;i++) ch.push(para([R('')]));
      if(A.logo) ch.push(new D.Paragraph({alignment:D.AlignmentType.CENTER,children:[new D.ImageRun({data:A.logo,transformation:{width:170,height:170}})]}));
      for(let i=0;i<3;i++) ch.push(para([R('')]));
      (b.title||['แผนปฏิบัติการประจำปีงบประมาณ','พ.ศ. '+b.fy]).forEach(t=>ch.push(para([R(t,{b:1,sz:64})],{al:D.AlignmentType.CENTER})));
      for(let i=0;i<6;i++) ch.push(para([R('')]));
      ch.push(para([R(b.org,{b:1,sz:44})],{al:D.AlignmentType.CENTER}),para([R('สำนักงานส่งเสริมการเรียนรู้ประจำจังหวัดเชียงราย',{b:1,sz:40})],{al:D.AlignmentType.CENTER}),para([R('กรมส่งเสริมการเรียนรู้ กระทรวงศึกษาธิการ',{b:1,sz:40})],{al:D.AlignmentType.CENTER}));
      break;
  }
}

/* ---------- หน้าเมนู ---------- */
async function renderPlan(){
  const all=await S.store.listProposals();
  try{ apSetData(await S.store.getPlanData()); }catch(e){ console.warn(e); apSetData(null); }
  const years=[...new Set([...yearList(await S.store.getYears().catch(()=>[]),[]),...all.map(p=>String(p.fy))])].filter(Boolean).sort().reverse();
  let fy=S.apFy||String(currentFY()); if(!years.includes(fy)) years.unshift(fy);
  const draw=()=>{
    const g=apGroups(all,fy), o=apLoadOpts(fy), n=AP_TYPES.reduce((a,[id])=>a+g[id].length,0);
    app.innerHTML=`<div class="row" style="margin-bottom:12px"><h1 style="margin:0">📘 แผนปฏิบัติการประจำปี</h1><span class="spacer"></span>
        ${isAdmin()?'<a class="btn ghost" href="#apdata">✏️ แก้ไขข้อมูลบทที่ 1–2</a>':''}<label class="small" style="margin:0">ปีงบประมาณ</label><select id="apFy" style="width:auto">${years.map(y=>`<option ${y===fy?'selected':''}>${esc(y)}</option>`).join('')}</select></div>
      <p class="muted" style="margin-top:0">รวมเล่มตามแบบของ สกร.ระดับอำเภอเทิง — บทที่ 1, 2, 4 ใช้ข้อมูลตามแบบเดิม · บทที่ 3 ดึงจากโครงการที่เขียนในเมนู “📝 เขียนโครงการ” ของปีงบประมาณนี้</p>
      <div class="card"><h3 style="margin-top:0">บทที่ 3 — โครงการที่จะรวมในเล่ม (${n} โครงการ)</h3>
        ${AP_TYPES.map(([id,name])=>`<div style="margin:8px 0"><b>${esc(name)}</b> <span class="pill${g[id].length?'':' off'}">${g[id].length} โครงการ</span>
          ${g[id].length?`<ol style="margin:4px 0 0">${g[id].map(p=>`<li><a href="#write-${esc(p.id)}">${esc(wrFull(p.name))}</a> <span class="muted small">${esc(wrRange(p.start,p.end)||'ยังไม่กำหนดวัน')} · ${wrMoney(wrTotal(p))} บาท</span></li>`).join('')}</ol>`:''}</div>`).join('')}
        <div class="muted small">เรียงตามวันเริ่มโครงการ · เพิ่ม/แก้ไขโครงการได้ที่เมนู “เขียนโครงการ” (เลือกปีงบประมาณและประเภทโครงการให้ถูกต้อง)</div></div>
      <div class="card"><h3 style="margin-top:0">ข้อมูลหน้าอนุมัติและคำนำ</h3>
        <div class="grid g2"><div><label>ผู้ขออนุมัติใช้ (ผู้อำนวยการ)</label><input id="apDir" value="${esc(o.dirName)}"></div><div><label>ตำแหน่ง</label><input id="apDirPos" value="${esc(o.dirPos)}"></div>
          <div><label>ผู้เห็นชอบ/อนุมัติ</label><input id="apAppr" value="${esc(o.apprName)}" placeholder="(เว้นว่างได้)"></div><div><label>ตำแหน่ง</label><input id="apApprPos" value="${esc(o.apprPos)}" placeholder="(เว้นว่างได้)"></div></div>
        <label>คำนำ <span class="hint">(ขึ้นบรรทัดใหม่ = ย่อหน้าใหม่)</span></label><textarea id="apPre" rows="8">${esc(o.preface)}</textarea>
        <div class="row" style="margin-top:6px"><button class="btn ghost sm" id="apResetPre">คืนค่าคำนำเริ่มต้น</button></div></div>
      <div class="row end" style="margin:10px 0"><button class="btn" id="apPdf">📄 สร้างเล่ม PDF (ดู/พิมพ์)</button><button class="btn ghost" id="apDoc">⬇ Word (.docx)</button></div>
      <div id="apOut"></div>`;
    const opts=()=>{ const v={preface:$('#apPre').value,dirName:$('#apDir').value,dirPos:$('#apDirPos').value,apprName:$('#apAppr').value,apprPos:$('#apApprPos').value}; apSaveOpts(fy,v); return v; };
    $('#apFy').onchange=e=>{ fy=S.apFy=e.target.value; draw(); };
    $('#apResetPre').onclick=()=>{ $('#apPre').value=apDefaultPreface(fy,S.settings.org||'ศูนย์ส่งเสริมการเรียนรู้ระดับอำเภอเทิง'); opts(); };
    ['#apPre','#apDir','#apDirPos','#apAppr','#apApprPos'].forEach(s=>$(s).onchange=opts);
    $('#apPdf').onclick=async e=>{ const btn=e.target; btn.disabled=true; const out=$('#apOut');
      out.innerHTML='<div class="pdfview"><div class="empty" id="apMsg">กำลังจัดหน้า…</div></div>';
      try{ const res=await apBuildPdf(fy, apBook(fy,apGroups(all,fy),opts()), (i,n)=>{ const m=$('#apMsg'); if(m) m.textContent=`กำลังสร้าง PDF… หน้า ${i} / ${n}`; });
        out.innerHTML=`<div class="row noprint" style="margin:8px 0"><span class="muted small">แผนปฏิบัติการประจำปี พ.ศ. ${esc(fy)} · ${res.imgs.length} หน้า</span><span class="spacer"></span>
            <button class="btn" id="apPrt">🖨 พิมพ์</button><button class="btn" id="apDl">⬇ ดาวน์โหลด PDF</button></div>
          <div class="pdfview">${res.imgs.map((u,i)=>`<img class="pvpage" src="${u}" alt="หน้า ${i+1}" loading="lazy">`).join('')}</div>`;
        $('#apPrt').onclick=()=>printPdfBlob(res.blob); $('#apDl').onclick=()=>download(res.blob,`แผนปฏิบัติการประจำปี_${fy}.pdf`);
        out.scrollIntoView({behavior:'smooth'}); }
      catch(err){ console.error(err); out.innerHTML=`<div class="card"><p class="err">สร้าง PDF ไม่สำเร็จ: ${esc(err.message)}</p></div>`; }
      btn.disabled=false; };
    $('#apDoc').onclick=async e=>{ const btn=e.target; btn.disabled=true; btn.textContent='กำลังสร้างไฟล์…';
      try{ await apDocx(fy, apBook(fy,apGroups(all,fy),opts()), `แผนปฏิบัติการประจำปี_${fy}`); }catch(err){ console.error(err); toast('สร้างไฟล์ไม่สำเร็จ: '+err.message); }
      btn.disabled=false; btn.textContent='⬇ Word (.docx)'; };
  };
  draw();
}

/* ------------------------------------------------------------------ */
/* หน้าแก้ไขข้อมูลบทที่ 1–2 (เฉพาะแอดมิน)                               */
/* ------------------------------------------------------------------ */
const AP_GRIDS=[
  ['execs','3. ทำเนียบผู้บริหาร',[['ชื่อ – สกุล',30],['ระยะเวลาดำรงตำแหน่ง',40]]],
  ['staff','4. ข้อมูลบุคลากร',[['ชื่อ - สกุล (มีคำนำหน้า)',30],['ตำแหน่ง/วิทยฐานะ',18],['วุฒิการศึกษา',14],['สาขา',18]],'ตาราง 4.1 (จำนวนตามวุฒิ/เพศ) ระบบนับให้เองจากคำนำหน้าชื่อ (นาย = ชาย, นาง/นางสาว = หญิง) และวุฒิการศึกษา'],
  ['tambon','5. กลุ่มเป้าหมายผู้รับบริการ (ประชากรรายตำบล)',[['ตำบล',16],['จำนวนหมู่บ้าน',8,'n'],['ชาย',9,'n'],['หญิง',9,'n']],'ยอดรวมและจำนวนตำบล/หมู่บ้านในย่อหน้า ระบบคำนวณให้เอง'],
  ['rooms','6. จำนวนผู้เรียนคุณวุฒิตามระดับ (ห้องเรียน)',[['ห้องเรียน (ศกร./ศรช./ศศช.)',22],['ที่ตั้ง',32],['ครูผู้รับผิดชอบ',20],['ชาย',6,'n'],['หญิง',6,'n']],'จำนวนห้องเรียน จำนวน ศกร./ศรช./ศศช. และจำนวนผู้เรียนรวม ระบบนับให้เอง (นับประเภทจากชื่อห้องเรียน)'],
  ['sources','7. แหล่งเรียนรู้',[['ชื่อแหล่งเรียนรู้',30],['ที่ตั้ง',36],['ผู้ดูแล',18]]],
  ['reading','7. แหล่งส่งเสริมการอ่านและการเรียนรู้',[['ชื่อ',30],['ที่ตั้ง',30],['ผู้ดูแล',18]]],
  ['network','8. ภาคีเครือข่าย',[['รายชื่อภาคีเครือข่าย',28],['ที่ตั้ง/ที่อยู่',28],['บทบาทการมีส่วนร่วม',28]]],
  ['wisdom','9. ผู้ชำนาญการในภูมิปัญญาท้องถิ่น',[['รายชื่อ',22],['ความชำนาญ',22],['ที่อยู่/เบอร์โทรศัพท์',36]]]];
function apGridHTML(key,cols,rows){
  return `<div style="overflow:auto"><table class="t wedt apgrid" data-grid="${key}"><thead><tr><th style="width:34px">ที่</th>${cols.map(c=>`<th style="min-width:${c[1]*6}px">${esc(c[0])}</th>`).join('')}<th style="width:96px"></th></tr></thead><tbody>
    ${rows.map((r,i)=>`<tr><td class="c">${i+1}</td>${cols.map((c,j)=>`<td>${c[2]==='n'?`<input inputmode="numeric" data-c="${j}" value="${esc(r[j]??'')}">`:`<textarea rows="1" data-c="${j}">${esc(r[j]??'')}</textarea>`}</td>`).join('')}
      <td style="white-space:nowrap"><button type="button" class="btn ghost sm" data-mv="-1" title="เลื่อนขึ้น">↑</button><button type="button" class="btn ghost sm" data-mv="1" title="เลื่อนลง">↓</button><button type="button" class="btn ghost sm danger" data-del title="ลบแถว">✕</button></td></tr>`).join('')}
    </tbody></table></div><button type="button" class="btn ghost sm" data-addrow="${key}">+ เพิ่มแถว</button>`;
}
async function renderPlanData(){
  if(!isAdmin()){ app.innerHTML='<div class="card empty">เฉพาะแอดมินเท่านั้นที่แก้ไขข้อมูลส่วนนี้ได้</div>'; return; }
  let saved=null; try{ saved=await S.store.getPlanData(); }catch(e){}
  apSetData(saved);
  const D=JSON.parse(JSON.stringify(AP_D));
  const lines=a=>esc((a||[]).join('\n'));
  app.innerHTML=`<div id="apdroot">
    <div class="row" style="margin-bottom:10px"><a class="backbtn" href="#aplan">← แผนปฏิบัติการประจำปี</a><span class="spacer"></span>
      <button class="btn ghost" id="apdReset">คืนค่าตามไฟล์ต้นฉบับ</button><button class="btn" id="apdSave">💾 บันทึก</button></div>
    <h1 style="margin-top:0">✏️ แก้ไขข้อมูลบทที่ 1–2</h1>
    <p class="muted" style="margin-top:0">ข้อมูลนี้ใช้กับแผนปฏิบัติการประจำปีทุกปีงบประมาณ · ลำดับที่และยอดรวมในตาราง ระบบใส่ให้อัตโนมัติ · ${saved?'กำลังใช้ข้อมูลที่แก้ไขแล้ว':'ยังใช้ข้อมูลตามไฟล์ต้นฉบับ'}</p>
    <details class="wpick" open><summary>ข้อมูลทั่วไปของสถานศึกษา และหลักสูตร</summary><div class="wpl">
      <label>ย่อหน้าแรกของบทที่ 1 (ที่ตั้ง โทรศัพท์ เว็บไซต์)</label><textarea id="apdInfo" rows="3">${esc(D.info)}</textarea>
      <label style="font-weight:400"><input type="checkbox" id="apd2551" ${D.curr2551?'checked':''}> หลักสูตรการศึกษานอกระบบระดับการศึกษาขั้นพื้นฐาน พ.ศ. 2551</label>
      <label style="font-weight:400"><input type="checkbox" id="apd2567" ${D.curr2567?'checked':''}> หลักสูตรส่งเสริมการเรียนรู้เพื่อคุณวุฒิตามระดับการศึกษาขั้นพื้นฐาน พุทธศักราช 2567</label></div></details>
    <details class="wpick"><summary>2. โครงสร้างการบริหารงาน</summary><div class="wpl"><div class="grid g2">
      <div><label>กลุ่มอำนวยการ <span class="hint">(บรรทัดละ 1 งาน)</span></label><textarea id="apdOrgA" rows="12">${lines(D.orgAdmin)}</textarea></div>
      <div><label>กลุ่มจัดการเรียนรู้ <span class="hint">(บรรทัดละ 1 งาน · ขึ้นต้นด้วย * = งานย่อย)</span></label><textarea id="apdOrgL" rows="12">${lines(D.orgLearn)}</textarea></div></div></div></details>
    ${AP_GRIDS.map(([k,t,cols,note])=>`<details class="wpick"${k==='staff'||k==='rooms'?' open':''}><summary>${esc(t)} <span class="pill" data-cnt="${k}">${D[k].length} รายการ</span></summary><div class="wpl">
      ${note?`<div class="note small" style="margin-bottom:6px">💡 ${esc(note)}</div>`:''}${k==='tambon'?`<label>แหล่งที่มาของข้อมูล</label><input id="apdPopSrc" value="${esc(D.popSource||'')}">`:''}
      <div data-gw="${k}">${apGridHTML(k,cols,D[k])}</div></div></details>`).join('')}
    <details class="wpick"><summary>บทที่ 2 ปรัชญา วิสัยทัศน์ พันธกิจ</summary><div class="wpl">
      <label>ปรัชญาสถานศึกษา</label><input id="apdPhil" value="${esc(D.philosophy)}">
      <label>วิสัยทัศน์</label><textarea id="apdVis" rows="2">${esc(D.vision)}</textarea>
      <label>พันธกิจ <span class="hint">(บรรทัดละ 1 ข้อ · ใช้เป็นข้อ 1–7 ในภารกิจของบทที่ 1 ด้วย)</span></label><textarea id="apdMis" rows="9">${lines(D.mission)}</textarea></div></details>
    <div class="row end" style="margin:14px 0 30px"><button class="btn" id="apdSave2">💾 บันทึก</button></div></div>`;
  const root=$('#apdroot');
  const collect=()=>{
    const d={info:$('#apdInfo').value.trim(),curr2551:$('#apd2551').checked,curr2567:$('#apd2567').checked,
      orgAdmin:wrLinesOf($('#apdOrgA').value),orgLearn:wrLinesOf($('#apdOrgL').value),popSource:($('#apdPopSrc')?.value||'').trim(),
      philosophy:$('#apdPhil').value.trim(),vision:$('#apdVis').value.trim(),mission:wrLinesOf($('#apdMis').value)};
    for(const [k,,cols] of AP_GRIDS) d[k]=[...root.querySelectorAll(`table[data-grid="${k}"] tbody tr`)].map(tr=>cols.map((c,j)=>tr.querySelector(`[data-c="${j}"]`).value.trim())).filter(r=>r.some(Boolean));
    return d; };
  const redraw=(k,rows)=>{ const g=AP_GRIDS.find(x=>x[0]===k); root.querySelector(`[data-gw="${k}"]`).innerHTML=apGridHTML(k,g[2],rows); const c=root.querySelector(`[data-cnt="${k}"]`); if(c) c.textContent=rows.length+' รายการ'; };
  const rowsOf=k=>{ const g=AP_GRIDS.find(x=>x[0]===k); return [...root.querySelectorAll(`table[data-grid="${k}"] tbody tr`)].map(tr=>g[2].map((c,j)=>tr.querySelector(`[data-c="${j}"]`).value)); };
  root.addEventListener('click',e=>{ const b=e.target.closest('button'); if(!b) return;
    if(b.dataset.addrow){ const k=b.dataset.addrow, g=AP_GRIDS.find(x=>x[0]===k); const rows=rowsOf(k); rows.push(g[2].map(()=>'')); redraw(k,rows);
      const trs=root.querySelectorAll(`table[data-grid="${k}"] tbody tr`); trs[trs.length-1]?.querySelector('[data-c="0"]')?.focus(); return; }
    const tr=b.closest('tr'), tb=b.closest('table'); if(!tr||!tb) return; const k=tb.dataset.grid, i=[...tr.parentNode.children].indexOf(tr), rows=rowsOf(k);
    if('del' in b.dataset){ rows.splice(i,1); redraw(k,rows); }
    if(b.dataset.mv){ const j=i+(+b.dataset.mv); if(j<0||j>=rows.length) return; [rows[i],rows[j]]=[rows[j],rows[i]]; redraw(k,rows); }
  });
  const save=async()=>{ const d=collect(); try{ await S.store.savePlanData(d); apSetData(d); toast('บันทึกข้อมูลบทที่ 1–2 แล้ว'); }catch(err){ toast('บันทึกไม่สำเร็จ: '+err.message); } };
  $('#apdSave').onclick=$('#apdSave2').onclick=save;
  $('#apdReset').onclick=async()=>{ if(!await ask('คืนค่าข้อมูลบทที่ 1–2 ตามไฟล์ต้นฉบับ? (ข้อมูลที่แก้ไว้จะหายไป)','คืนค่า')) return;
    try{ await S.store.savePlanData(null); }catch(e){} renderPlanData(); };
}
