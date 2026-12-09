// IndexedDB holds public question data only. Session and admin state never enter it.
const bankCache = (() => {
  const keys = ['classes','subjects','chapters','topics','questions','boards','sources'];
  let snapshot, endpoint, ticket = 0;
  const db = new Promise(resolve => {
    try {
      const req = indexedDB.open('qbp-public-bank-v1',1);
      req.onupgradeneeded = () => req.result.createObjectStore('banks');
      req.onsuccess = () => resolve(req.result);
      req.onerror = req.onblocked = () => resolve(null);
    } catch { resolve(null); }
  });
  async function load(url) {
    const database = await db;
    if (!database) return;
    return new Promise(resolve => {
      const req = database.transaction('banks').objectStore('banks').get(url);
      req.onerror = () => resolve();
      req.onsuccess = () => {
        if (req.result) { endpoint=url; snapshot=req.result; }
        resolve(req.result && structuredClone(req.result.data));
      };
    });
  }
  async function refresh(url, fetchData) {
    const sequence = ++ticket;
    const old = endpoint === url ? snapshot : null;
    const response = await fetchData({protocol:1, blocks:old?.blocks || []});
    if (sequence !== ticket) throw Error('Superseded sync');
    const delta = response.delta;
    if (delta) {
      const questions = [];
      delta.blocks.forEach((hash,i) => {
        const rows = delta.changes[i] || (old?.blocks[i] === hash && old.data.questions.slice(i*256,(i+1)*256));
        if (!Array.isArray(rows)) throw Error('Invalid question block');
        questions.push(...rows);
      });
      response.data.questions = questions;
    }
    if (!Array.isArray(response.data?.questions)) throw Error('Invalid question database');
    const data = Object.fromEntries(keys.filter(k=>Array.isArray(response.data[k])).map(k=>[k,response.data[k]]));
    endpoint=url;
    snapshot={data:structuredClone(data),blocks:delta?.blocks || []};
    const database=await db;
    if (database && sequence===ticket) {
      try { database.transaction('banks','readwrite').objectStore('banks').put(snapshot,url); } catch {}
    }
    return response;
  }
  return {load,refresh};
})();

;
/* Native OOXML exporter. No external ZIP or Word service required. */
const QbpDocx=(()=>{
const enc=new TextEncoder(), xml=s=>String(s??'').replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g,'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&apos;'}[c]));
function zip(files){const chunks=[],central=[];let offset=0;const crc=b=>{let c=-1;for(const x of b){c^=x;for(let j=0;j<8;j++)c=(c>>>1)^((c&1)?0xedb88320:0);}return(c^-1)>>>0;};const hdr=(n)=>{const b=new Uint8Array(n);const v=new DataView(b.buffer);return {b,u:(o,x)=>v.setUint16(o,x,true),d:(o,x)=>v.setUint32(o,x,true)};};for(const [name,value] of Object.entries(files)){const n=enc.encode(name),b=typeof value==='string'?enc.encode(value):value,c=crc(b),h=hdr(30),z=hdr(46);h.d(0,0x04034b50);h.u(4,20);h.d(14,c);h.d(18,b.length);h.d(22,b.length);h.u(26,n.length);z.d(0,0x02014b50);z.u(4,20);z.u(6,20);z.d(16,c);z.d(20,b.length);z.d(24,b.length);z.u(28,n.length);z.d(42,offset);chunks.push(h.b,n,b);central.push(z.b,n);offset+=30+n.length+b.length;}const e=hdr(22);e.d(0,0x06054b50);e.u(8,Object.keys(files).length);e.u(10,Object.keys(files).length);e.d(12,central.reduce((n,b)=>n+b.length,0));e.d(16,offset);return new Blob([...chunks,...central,e.b],{type:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'});}
function build(pages,o){const font=xml(o.font.split(',')[0].replace(/['"]/g,'')),sz=Math.round(o.size*2),color=x=>/^#[0-9a-f]{6}$/i.test(String(x||'').trim())?String(x||'').trim().slice(1):'111111';const dim=x=>Math.round(parseFloat(x)*(x.includes('mm')?56.6929:x.includes('cm')?566.929:1440));const [w,h]=o.dimensions.map(dim);const width=w-1360;const run=(t,b=false,c='111111',size=sz)=>`<w:r><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/><w:sz w:val="${size}"/><w:szCs w:val="${size}"/><w:color w:val="${c}"/>${b?'<w:b/><w:bCs/>':''}</w:rPr>${String(t).split('\n').map((v,i)=>(i?'<w:br/>':'')+`<w:t xml:space="preserve">${xml(v)}</w:t>`).join('')}</w:r>`;const para=(r,align='left',keep=false,border=false)=>`<w:p><w:pPr><w:jc w:val="${['left','right','center','both'].includes(align)?align:'left'}"/><w:spacing w:after="60"/>${keep?'<w:keepNext/>':''}<w:keepLines/>${border?'<w:pBdr>'+['top','left','bottom','right'].map(k=>`<w:${k} w:val="single" w:sz="4" w:space="2" w:color="AAAAAA"/>`).join('')+'</w:pBdr>':''}</w:pPr>${r}</w:p>`;const txt=n=>{if(!n)return '';if(n.dataset?.raw!==undefined)return n.dataset.raw;return n.textContent||'';};const table=(rows,n,border=false,columns=false)=>`<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="fixed"/>${columns?'<w:tblBorders><w:insideV w:val="single" w:sz="4" w:color="777777"/></w:tblBorders>':''}${border?'<w:tblBorders>'+['top','left','bottom','right','insideH','insideV'].map(x=>`<w:${x} w:val="single" w:sz="4" w:color="555555"/>`).join('')+'</w:tblBorders>':''}</w:tblPr><w:tblGrid>${Array.from({length:n},()=>`<w:gridCol w:w="${Math.floor(width/n)}"/>`).join('')}</w:tblGrid>${rows.map(row=>`<w:tr><w:trPr>${columns?'':'<w:cantSplit/>'}</w:trPr>${row.map(c=>`<w:tc><w:tcPr><w:tcW w:w="${Math.floor(5000/n)}" w:type="pct"/></w:tcPr>${c||'<w:p/>'}</w:tc>`).join('')}</w:tr>`).join('')}</w:tbl>`;
const sect=(cols=1,type='continuous')=>`<w:sectPr><w:type w:val="${type}"/><w:pgSz w:w="${w}" w:h="${h}"${w>h?' w:orient="landscape"':''}/><w:pgMar w:top="680" w:right="680" w:bottom="680" w:left="680" w:header="300" w:footer="300" w:gutter="0"/><w:cols w:num="${cols}" w:space="360"/></w:sectPr>`;const section=(cols,type)=>`<w:p><w:pPr>${sect(cols,type)}</w:pPr></w:p>`;let body='',cols=1;const change=(n,type='continuous')=>{body+=section(cols,type);cols=n;};
for(let pi=0;pi<pages.length;pi++){const p=pages[pi];if(pi){if(cols!==1)change(1);body+='<w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>';}const head=p.querySelector('.paperhead');if(head){for(const el of head.children){if(el.tagName==='IMG')continue;const t=el.classList.contains('paper-meta-row')?[...el.children].map(txt).join('     '):txt(el);body+=para(run(t,el.matches('h2,h3,.paper-set-number'),'111111',el.tagName==='H2'?32:el.tagName==='H3'?25:sz),el.classList.contains('paper-set-number')?'right':'center',true);}}const title=p.querySelector('.set-title');if(title)body+=para(run(txt(title),true),'center',true);for(const b of p.querySelectorAll('.paperbody')){const n=Number(b.style.columnCount)||1;const start=body.length, blocks=[];for(const el of b.children){if(el.classList.contains('page-break-marker')){body+='<w:p><w:r><w:br w:type="page"/></w:r></w:p>';continue;}if(!el.classList.contains('qblock')){body+=para(run(txt(el),true),'center',true);continue;}const blockStart=body.length;const q=el.querySelector('.qtitle'),serial=q?.querySelector('.q-serial-num'),stem=q?.querySelector('[data-raw]');const marks=el.querySelector(':scope > [data-mark-kind]');const markVisible=marks&&!p.classList.contains('hide-'+marks.dataset.markKind+'-marks');const opts=[...el.querySelectorAll('.mcq-opt-cell')],subs=[...el.querySelectorAll('.subqs > div')],ex=el.querySelector('.paper-explanation');body+=para(run(txt(serial)+' ',o.serialBold,color(o.questionColor))+run(txt(stem),o.questionBold,color(o.questionColor))+(markVisible?run(' '+txt(marks)):''),b.style.textAlign==='justify'?'both':b.style.textAlign,!!(opts.length||subs.length||ex));const image=el.querySelector('img');if(image)body+=para(run('[চিত্র: '+(image.alt||'মূল প্রিভিউ দেখুন')+']'), 'left',true);const nc=el.querySelector('.opts.stacked')?1:2;for(let i=0;i<opts.length;i+=nc){const line=opts.slice(i,i+nc).map(v=>{const raw=v.querySelector('[data-raw]');return txt(v.querySelector('b'))+' '+txt(raw)+(v.textContent.trim().endsWith('✓')?' ✓':'');});body+=para(run(line.join('     '),false,color(o.optionColor)), 'left',i+nc<opts.length||!!ex);}for(let i=0;i<subs.length;i++){const v=subs[i];body+=para(run(txt(v.querySelector('b'))+' ',true)+run(txt(v.querySelector('[data-raw]'))+' '+txt(v.querySelector('[data-mark-kind]'))),'left',i<subs.length-1||!!ex);}if(ex)body+=para(run(txt(ex),false,color(o.questionColor),Math.round(sz*.85)),'left',false,true);blocks.push(body.slice(blockStart));}if(n>1&&blocks.length===b.children.length){body=body.slice(0,start);const per=Math.ceil(blocks.length/n);body+=table([Array.from({length:n},(_,i)=>blocks.slice(i*per,(i+1)*per).join(''))],n,false,true);}}const keys=[...p.querySelectorAll('.set-key,.answer-key-table')];if(keys.length){if(cols!==1)change(1);for(const t of keys){const label=t.parentElement.querySelector('h4,h3');if(label)body+=para(run(txt(label),true),'left',true);const rows=[...t.rows].map(r=>[...r.cells].map(c=>para(run(txt(c),false,'111111',20),'center')));if(rows.length)body+=table(rows,Math.max(...rows.map(r=>r.length)),true);}}}body+=sect(cols);const files={'[Content_Types].xml':'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>','_rels/.rels':'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>','word/document.xml':`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`};return zip(files);}
return {build,save:async(pages,o)=>{const blob=build(pages,o),a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download='Question_Paper_All_Sets.docx';a.click();setTimeout(()=>URL.revokeObjectURL(a.href),3000);}};})();

;
console.info("QBP 5.4 refresh fix 3 loaded");
const $ = id => document.getElementById(id);
const storage = (() => { try { const s = window.localStorage; s.getItem("qbp_api"); return s; } catch (_) { const m = new Map(); return {getItem:k=>m.get(k)??null,setItem:(k,v)=>m.set(k,String(v)),removeItem:k=>m.delete(k)}; } })();
const DEFAULT_API_URL = "https://script.google.com/macros/s/AKfycbyOGKtncWsFw4azbe3UI3-jx_8wev55my3ueea1I5wrkeU_4wuLw0NPoBXQZARqGYb9/exec"; // Paste your deployed Google Apps Script /exec URL here.

const S = {
  api: (DEFAULT_API_URL || storage.getItem("qbp_api") || "").trim(),
  lang: storage.getItem("qbp_lang") || "bn",
  generalFont: storage.getItem("qbp_general_font") || "'Kalpurush', 'Hind Siliguri', 'Inter', system-ui, sans-serif",
  generalFontSize: storage.getItem("qbp_general_font_size") || "16px",
  isAdmin: false,
  token: "",
  sheetAdminPass: "",
  classes: [], subjects: [], chapters: [], topics: [],
  questions: [], pendingQuestions: [], leaderboard: [], adminLoginLogs: [],
  boards: [], sources: [], papers: [], uploadLogs: [],
  tab: "classes",
  viewMode: "table",
  selectedIds: new Set(),
  manualSelectedIds: new Set(),
  duplicateIdsToRemove: [],
  drill: { classId: null, subjectId: null, chapterId: null, type: null },
  pendingBulk: { rows: [], type: "MCQ", isPolyBulk: false, fileName: "" },
  paperMode: "CQ_MCQ",
  showAnswerSheet: false,
  paperQuestions: [],
  manualBreaks: new Set(),
  paperLogo: "",
  replacingIndex: null,
  mock: { candidateName: "", chapterLabel: "", questions: [], answers: {}, secondsLeft: 0, timerId: null }
};

const PUBLIC_VIEWS = ["developer", "dashboard", "bank", "mocktest", "paper"];
const TYPES = ["MCQ", "CQ", "Short Question", "Broad Question", "Image-based Question"];
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));

function normKey(v) {
  return String(v ?? "").trim().toLowerCase().replace(/\s+/g, " ");
}

function makeSlugId(prefix, label) {
  const clean = String(label ?? "")
    .trim()
    .toLowerCase()
    .replace(/[^\p{L}\p{N}]+/gu, "_")
    .replace(/^_+|_+$/g, "");
  return `${prefix}_${clean || Math.random().toString(36).slice(2, 8)}`;
}

/* AUTO-SYNC ACADEMIC DROPDOWNS & OPTIONS FROM ANY QUESTION/SHEET FIELDS */
function hydrateQuestionsAndAcademicAuto() {
  if (!Array.isArray(S.classes)) S.classes = [];
  if (!Array.isArray(S.subjects)) S.subjects = [];
  if (!Array.isArray(S.chapters)) S.chapters = [];
  if (!Array.isArray(S.topics)) S.topics = [];
  if (!Array.isArray(S.boards)) S.boards = [];
  if (!Array.isArray(S.questions)) S.questions = [];
  for (const key of ["classes", "subjects", "chapters", "topics", "boards"]) {
    S[key] = S[key].filter(x => x && typeof x === "object").map(x => ({...x, name: String(x.name ?? "")}));
  }

  const ensureClass = (rawId, rawName) => {
    const cleanName = String(rawName ?? "").trim();
    const cleanId = String(rawId ?? "").trim();
    let found = S.classes.find(c =>
      (cleanId && (String(c.id) === cleanId || normKey(c.name) === normKey(cleanId))) ||
      (cleanName && (normKey(c.name) === normKey(cleanName) || String(c.id) === cleanName))
    );
    if (!found && (cleanName || cleanId)) {
      const nameVal = cleanName || cleanId;
      const idVal = cleanId && !normKey(cleanId).includes(" ") ? cleanId : makeSlugId("cls", nameVal);
      found = { id: idVal, name: nameVal, level: "", group: "" };
      S.classes.push(found);
    }
    return found;
  };

  const ensureSubject = (rawId, rawName, classId) => {
    const cleanName = String(rawName ?? "").trim();
    const cleanId = String(rawId ?? "").trim();
    let found = S.subjects.find(x => cleanId && String(x.id) === cleanId) || S.subjects.find(s =>
      (cleanId && (String(s.id) === cleanId || normKey(s.name) === normKey(cleanId))) ||
      (cleanName && (normKey(s.name) === normKey(cleanName) || String(s.id) === cleanName))
    );
    if (!found && (cleanName || cleanId)) {
      const nameVal = cleanName || cleanId;
      const idVal = cleanId && !normKey(cleanId).includes(" ") ? cleanId : makeSlugId("sub", nameVal);
      found = { id: idVal, name: nameVal, code: "", classId: classId || "", language: "" };
      S.subjects.push(found);
    } else if (found && classId && !found.classId) {
      found.classId = classId;
    }
    return found;
  };

  const ensureChapter = (rawId, rawName, subjectId, classId) => {
    const cleanName = String(rawName ?? "").trim();
    const cleanId = String(rawId ?? "").trim();
    let found = S.chapters.find(x => cleanId && String(x.id) === cleanId) || S.chapters.find(ch =>
      (cleanId && (String(ch.id) === cleanId || normKey(ch.name) === normKey(cleanId))) ||
      (cleanName && normKey(ch.name) === normKey(cleanName) && (!subjectId || !ch.subjectId || String(ch.subjectId) === String(subjectId)))
    );
    if (!found && (cleanName || cleanId)) {
      const nameVal = cleanName || cleanId;
      const idVal = cleanId && !normKey(cleanId).includes(" ") ? cleanId : makeSlugId("chap", `${subjectId || ""}_${nameVal}`);
      found = { id: idVal, name: nameVal, subjectId: subjectId || "", classId: classId || "", number: "" };
      S.chapters.push(found);
    } else if (found) {
      if (subjectId && !found.subjectId) found.subjectId = subjectId;
      if (classId && !found.classId) found.classId = classId;
    }
    return found;
  };

  const ensureTopic = (rawId, rawName, chapterId) => {
    const cleanName = String(rawName ?? "").trim();
    const cleanId = String(rawId ?? "").trim();
    if (!cleanName && !cleanId) return null;
    let found = S.topics.find(x => cleanId && String(x.id) === cleanId) || S.topics.find(tp =>
      (cleanId && (String(tp.id) === cleanId || normKey(tp.name) === normKey(cleanId))) ||
      (cleanName && normKey(tp.name) === normKey(cleanName))
    );
    if (!found) {
      const nameVal = cleanName || cleanId;
      const idVal = cleanId && !normKey(cleanId).includes(" ") ? cleanId : makeSlugId("top", nameVal);
      found = { id: idVal, name: nameVal, chapterId: chapterId || "" };
      S.topics.push(found);
    } else if (chapterId && !found.chapterId) {
      found.chapterId = chapterId;
    }
    return found;
  };

  S.boards = S.boards.filter(b=>!/[0-9০-৯]/.test(b.name));
  const ensureBoard = rawBoard => {
    const bName = String(rawBoard ?? "").trim();
    if(bName.includes(",")){bName.split(",").forEach(ensureBoard);return;}
    if (!bName) return;
    const exists = S.boards.some(b => normKey(b.name) === normKey(bName));
    if (!exists) {
      S.boards.push({ id: makeSlugId("brd", bName), name: bName, code: "" });
    }
  };

  S.questions = S.questions.map(q => {
    const item = { ...q };

    if (!item.text) {
      item.text = String(item.Question || item.question || item["Main Question"] || item.Main_Question || "").trim();
    }
    if (!item.type) {
      item.type = String(item.Type || item.type || (item["Option A"] || item["Option_A"] ? "MCQ" : item["Sub Question A"] ? "CQ" : "MCQ")).trim();
    }
    if (item.marks === undefined || item.marks === null || item.marks === "") {
      item.marks = Number(item.Marks || item.marks) || (item.type === "CQ" ? 10 : 1);
    }
    if (!item.difficulty) item.difficulty = String(item.Difficulty || item.difficulty || "Medium").trim();
    if (!item.board) item.board = String(item.Board || item.board || "").trim();
    if (!item.year) item.year = String(item.Year || item.year || "").trim();
    normalizeBoardRecord(item);
    if (!item.sourceType) item.sourceType = String(item.Source || item.source || item.sourceType || "Own Questions").trim();
    if (!item.language) item.language = String(item.Language || item.language || "Bangla").trim();
    if (!item.tags) item.tags = String(item.Tags || item.tags || "").trim();
    if (!item.explanation) item.explanation = String(item.Explanation || item.explanation || "").trim();

    if (!Array.isArray(item.options) || !item.options.length) {
      const rawAns = String(item["Right Answer"] || item["Correct Answer"] || item.rightAnswer || item.answer || "").trim().toUpperCase();
      const mapAns = rawAns === "ক" ? "A" : rawAns === "খ" ? "B" : rawAns === "গ" ? "C" : rawAns === "ঘ" ? "D" : rawAns;
      const optPairs = [
        ["A", item["Option A"] ?? item["Option_A"] ?? item.optA ?? item.opt_0],
        ["B", item["Option B"] ?? item["Option_B"] ?? item.optB ?? item.opt_1],
        ["C", item["Option C"] ?? item["Option_C"] ?? item.optC ?? item.opt_2],
        ["D", item["Option D"] ?? item["Option_D"] ?? item.optD ?? item.opt_3]
      ];
      const builtOpts = optPairs
        .map(([ltr, val]) => ({ text: String(val ?? "").trim(), correct: mapAns === ltr }))
        .filter(o => o.text);
      if (builtOpts.length) item.options = builtOpts;
    }

    const clsObj = ensureClass(item.classId, item.class || item.Class || item.className);
    if (clsObj) item.classId = clsObj.id;

    const subObj = ensureSubject(item.subjectId, item.subject || item.Subject || item.subjectName, item.classId);
    if (subObj) item.subjectId = subObj.id;

    const chapObj = ensureChapter(item.chapterId, item.chapter || item.Chapter || item.chapterName, item.subjectId, item.classId);
    if (chapObj) item.chapterId = chapObj.id;

    const topObj = ensureTopic(item.topicId, item.topic || item.Topic || item.topicName, item.chapterId);
    if (topObj) item.topicId = topObj.id;

    if (item.board) String(item.board).split(/[,;|]+/).forEach(ensureBoard);
    return item;
  });

  // Also hydrate any standalone Class/Subject/Chapter/Topic/Board entries from sheet arrays
  S.subjects.forEach(s => {
    const c = ensureClass(s.classId, s.class || s.Class || s.className);
    if (c && !s.classId) s.classId = c.id;
  });
  S.chapters.forEach(ch => {
    const c = ensureClass(ch.classId, ch.class || ch.Class || ch.className);
    if (c && !ch.classId) ch.classId = c.id;
    const s = ensureSubject(ch.subjectId, ch.subject || ch.Subject || ch.subjectName, ch.classId);
    if (s && !ch.subjectId) ch.subjectId = s.id;
  });
  S.topics.forEach(tp => {
    const ch = ensureChapter(tp.chapterId, tp.chapter || tp.Chapter || tp.chapterName, tp.subjectId, tp.classId);
    if (ch && !tp.chapterId) tp.chapterId = ch.id;
  });
}

const BN_DIGITS = ["০", "১", "২", "৩", "৪", "৫", "৬", "৭", "৮", "৯"];
function formatSerialNum(num, style) {
  if (style === "bn") return String(num).replace(/\d/g, d => BN_DIGITS[Number(d)]);
  return String(num);
}

function getOptLabel(idx, style) {
  if (style === "bn") return `(${["ক", "খ", "গ", "ঘ"][idx] || String.fromCharCode(65 + idx)})`;
  if (style === "en_lower") return `(${String.fromCharCode(97 + idx)})`;
  return `${String.fromCharCode(65 + idx)}.`;
}

function isPolyQuestion(q) {
  if (q?.isPoly) return true;
  const txt = String(q?.text || "");
  return /\bi\.\s/i.test(txt) && /\bii\.\s/i.test(txt);
}

function getCognitiveTier(q) {
  const diff = String(q?.difficulty || "Medium").toLowerCase();
  const text = String(q?.text || "").toLowerCase();
  if (diff === "easy" || /কী|কাকে বলে|সংজ্ঞা|what is|define/.test(text)) return "knowledge";
  if (diff === "hard" || /বিশ্লেষণ|মূল্যায়ন|যাচাই|সম্ভাব্যতা|analyse|evaluate|prove/.test(text)) return "application";
  return "comprehension";
}

const clsName = id => S.classes.find(x => String(x.id) === String(id) || normKey(x.name) === normKey(id))?.name || String(id || "—");
const subjName = id => S.subjects.find(x => String(x.id) === String(id) || normKey(x.name) === normKey(id))?.name || String(id || "—");
const chapName = id => S.chapters.find(x => String(x.id) === String(id) || normKey(x.name) === normKey(id))?.name || String(id || "—");

let toastTimer = null;
function msg(t) {
  const x = $("toast");
  if (!x) return;
  x.textContent = t;
  x.classList.add("show");
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => x.classList.remove("show"), 3600);
}

function applyGeneralFont(fontVal, sizeVal) {
  S.generalFont = fontVal || "'Kalpurush', 'Hind Siliguri', 'Inter', system-ui, sans-serif";
  S.generalFontSize = sizeVal || "16px";
  storage.setItem("qbp_general_font", S.generalFont);
  storage.setItem("qbp_general_font_size", S.generalFontSize);
  document.documentElement.style.setProperty("--app-font", S.generalFont);
  document.documentElement.style.setProperty("--base-size", S.generalFontSize);
  document.body.style.fontFamily = S.generalFont;
  document.body.style.fontSize = S.generalFontSize;
  if ($("generalFontSelect")) $("generalFontSelect").value = S.generalFont;
  if ($("generalFontSizeSelect")) $("generalFontSizeSelect").value = S.generalFontSize;
}

function saveLocalExtras() {
  try {
    storage.setItem("qbp_pending_questions", JSON.stringify(S.pendingQuestions));
    storage.setItem("qbp_leaderboard", JSON.stringify(S.leaderboard));
    storage.setItem("qbp_admin_login_logs", JSON.stringify(S.adminLoginLogs));
  } catch (_) {}
}

function loadLocalExtras() {
  try {
    const p = JSON.parse(storage.getItem("qbp_pending_questions") || "[]");
    const l = JSON.parse(storage.getItem("qbp_leaderboard") || "[]");
    const logs = JSON.parse(storage.getItem("qbp_admin_login_logs") || "[]");
    if (Array.isArray(p) && p.length) S.pendingQuestions = p;
    if (Array.isArray(l) && l.length) S.leaderboard = l;
    if (Array.isArray(logs) && logs.length && !S.adminLoginLogs.length) S.adminLoginLogs = logs;
  } catch (_) {}
}

function setBgDock(visible, title = "", pct = 0, subText = "") {
  const dock = $("bgTaskDock");
  if (!dock) return;
  dock.classList.toggle("hidden", !visible);
  if (title && $("bgTaskTitle")) $("bgTaskTitle").textContent = title;
  if ($("bgTaskFill")) $("bgTaskFill").style.width = `${Math.max(0, Math.min(100, pct))}%`;
  if (subText && $("bgTaskText")) $("bgTaskText").textContent = subText;
}
if ($("closeBgDockBtn")) $("closeBgDockBtn").onclick = () => $("bgTaskDock").classList.add("hidden");

let activeLoaders = 0;
function setLoading(on) {
  if (on) activeLoaders++;
  else activeLoaders = Math.max(0, activeLoaders - 1);
  if ($("globalLoader")) $("globalLoader").classList.toggle("hidden", activeLoaders === 0);
}

function renderMath(el = document.body) {
  if (window.renderMathInElement) {
    try {
      window.renderMathInElement(el, {
        delimiters: [
          { left: "$$", right: "$$", display: true },
          { left: "$", right: "$", display: false }
        ],
        throwOnError: false
      });
    } catch (_) {}
  }
}

function jsonpRequest(action, data = {}, timeoutMs = 35000) {
  return new Promise((resolve, reject) => {
    const cleanUrl = String(S.api || "").trim();
    if (!cleanUrl) return reject(new Error("Settings থেকে Google Apps Script /exec URL যুক্ত করুন।"));
    const cb = "qbp_" + Date.now() + "_" + Math.floor(Math.random() * 999999);
    const script = document.createElement("script");
    const payload = encodeURIComponent(JSON.stringify({ action, ...data }));
    const timer = setTimeout(() => {
      clean();
      reject(new Error("API timeout। Apps Script deployment access 'Anyone' আছে কি না পরীক্ষা করুন।"));
    }, timeoutMs);

    function clean() {
      clearTimeout(timer);
      delete window[cb];
      if (script.parentNode) script.remove();
    }

    window[cb] = r => {
      clean();
      r && (r.ok || r.success) ? resolve(r) : reject(new Error(r?.error || r?.message || "API error"));
    };
    script.onerror = () => {
      clean();
      reject(new Error("Apps Script API-তে সংযোগ করা যায়নি।"));
    };
    const sep = cleanUrl.includes("?") ? "&" : "?";
    script.src = `${cleanUrl}${sep}payload=${payload}&callback=${cb}`;
    document.body.appendChild(script);
  });
}

// Public catalog reads use a completed, version-pinned Supabase snapshot.
const supabasePilot = new URLSearchParams(location.search).get('legacy') !== '1';
const pilotCacheKey = () => supabasePilot && !S.isAdmin ? 'supabase-live-v1' : S.api;
async function catalogRpc(name, body) {
  const res=await fetch('https://hitrfyxznbvimisuvlkr.supabase.co/rest/v1/rpc/'+name,{method:'POST',headers:{apikey:'sb_publishable_bi5ekVGXmfnho9-nyuA9wg_N23hnwa3','Content-Type':'application/json'},body:JSON.stringify(body),signal:AbortSignal.timeout(20000)});
  if(!res.ok) throw Error('Supabase HTTP '+res.status); return res.json();
}
async function pilotBootstrap() {
  const manifest=await catalogRpc('qbp_live_manifest',{});
  if(!manifest?.id || !manifest.counts) throw Error('No completed catalog');
  const data={papers:[],uploadLogs:[],adminLoginLogs:[]};
  await Promise.all(['classes','subjects','chapters','topics','questions','boards','sources'].map(async entity=>{
    const rows=[]; const count=manifest.counts[entity];
    if(!Number.isSafeInteger(count)||count<0) throw Error('Invalid catalog count');
    for(let offset=0;offset<count;offset+=200){
      const page=await catalogRpc('qbp_live_read',{p_version:manifest.id,p_entity:entity,p_offset:offset});
      if(!Array.isArray(page)||page.length!==Math.min(200,count-offset)) throw Error('Catalog page mismatch');
      rows.push(...page.map(r=>r.payload));
    }
    data[entity]=rows;
  }));
  return {ok:true,success:true,version:'5.4-hybrid',data};
}
async function api(action, data = {}, opts = {}) {
  const showLoader = opts.showLoader === true;
  const timeoutMs = opts.timeoutMs || 45000;
  if (showLoader) setLoading(true);
  try {
    if (action === "bootstrap" && supabasePilot && !S.isAdmin) return await pilotBootstrap();
    if (!S.api) throw new Error("Settings থেকে Google Apps Script /exec URL যুক্ত করুন।");
    data = {...data, ...(S.token ? {token:S.token} : {})};
    const serialized = JSON.stringify({ action, ...data });
    const encodedLen = encodeURIComponent(serialized).length;

    if (action === "bootstrap" && !S.token && !opts.forcePost) {
      return await jsonpRequest(action, data, timeoutMs);
    }

    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), timeoutMs);
    try {
      const res = await fetch(S.api, {
        method: "POST",
        redirect: "follow",
        signal: controller.signal,
        headers: { "Content-Type": "text/plain;charset=utf-8" },
        body: serialized
      });
      clearTimeout(timer);
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const text = await res.text();
      const json = text ? JSON.parse(text) : {};
      if (!(json.ok || json.success)) throw new Error(json.error || json.message || "API error");
      return json;
    } catch (postErr) {
      clearTimeout(timer);
      
      throw postErr;
    }
  } finally {
    if (showLoader) setLoading(false);
  }
}

/* Admin Login & DB Log (Supports Google Sheet Password Override) */
async function recordAdminLoginToDB(status) {
  const entry = {
    id: "adm_log_" + Date.now(),
    event: "Admin Login",
    status,
    time: new Date().toLocaleString("bn-BD")
  };
  S.adminLoginLogs.unshift(entry);
  S.adminLoginLogs = S.adminLoginLogs.slice(0, 60);
  saveLocalExtras();
  renderAdminLogs();

  if (S.api) {
    try {
      await api("saveAdminLog", { log: entry });
    } catch (_) {}
  }
}

function applyAdminState() {
  const logged = S.isAdmin;
  if ($("adminBadge")) {
    $("adminBadge").textContent = logged ? "🔓 Admin Mode" : "🔒 Public";
    $("adminBadge").classList.toggle("ok", logged);
  }
  if ($("sidebarAdminBtn")) $("sidebarAdminBtn").textContent = logged ? "🔒 অ্যাডমিন লগআউট" : "🔐 অ্যাডমিন লগইন";
  if ($("topAdminToggleBtn")) $("topAdminToggleBtn").textContent = logged ? "🔒 লগআউট" : "🔐 অ্যাডমিন লগইন";
  if ($("adminMenuSection")) $("adminMenuSection").classList.toggle("hidden", !logged);
  document.querySelectorAll(".admin-only-ui").forEach(el => el.classList.toggle("hidden", !logged));
  if ($("sidePendingCount")) $("sidePendingCount").textContent = S.pendingQuestions.length;

  const activeViewEl = document.querySelector(".view.active");
  const activeViewName = activeViewEl ? activeViewEl.id.replace("view-", "") : "dashboard";
  if (!logged && !PUBLIC_VIEWS.includes(activeViewName)) {
    nav("dashboard");
  }

  renderBank();
  renderPendingQueue();
  renderAdminLogs();
}

function openAdminLoginModal() {
  if (S.isAdmin) {
    S.isAdmin = false; S.token = "";
    sessionStorage.removeItem("qbp_is_admin");
    applyAdminState();
    msg("অ্যাডমিন লগআউট সম্পন্ন হয়েছে। পাবলিক ভিউ সক্রিয়।"); if(supabasePilot) refresh();
    return;
  }
  if ($("adminPassInput")) $("adminPassInput").value = "";

  if ($("adminLoginModal")) {
    $("adminLoginModal").classList.remove("hidden");
    $("adminPassInput")?.focus();
  }
}

if ($("sidebarAdminBtn")) $("sidebarAdminBtn").onclick = openAdminLoginModal;
if ($("topAdminToggleBtn")) $("topAdminToggleBtn").onclick = openAdminLoginModal;
if ($("closeAdminLogin")) $("closeAdminLogin").onclick = () => $("adminLoginModal").classList.add("hidden");
if ($("cancelAdminLogin")) $("cancelAdminLogin").onclick = () => $("adminLoginModal").classList.add("hidden");

if ($("adminLoginForm")) {
  $("adminLoginForm").onsubmit = async e => {
    e.preventDefault();
    const pw = $("adminPassInput").value.trim();

    try {
      const previous = S.api;
      const candidate = previous;
      if (!/^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(candidate)) throw Error("প্রথমে অ্যাপের app.js ফাইলে DEFAULT_API_URL backend URL নির্ধারণ করুন");
      S.api = candidate;
      let r; try { r = await api("verifyAdmin", {password:pw}, {forcePost:true}); } finally { S.api = previous; }
      if(r.authenticated && r.token){ S.api=candidate; storage.setItem("qbp_api",candidate); $("apiUrl").value=candidate; }
      if (!r.authenticated || !r.token) return msg("ভুল পাসওয়ার্ড অথবা Settings শিটে পাসওয়ার্ড নেই।");
      S.token=r.token; S.isAdmin=true; $("adminLoginModal").classList.add("hidden");
      applyAdminState(); recordAdminLoginToDB("Success"); msg("লগইন সফল"); refresh();
    } catch(e) { msg(e.message); }

  };
}

function conn(ok, t) {
  if ($("status")) {
    $("status").textContent = t;
    $("status").classList.toggle("ok", ok);
  }
  if ($("sideStatus")) {
    $("sideStatus").textContent = ok ? "সংযুক্ত (Connected)" : "সংযুক্ত নয়";
    $("sideStatus").classList.toggle("ok", ok);
  }
}

async function refresh() {
  loadLocalExtras();
  if (!S.api) {
    conn(false, "সংযুক্ত নয়");
    hydrateQuestionsAndAcademicAuto();
    renderAll();
    return false;
  }
  try {
    conn(false, "ডেটাবেস সিঙ্ক হচ্ছে…");
    const r = await bankCache.refresh(pilotCacheKey(), (params) => api("bootstrap", params, {showLoader:false, forcePost: Boolean(params.blocks?.length)}));
    if (r.data && typeof r.data === "object") {
      Object.assign(S, r.data);
    }
    loadLocalExtras();
    hydrateQuestionsAndAcademicAuto();
    renderAll();
    conn(true, supabasePilot && !S.isAdmin ? "Supabase · synced catalog" : "Google Sheets সংযুক্ত");
    if ($("sideCounts")) $("sideCounts").textContent = `${S.questions.length} প্রশ্ন • ${S.classes.length} শ্রেণি`;
    if ($("connectMsg")) $("connectMsg").textContent = `সফলভাবে সংযুক্ত (v${r.version || "4.2"})। মোট ${S.questions.length}টি প্রশ্ন লোড হয়েছে।`;
    return true;
  } catch (e) {
    conn(false, S.questions.length ? "Offline · cached questions" : "সংযোগ ব্যর্থ");
    if ($("connectMsg")) $("connectMsg").textContent = e.message;
    hydrateQuestionsAndAcademicAuto();
    renderAll();
    if (S.isAdmin) msg(e.message);
    return false;
  }
}

function nav(v) {
  if (!S.isAdmin && !PUBLIC_VIEWS.includes(v)) {
    msg("এই অংশটি শুধুমাত্র অ্যাডমিন প্যানেলের জন্য সংরক্ষিত।");
    return;
  }
  document.querySelectorAll(".view").forEach(x => x.classList.remove("active"));
  if ($("view-" + v)) $("view-" + v).classList.add("active");
  document.querySelectorAll(".nav").forEach(x => x.classList.toggle("active", x.dataset.view === v));
  const titles = {
    developer: "Developer Info", dashboard: "হোম / ড্যাশবোর্ড",
    bank: "প্রশ্ন ব্যাংক",
    mocktest: "মডেল টেস্ট দিন",
    paper: "প্রশ্নপত্র তৈরি",
    entry: "প্রশ্ন যুক্ত ও বাল্ক আপলোড",
    pending: "পেন্ডিং অনুমোদন",
    setup: "একাডেমিক সেটআপ",
    settings: "সেটিংস, ফন্ট ও পাসওয়ার্ড"
  };
  if ($("crumb")) $("crumb").textContent = titles[v] || v;
  if ($("sidebar")) $("sidebar").classList.remove("open");
  if (v === "bank") {renderFilters();renderBank();}
  if (v === "paper") {
    renderPaperSelectors();
    renderManualFilters();
    renderManualCards();
    syncModeInputs();
    updatePaperTopBadges();
  }
}

document.querySelectorAll("[data-view]").forEach(x => (x.onclick = () => nav(x.dataset.view)));
document.querySelectorAll("[data-goto]").forEach(x => (x.onclick = () => nav(x.dataset.goto)));
if ($("goPaperFromBankBtn")) $("goPaperFromBankBtn").onclick = () => nav("paper");
if ($("menu")) $("menu").onclick = () => $("sidebar").classList.toggle("open");
if ($("refreshBtn")) $("refreshBtn").onclick = () => refresh();

function renderAll() {
  hydrateQuestionsAndAcademicAuto();
  renderAutoScrollRecentQuestions();
  renderDashboardLeaderboard();
  renderStats();
  renderDrilldown();
  renderRecent();
  if ($("view-bank").classList.contains("active")) {renderFilters();renderBank();}
  if ($("view-paper").classList.contains("active")) {renderManualFilters();renderManualCards();renderPaperSelectors();}
  renderMockSelectors();
  renderLeaderboard();
  renderPendingQueue();
  renderSetup();
  renderAdminLogs();
  renderUploadLogs();
  updatePaperTopBadges();
  applyAdminState();
}

function renderAutoScrollRecentQuestions() {
  const track = $("autoScrollTrack");
  if (!track) return;
  if ($("dashQCountBadge")) $("dashQCountBadge").textContent = `${S.questions.length} প্রশ্ন`;
  const recent = S.questions.slice(-8).reverse();
  if (!recent.length) {
    track.innerHTML = `<div class="empty">এখনো কোনো প্রশ্ন যুক্ত করা হয়নি।</div>`;
    return;
  }
  const html = recent.map((q, idx) => `
    <div class="scroll-q-item">
      <b>${formatSerialNum(idx + 1, "bn")}. ${esc(q.text).slice(0, 120)}</b>
      <small>${[q.type || "MCQ", clsName(q.classId), subjName(q.subjectId), chapName(q.chapterId)].filter(x => x && x !== "—").map(esc).join(" • ")}</small>
    </div>
  `).join("");
  track.innerHTML = html + html;
  renderMath(track);
}

function renderDashboardLeaderboard() {
  const box = $("dashLeaderboardList");
  if (!box) return;
  const top = [...S.leaderboard].sort((a, b) => b.pct - a.pct || b.score - a.score).slice(0, 6);
  if (!top.length) {
    box.innerHTML = `<div class="empty">এখনো কেউ মডেল টেস্ট সম্পন্ন করেনি।</div>`;
    return;
  }
  box.innerHTML = top.map((row, idx) => `
    <div class="recent-item">
      <div><b>#${formatSerialNum(idx + 1, "bn")} ${esc(row.name)}</b><small>${esc(row.scope)} • ${esc(row.date)}</small></div>
      <span class="badge">${formatSerialNum(row.score, "bn")}/${formatSerialNum(row.total, "bn")} (${formatSerialNum(row.pct, "bn")}%)</span>
    </div>
  `).join("");
}

function renderStats() {
  if ($("sQuestions")) $("sQuestions").textContent = S.questions.length;
  if ($("sClasses")) $("sClasses").textContent = S.classes.length;
  if ($("sSubjects")) $("sSubjects").textContent = S.subjects.length;
  if ($("sChapters")) $("sChapters").textContent = S.chapters.length;
  if ($("sMCQ")) $("sMCQ").textContent = S.questions.filter(q => q.type === "MCQ").length;
  if ($("sCQ")) $("sCQ").textContent = S.questions.filter(q => q.type === "CQ").length;
  if ($("sSQ")) $("sSQ").textContent = S.questions.filter(q => q.type === "Short Question").length;
  if ($("sBroad")) $("sBroad").textContent = S.questions.filter(q => q.type === "Broad Question").length;
  if ($("sImage")) $("sImage").textContent = S.questions.filter(q => q.type === "Image-based Question" || q.imageUrl).length;
}

function renderDrilldown() {
  const { classId, subjectId, chapterId, type } = S.drill;
  const crumb = $("drillBreadcrumb");
  const box = $("drillContent");
  if (!crumb || !box) return;
  let crumbsHtml = `<button type="button" class="chip-btn ${!classId ? "active" : ""}" onclick="resetDrill()">সব শ্রেণি</button>`;
  if (classId) crumbsHtml += `<span>›</span><button type="button" class="chip-btn ${!subjectId ? "active" : ""}" onclick="setDrillClass('${classId}')">${esc(clsName(classId))}</button>`;
  if (subjectId) crumbsHtml += `<span>›</span><button type="button" class="chip-btn ${!chapterId ? "active" : ""}" onclick="setDrillSubject('${subjectId}')">${esc(subjName(subjectId))}</button>`;
  if (chapterId) crumbsHtml += `<span>›</span><button type="button" class="chip-btn ${!type ? "active" : ""}" onclick="setDrillChapter('${chapterId}')">${esc(chapName(chapterId))}</button>`;
  if (type) crumbsHtml += `<span>›</span><button type="button" class="chip-btn active">${esc(type)}</button>`;
  crumb.innerHTML = crumbsHtml;

  if (!classId) {
    if (!S.classes.length) {
      box.style.display = "grid";
      box.innerHTML = `<div class="empty">কোনো শ্রেণি তৈরি করা নেই।</div>`;
      return;
    }
    box.style.display = "grid";
    box.innerHTML = S.classes.map(c => {
      const qCount = S.questions.filter(q => String(q.classId) === String(c.id)).length;
      const subCount = S.subjects.filter(s => !s.classId || String(s.classId) === String(c.id)).length;
      const chapCount = S.chapters.filter(ch => String(ch.classId) === String(c.id) || !ch.classId).length;
      return `<div class="drill-card" onclick="setDrillClass('${c.id}')">
        <div>
          <b>🎓 ${esc(c.name)}</b>
          <small>${esc(c.level || "Academic")} ${c.group ? "• " + esc(c.group) : ""}</small><br>
          <small style="color:#1d4ed8;font-weight:600">${subCount} বিষয় • ${chapCount} অধ্যায়</small>
        </div>
        <span class="dc-count">${qCount} প্রশ্ন</span>
      </div>`;
    }).join("");
  } else if (!subjectId) {
    const subs = S.subjects.filter(s => !s.classId || String(s.classId) === String(classId));
    box.style.display = "grid";
    box.innerHTML = subs.length
      ? subs.map(s => {
          const cnt = S.questions.filter(q => String(q.classId) === String(classId) && String(q.subjectId) === String(s.id)).length;
          return `<div class="drill-card" onclick="setDrillSubject('${s.id}')">
            <div><b>📘 ${esc(s.name)}</b><small>কোড: ${esc(s.code || "—")}</small></div>
            <span class="dc-count">${cnt} প্রশ্ন</span>
          </div>`;
        }).join("")
      : `<div class="empty">এই শ্রেণিতে কোনো বিষয় পাওয়া যায়নি।</div>`;
  } else if (!chapterId) {
    const chaps = S.chapters.filter(ch => String(ch.subjectId) === String(subjectId) && (!ch.classId || String(ch.classId) === String(classId)));
    box.style.display = "grid";
    box.innerHTML = chaps.length
      ? chaps.map(ch => {
          const cnt = S.questions.filter(q => String(q.chapterId) === String(ch.id)).length;
          return `<div class="drill-card" onclick="setDrillChapter('${ch.id}')">
            <div><b>📑 অধ্যায় ${esc(ch.number || "")}: ${esc(ch.name)}</b><small>${esc(subjName(subjectId))}</small></div>
            <span class="dc-count">${cnt} প্রশ্ন</span>
          </div>`;
        }).join("")
      : `<div class="empty">এই বিষয়ে কোনো অধ্যায় পাওয়া যায়নি।</div>`;
  } else if (!type) {
    box.style.display = "grid";
    box.innerHTML = TYPES.map(t => {
      const cnt = S.questions.filter(q => String(q.chapterId) === String(chapterId) && q.type === t).length;
      return `<div class="drill-card" onclick="setDrillType('${t}')">
        <div><b>📌 ${esc(t)}</b><small>${esc(chapName(chapterId))}</small></div>
        <span class="dc-count">${cnt} প্রশ্ন</span>
      </div>`;
    }).join("");
  } else {
    const qs = S.questions.filter(q => String(q.chapterId) === String(chapterId) && q.type === type);
    box.style.display = "block";
    box.innerHTML = qs.length
      ? qs.map((q, idx) => `<div class="recent-item" style="margin-bottom:8px">
          <div><b>${idx + 1}. ${esc(q.text)}</b><small>নম্বর: ${q.marks || 1} • মান: ${esc(q.difficulty || "Medium")} • বোর্ড: ${esc(q.board || "—")}</small></div>
          <div class="rowgap">
            <button type="button" class="actionbtn" onclick="openViewQ('${q.id}')">দেখুন</button>
            <button type="button" class="actionbtn" onclick="addSingleToPaper('${q.id}')">+ প্রশ্নপত্র</button>
            ${S.isAdmin ? `<button type="button" class="actionbtn" onclick="editQ('${q.id}')">এডিট</button>` : ""}
          </div>
        </div>`).join("")
      : `<div class="empty">এই ক্যাটাগরিতে কোনো প্রশ্ন নেই।</div>`;
  }
}

window.resetDrill = () => { S.drill = { classId: null, subjectId: null, chapterId: null, type: null }; renderDrilldown(); };
window.setDrillClass = id => { S.drill = { classId: id, subjectId: null, chapterId: null, type: null }; renderDrilldown(); };
window.setDrillSubject = id => { S.drill.subjectId = id; S.drill.chapterId = null; S.drill.type = null; renderDrilldown(); };
window.setDrillChapter = id => { S.drill.chapterId = id; S.drill.type = null; renderDrilldown(); };
window.setDrillType = t => { S.drill.type = t; renderDrilldown(); };

function renderRecent() {
  if ($("recentQuestionsList")) {
    const rq = S.questions.slice(-6).reverse();
    $("recentQuestionsList").innerHTML = rq.length
      ? rq.map(q => `<div class="recent-item">
          <div><b>${esc(q.text).slice(0, 95)}</b><small>${esc(q.type)} • ${esc(clsName(q.classId))} • ${esc(subjName(q.subjectId))}</small></div>
          <span class="badge">${q.marks || 1} নম্বর</span>
        </div>`).join("")
      : `<div class="empty">এখনো কোনো প্রশ্ন যুক্ত করা হয়নি।</div>`;
  }
  if ($("recentPapersList")) {
    const rp = S.papers.slice(-6).reverse();
    $("recentPapersList").innerHTML = rp.length
      ? rp.map(p => `<div class="recent-item">
          <div><b>${esc(p.title)}</b><small>${esc(clsName(p.classId))} • ${esc(subjName(p.subjectId))} • পূর্ণমান: ${esc(p.fullMarks || "—")}</small></div>
          <small>${String(p.createdAt || "").slice(0, 10)}</small>
        </div>`).join("")
      : `<div class="empty">এখনো কোনো প্রশ্নপত্র সংরক্ষণ করা হয়নি।</div>`;
  }
}

/* MODEL TEST */
function renderMockSelectors() {
  if (!$("mtClass")) return;
  const fill = (el, list, lbl) => {
    if (!el) return;
    const v = el.value;
    el.innerHTML = `<option value="">${lbl}</option>` + list.map(x => `<option value="${x.id}">${esc(x.name)}</option>`).join("");
    el.value = v;
  };
  fill($("mtClass"), S.classes, "সব শ্রেণি");
  fill($("mtSubject"), S.subjects, "সব বিষয়");
  fill($("mtChapter"), S.chapters, "সব অধ্যায়"); updateMockTopics();
}

if ($("mtSubject")) {
  $("mtSubject").onchange = () => {
    const sid = $("mtSubject").value;
    const chaps = S.chapters.filter(c => !sid || String(c.subjectId) === String(sid));
    $("mtChapter").innerHTML = `<option value="">সব অধ্যায়</option>` + chaps.map(c => `<option value="${c.id}">${esc(c.name)}</option>`).join("");
  };
}

function updateMockTopics(){const el=$("mtTopic");if(!el)return;const old=el.value;const ch=$("mtChapter").value;const sub=$("mtSubject").value;el.innerHTML='<option value="">সব টপিক</option>'+S.topics.filter(t=>(!ch||String(t.chapterId)===ch)&&(!sub||S.chapters.some(c=>String(c.id)===String(t.chapterId)&&String(c.subjectId)===sub))).map(t=>`<option value="${esc(t.id)}">${esc(t.name)} (${S.questions.filter(q=>q.active!==false && String(q.topicId)===String(t.id)).length})</option>`).join('');el.value=old;if(el.selectedIndex<0)el.value='';}
$("mtChapter")?.addEventListener("change",updateMockTopics);$("mtSubject")?.addEventListener("change",updateMockTopics);
function formatClock(sec) {
  const m = Math.floor(sec / 60), s = sec % 60;
  return `${formatSerialNum(String(m).padStart(2, "0"), "bn")}:${formatSerialNum(String(s).padStart(2, "0"), "bn")}`;
}

if ($("startMockTestBtn")) {
  $("startMockTestBtn").onclick = () => {
    const name = ($("mtCandidateName").value || "").trim();
    if (!name) return msg("মডেল টেস্ট শুরু করার আগে আপনার নাম লিখুন।");

    const cls = $("mtClass").value, sub = $("mtSubject").value, chap = $("mtChapter").value;
    const count = Math.max(1, Number($("mtCount").value) || 10);
    const mins = Math.max(1, Number($("mtMinutes").value) || 10);

    let pool = S.questions.filter(q =>
      Array.isArray(q.options) && q.options.length > 0 &&
      (!cls || String(q.classId) === String(cls)) &&
      (!sub || String(q.subjectId) === String(sub)) &&
      (!chap || String(q.chapterId) === String(chap)) && (!$("mtTopic").value || String(q.topicId)===$("mtTopic").value)
    );
    if (!pool.length) return msg("নির্বাচিত ফিল্টারে প্রশ্ন নেই।");
    if (!pool.length) return msg("অপশনসহ কোনো প্রশ্ন পাওয়া যায়নি।");

    const picked = shuffle(pool).slice(0, Math.min(count, pool.length));
    S.mock = {
      candidateName: name,
      chapterLabel: chap ? chapName(chap) : (sub ? subjName(sub) : "সব অধ্যায়"),
      questions: picked,
      answers: {},
      secondsLeft: mins * 60,
      timerId: null
    };

    $("mockConfigCard").classList.add("hidden");
    $("mockResultCard").classList.add("hidden");
    $("mockExamArena").classList.remove("hidden");
    $("mockExamTitle").textContent = `মডেল টেস্ট — ${S.mock.chapterLabel}`;
    $("mockExamMeta").textContent = `পরীক্ষার্থী: ${name} • মোট প্রশ্ন: ${formatSerialNum(picked.length, "bn")}টি`;

    renderMockArena();
    if (S.mock.timerId) clearInterval(S.mock.timerId);
    $("mockTimerBadge").textContent = `⏳ ${formatClock(S.mock.secondsLeft)}`;
    S.mock.timerId = setInterval(() => {
      S.mock.secondsLeft--;
      if (S.mock.secondsLeft <= 0) {
        $("mockTimerBadge").textContent = "⏳ ০০:০০";
        submitMockExam(true);
      } else {
        $("mockTimerBadge").textContent = `⏳ ${formatClock(S.mock.secondsLeft)}`;
      }
    }, 1000);
  };
}

function renderMockArena() {
  if (!$("mockQuestionsList")) return;
  $("mockQuestionsList").innerHTML = S.mock.questions.map((q, qIdx) => {
    const chosen = S.mock.answers[qIdx];
    return `<div class="modern-q-card">
      <div class="mock-q-top">
        <span class="mock-q-num">প্রশ্ন ${formatSerialNum(qIdx + 1, "bn")}</span>
        <span class="badge">${esc(chapName(q.chapterId) || "MCQ")}</span>
      </div>
      <div class="mock-q-stem-middle">${esc(q.text).replace(/\n/g, "<br>")}</div>
      <div class="mock-opts-readable-grid">
        ${q.options.map((opt, oIdx) => `
          <button type="button" class="mock-opt-readable-btn ${chosen === oIdx ? "selected" : ""}" onclick="selectMockOption(${qIdx}, ${oIdx})">
            <b>${getOptLabel(oIdx, "bn")}</b> <span>${esc(opt.text)}</span>
          </button>
        `).join("")}
      </div>
    </div>`;
  }).join("");
  renderMath($("mockQuestionsList"));
}

window.selectMockOption = (qIdx, oIdx) => {
  S.mock.answers[qIdx] = oIdx;
  renderMockArena();
};

function submitMockExam(auto = false) {
  if (S.mock.timerId) { clearInterval(S.mock.timerId); S.mock.timerId = null; }
  let correct = 0;

  const reviewHtml = S.mock.questions.map((q, qIdx) => {
    const pick = S.mock.answers[qIdx];
    const rightIdx = q.options.findIndex(o => Boolean(o.correct));
    const effectiveRight = rightIdx >= 0 ? rightIdx : 0;
    const isRight = pick === effectiveRight;
    if (isRight) correct++;

    const statusBadge = pick === undefined
      ? `<span class="badge" style="background:#fef3c7;color:#92400e">উত্তর দেওয়া হয়নি</span>`
      : isRight
        ? `<span class="badge" style="background:#dcfce7;color:#166534">সঠিক উত্তর ✓</span>`
        : `<span class="badge" style="background:#fee2e2;color:#991b1b">ভুল উত্তর ✕</span>`;

    const expText = q.explanation && String(q.explanation).trim()
      ? esc(q.explanation)
      : `সঠিক উত্তর হলো <b>${getOptLabel(effectiveRight, "bn")} ${esc(q.options[effectiveRight]?.text || "")}</b>।`;

    return `<div class="modern-q-card">
      <div class="mock-q-top">
        <span class="mock-q-num">প্রশ্ন ${formatSerialNum(qIdx + 1, "bn")}</span>
        ${statusBadge}
      </div>
      <div class="mock-q-stem-middle">${esc(q.text).replace(/\n/g, "<br>")}</div>
      <div class="mock-opts-readable-grid">
        ${q.options.map((opt, oIdx) => {
          let cls = "mock-opt-readable-btn";
          if (oIdx === effectiveRight) cls += " correct";
          else if (pick === oIdx && oIdx !== effectiveRight) cls += " wrong";
          return `<div class="${cls}"><b>${getOptLabel(oIdx, "bn")}</b> <span>${esc(opt.text)}</span></div>`;
        }).join("")}
      </div>
      <div class="iconic-explain-box">
        <div class="iconic-explain-icon">💡</div>
        <div class="iconic-explain-content">
          <b>ব্যাখ্যা ও বিশ্লেষণ</b>
          <div>${expText}</div>
        </div>
      </div>
    </div>`;
  }).join("");

  const total = S.mock.questions.length;
  const pct = total ? Math.round((correct / total) * 100) : 0;
  S.leaderboard.unshift({
    name: S.mock.candidateName,
    scope: S.mock.chapterLabel,
    score: correct,
    total,
    pct,
    date: new Date().toLocaleString("bn-BD")
  });
  S.leaderboard = S.leaderboard.slice(0, 60);
  saveLocalExtras();
  renderLeaderboard();
  renderDashboardLeaderboard();

  $("mockExamArena").classList.add("hidden");
  $("mockResultCard").classList.remove("hidden");
  $("mockScoreSummary").innerHTML = `${auto ? "সময় শেষ হওয়ায় সাবমিট হয়েছে। " : ""}পরীক্ষার্থী: <b>${esc(S.mock.candidateName)}</b> • স্কোর: <b>${formatSerialNum(correct, "bn")}/${formatSerialNum(total, "bn")} (${formatSerialNum(pct, "bn")}%)</b>`;
  $("mockReviewList").innerHTML = reviewHtml;
  renderMath($("mockReviewList"));
}

function renderLeaderboard() {
  const body = $("leaderboardBody");
  if (!body) return;
  const sorted = [...S.leaderboard].sort((a, b) => b.pct - a.pct || b.score - a.score);
  if (!sorted.length) {
    body.innerHTML = `<tr><td colspan="6" style="text-align:center;color:#64748b">এখনো কোনো লিডারবোর্ড রেকর্ড নেই।</td></tr>`;
    return;
  }
  body.innerHTML = sorted.map((r, i) => `<tr>
    <td><b>#${formatSerialNum(i + 1, "bn")}</b></td>
    <td><b>${esc(r.name)}</b></td>
    <td>${esc(r.scope)}</td>
    <td><b>${formatSerialNum(r.score, "bn")} / ${formatSerialNum(r.total, "bn")}</b></td>
    <td><span class="badge">${formatSerialNum(r.pct, "bn")}%</span></td>
    <td><small>${esc(r.date)}</small></td>
  </tr>`).join("");
}

if ($("submitMockTestBtn")) $("submitMockTestBtn").onclick = () => submitMockExam(false);
if ($("resetMockTestBtn")) {
  $("resetMockTestBtn").onclick = () => {
    if (S.mock.timerId) clearInterval(S.mock.timerId);
    $("mockExamArena").classList.add("hidden");
    $("mockConfigCard").classList.remove("hidden");
  };
}
if ($("retakeMockBtn")) {
  $("retakeMockBtn").onclick = () => {
    $("mockResultCard").classList.add("hidden");
    $("mockConfigCard").classList.remove("hidden");
  };
}

/* SEPARATE BULK EXCEL TEMPLATES & FAST NON-BLOCKING BACKGROUND UPLOAD */
const TEMPLATES = {
  MCQ: [
    { Class: "Class 11", Subject: "Chemistry", Chapter: "Electrochemistry", Topic: "Faraday's Law", Question: "১ ফ্যারাডে সমান কত কুলম্ব?", "Option A": "96500 C", "Option B": "9650 C", "Option C": "965 C", "Option D": "9.65 C", "Right Answer": "A", Marks: 1, Difficulty: "Easy", Board: "Dhaka", Year: 2024, Source: "Board Questions", Language: "Bangla", Tags: "faraday", Explanation: "1 mole electron = 96500 C" },
    { Class: "Class 11", Subject: "Chemistry", Chapter: "Electrochemistry", Topic: "Faraday's Law", Question: "1 Faraday is equal to how many Coulombs?", "Option A": "96500 C", "Option B": "9650 C", "Option C": "965 C", "Option D": "9.65 C", "Right Answer": "A", Marks: 1, Difficulty: "Easy", Board: "Dhaka", Year: 2024, Source: "Board Questions", Language: "English", Tags: "faraday, english-version", Explanation: "1 mole electron = 96500 C" }
  ],
  MCQ_POLY: [
    { Class: "Class 11", Subject: "Chemistry", Chapter: "Electrochemistry", Topic: "Electrolytes", Question: "তড়িৎ বিশ্লেষ্যের ক্ষেত্রে—", "Statement i": "এটি দ্রবণে আয়ন উৎপন্ন করে", "Statement ii": "তড়িৎ পরিবহন করে", "Statement iii": "গলিত অবস্থায় পরিবাহী হয়", Footer: "নিচের কোনটি সঠিক?", "Option A": "i ও ii", "Option B": "i ও iii", "Option C": "ii ও iii", "Option D": "i, ii ও iii", "Right Answer": "D", Marks: 1, Difficulty: "Medium", Board: "Dhaka", Year: 2024, Source: "Board Questions", Language: "Bangla", Tags: "poly", Explanation: "সবগুলো বিবৃতি সঠিক।" }
  ],
  CQ: [
    { Class: "Class 11", Subject: "Chemistry", Chapter: "Electrochemistry", Topic: "Galvanic Cell", "Main Question": "Zn(s) | Zn2+(aq) || Cu2+(aq) | Cu(s) কোষটি লক্ষ্য কর।", "Sub Question A": "তড়িৎদ্বার বিভব কী?", "Sub Question B": "লবণ সেতুর ভূমিকা লেখ।", "Sub Question C": "কোষটির EMF নির্ণয় কর।", "Sub Question D": "বিক্রিয়াটি স্বতঃস্ফূর্ত হবে কি না বিশ্লেষণ কর।", Marks: 10, Difficulty: "Medium", Board: "Chattogram", Year: 2023, Source: "Board Questions", Language: "Bangla", Tags: "galvanic", Explanation: "" }
  ],
  "Short Question": [
    { Class: "Class 10", Subject: "Physics", Chapter: "Motion", Topic: "Acceleration", Question: "ত্বরণ কাকে বলে? এর একক ও মাত্রা লেখ।", Marks: 2, Difficulty: "Easy", Board: "Rajshahi", Year: 2024, Source: "Board Questions", Language: "Bangla", Tags: "motion", Explanation: "" }
  ],
  "Broad Question": [
    { Class: "Class 12", Subject: "Chemistry", Chapter: "Organic Chemistry", Topic: "Benzene", Question: "বেনজিনের নাইট্রেশন বিক্রিয়ার কৌশল বর্ণনা কর।", Marks: 5, Difficulty: "Hard", Board: "Sylhet", Year: 2022, Source: "College Questions", Language: "Bangla", Tags: "organic", Explanation: "" }
  ],
  "Image-based Question": [
    { Class: "Class 11", Subject: "Chemistry", Chapter: "Electrochemistry", Topic: "Electrolysis", Question: "উপরের চিত্রের তড়িৎ বিশ্লেষ্য কোষটির বিক্রিয়া লেখ।", "Image URL": "https://drive.google.com/uc?export=view&id=EXAMPLE", "Image Caption": "চিত্র: তড়িৎ বিশ্লেষ্য কোষ", Marks: 5, Difficulty: "Medium", Board: "Dhaka", Year: 2024, Source: "Own Questions", Language: "Bangla", Tags: "diagram", Explanation: "" }
  ]
};

let spreadsheetLoad;
function loadSpreadsheetLibrary(){
  if(window.XLSX)return Promise.resolve(true);
  if(!spreadsheetLoad)spreadsheetLoad=new Promise(resolve=>{
    const script=document.createElement("script");
    script.src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js";
    script.onload=()=>resolve(Boolean(window.XLSX));
    script.onerror=()=>{script.remove();spreadsheetLoad=null;resolve(false);};
    document.head.append(script);
  });
  return spreadsheetLoad;
}
document.querySelectorAll("[data-dl-tpl]").forEach(btn => {
  btn.onclick = async () => {
    if (!S.isAdmin) return msg("শুধুমাত্র অ্যাডমিন এই সুবিধা ব্যবহার করতে পারেন।");
    const t = btn.dataset.dlTpl;
    if (!await loadSpreadsheetLibrary()) return msg("SheetJS লোড হয়নি। ইন্টারনেট সংযোগ পরীক্ষা করুন।");
    const ws = XLSX.utils.json_to_sheet(TEMPLATES[t]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Questions");
    XLSX.writeFile(wb, `QuestionBankPro_${t.replace(/\s+/g, "_")}_Template.xlsx`);
  };
});

document.querySelectorAll("[data-ul-tpl]").forEach(btn => {
  btn.onclick = () => {
    if (!S.isAdmin) return msg("শুধুমাত্র অ্যাডমিন বাল্ক আপলোড করতে পারেন।");
    const t = btn.dataset.ulTpl;
    S.pendingBulk.isPolyBulk = t === "MCQ_POLY";
    S.pendingBulk.type = t === "MCQ_POLY" ? "MCQ" : t;
    $("typedExcelInput").click();
  };
});

if ($("typedExcelInput")) {
  $("typedExcelInput").onchange = async e => {
    const file = e.target.files[0];
    if (!file) return;
    try {
      if (!await loadSpreadsheetLibrary()) throw Error("Spreadsheet library could not be loaded.");
      const wb = XLSX.read(await file.arrayBuffer(), { type: "array" });
      const raw = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: "" });
      if (!raw.length) throw new Error("Excel ফাইলটি খালি।");

      const qType = S.pendingBulk.type;
      const isPolyBulk = S.pendingBulk.isPolyBulk;

      const mapped = raw
        .map(r => {
          let qText = String(r.Question || r.question || r["Main Question"] || r.Main_Question || r.text || "").trim();
          const s1 = String(r["Statement i"] || r["Statement_i"] || r.stmt1 || "").trim();
          const s2 = String(r["Statement ii"] || r["Statement_ii"] || r.stmt2 || "").trim();
          const s3 = String(r["Statement iii"] || r["Statement_iii"] || r.stmt3 || "").trim();
          const footer = String(r.Footer || r.footer || (isPolyBulk ? "নিচের কোনটি সঠিক?" : "")).trim();

          if (s1 || s2 || s3) {
            const polyLines = [s1 ? `i. ${s1}` : "", s2 ? `ii. ${s2}` : "", s3 ? `iii. ${s3}` : "", footer].filter(Boolean).join("\n");
            qText = qText ? `${qText}\n${polyLines}` : polyLines;
          }

          const base = {
            type: "MCQ",
            isPoly: Boolean(isPolyBulk || s1 || s2 || s3),
            class: String(r.Class || r.class || "").trim(),
            subject: String(r.Subject || r.subject || "").trim(),
            chapter: String(r.Chapter || r.chapter || "").trim(),
            topic: String(r.Topic || r.topic || "").trim(),
            text: qText,
            marks: Number(r.Marks || r.marks) || (qType === "CQ" ? 10 : qType === "Broad Question" ? 5 : qType === "Short Question" ? 2 : 1),
            difficulty: String(r.Difficulty || r.difficulty || "Medium").trim(),
            board: String(r.Board || r.board || "").trim(),
            year: String(r.Year || r.year || "").trim(),
            sourceType: String(r.Source || r.source || r.sourceType || "Own Questions").trim(),
            language: String(r.Language || r.language || "Bangla").trim(),
            tags: String(r.Tags || r.tags || (isPolyBulk ? "poly, mcq" : "")).trim(),
            explanation: String(r.Explanation || r.explanation || "").trim(),
            imageUrl: String(r["Image URL"] || r.Image_URL || r.imageUrl || "").trim(),
            imageCaption: String(r["Image Caption"] || r.Image_Caption || r.imageCaption || "").trim()
          };

          if (!isPolyBulk) base.type = String(r.Type || r.type || qType).trim();

          if (base.type === "MCQ" || r["Option A"] || r.Option_A) {
            const ans = String(r["Right Answer"] || r["Correct Answer"] || r["Right_Answer"] || r.answer || "").trim().toUpperCase();
            const mapAns = ans === "ক" ? "A" : ans === "খ" ? "B" : ans === "গ" ? "C" : ans === "ঘ" ? "D" : ans;
            base.rightAnswer = mapAns || "A";
            base.options = ["A", "B", "C", "D"]
              .map(ltr => ({ text: String(r["Option " + ltr] || r["Option_" + ltr] || "").trim(), correct: mapAns === ltr }))
              .filter(o => o.text);
          }
          if (base.type === "CQ" || r["Sub Question A"] || r.Sub_A) {
            base.subQuestions = ["A", "B", "C", "D"]
              .map((ltr, idx) => ({ label: ["ক", "খ", "গ", "ঘ"][idx], text: String(r["Sub Question " + ltr] || r["Sub_" + ltr] || "").trim(), marks: idx + 1 }))
              .filter(sq => sq.text);
          }
          return base;
        })
        .filter(x => x.text || x.subject);

      if (!mapped.length) throw new Error("ফাইলে কোনো বৈধ প্রশ্ন সারি পাওয়া যায়নি।");
      S.pendingBulk = { rows: mapped, type: qType, isPolyBulk, fileName: file.name };
      renderBulkPreview();
    } catch (err) {
      msg(err.message);
    } finally {
      e.target.value = "";
    }
  };
}

function renderBulkPreview() {
  const { rows, type, isPolyBulk, fileName } = S.pendingBulk;
  $("bulkPreviewArea").classList.remove("hidden");
  $("bulkSummaryReport").classList.add("hidden");
  $("bpTitle").textContent = `প্রিভিউ: ${fileName} (${isPolyBulk ? "বহুপদী → Poly_MCQ" : type})`;
  $("bpSubtitle").textContent = `মোট ${rows.length}টি সারি পাওয়া গেছে। দ্রুত ব্যাকগ্রাউন্ডে আপলোড শুরু করতে পারেন।`;
  $("bpHead").innerHTML = `<tr><th>#</th><th>Class</th><th>Subject</th><th>Chapter</th><th>Question</th><th>Marks</th><th>Difficulty</th></tr>`;
  $("bpBody").innerHTML = rows.slice(0, 50).map((r, i) => `<tr>
    <td>${i + 1}</td><td>${esc(r.class)}</td><td>${esc(r.subject)}</td><td>${esc(r.chapter)}</td>
    <td>${esc(r.text).slice(0, 120)}</td><td>${esc(r.marks)}</td><td>${esc(r.difficulty)}</td>
  </tr>`).join("");
}

if ($("cancelBulkBtn")) $("cancelBulkBtn").onclick = () => $("bulkPreviewArea").classList.add("hidden");

function buildAdaptiveBatches(rows, baseMeta) {
  const batches = [];
  let current = [];
  const MAX_BATCH_SIZE = 25;
  const MAX_ENCODED_LEN = 3800;

  for (let i = 0; i < rows.length; i++) {
    const candidate = [...current, rows[i]];
    const testPayload = encodeURIComponent(JSON.stringify({
      action: "bulkImport",
      rows: candidate,
      meta: { ...baseMeta, offset: i, isLastBatch: false }
    }));
    if (current.length > 0 && (current.length >= MAX_BATCH_SIZE || testPayload.length > MAX_ENCODED_LEN)) {
      batches.push(current);
      current = [rows[i]];
    } else {
      current = candidate;
    }
  }
  if (current.length > 0) batches.push(current);
  return batches;
}

async function sendBulkBatchWithRetry(batchRows, meta, maxRetries = 2) {
  let lastErr = null;
  for (let attempt = 1; attempt <= maxRetries; attempt++) {
    try {
      return await api("bulkImport", { rows: batchRows, meta }, { showLoader: false, timeoutMs: 45000, forcePost: true });
    } catch (err) {
      lastErr = err;
      if (attempt < maxRetries) await new Promise(r => setTimeout(r, 300 * attempt));
    }
  }
  throw lastErr;
}

if ($("confirmBulkBtn")) {
  $("confirmBulkBtn").onclick = async () => {
    if (!S.isAdmin) return msg("শুধুমাত্র অ্যাডমিন বাল্ক ইমপোর্ট করতে পারেন।");
    const { rows, type, fileName } = S.pendingBulk;
    if (!rows.length) return;
    if (!S.api) return msg("Settings থেকে Google Apps Script /exec URL যুক্ত করুন।");

    $("bulkSummaryReport").classList.add("hidden");
    $("confirmBulkBtn").disabled = true;
    $("cancelBulkBtn").disabled = true;

    let imported = 0, failed = 0, duplicates = 0, processedCount = 0;
    const allErrors = [];
    const batches = buildAdaptiveBatches(rows, { fileName, defaultType: type, totalRows: rows.length });

    setBgDock(true, `☁️ দ্রুত আপলোড চলছে: ${fileName}`, 2, `০ / ${rows.length} প্রশ্ন প্রসেস হচ্ছে`);

    try {
      for (let bIdx = 0; bIdx < batches.length; bIdx++) {
        const batch = batches[bIdx];
        const isLastBatch = bIdx === batches.length - 1;
        const offset = processedCount;
        processedCount += batch.length;

        const pct = Math.min(99, Math.round((processedCount / rows.length) * 100));
        setBgDock(true, `☁️ দ্রুত আপলোড চলছে (${pct}%)`, pct, `${processedCount} / ${rows.length} প্রশ্ন শিট ট্যাবে যাচ্ছে...`);

        const meta = { fileName, defaultType: type, offset, totalRows: rows.length, prevImported: imported, prevFailed: failed, prevDuplicates: duplicates, isLastBatch };
        try {
          const res = await sendBulkBatchWithRetry(batch, meta);
          imported += Number(res.imported) || 0;
          failed += Number(res.failed) || 0;
          duplicates += Number(res.duplicates) || 0;
          if (Array.isArray(res.errors)) allErrors.push(...res.errors);
        } catch (batchErr) {
          if (batch.length > 1) {
            for (let k = 0; k < batch.length; k++) {
              const singleLast = isLastBatch && k === batch.length - 1;
              const singleMeta = { fileName, defaultType: type, offset: offset + k, totalRows: rows.length, prevImported: imported, prevFailed: failed, prevDuplicates: duplicates, isLastBatch: singleLast };
              try {
                const sRes = await sendBulkBatchWithRetry([batch[k]], singleMeta, 2);
                imported += Number(sRes.imported) || 0;
                failed += Number(sRes.failed) || 0;
                duplicates += Number(sRes.duplicates) || 0;
                if (Array.isArray(sRes.errors)) allErrors.push(...sRes.errors);
              } catch (singleErr) {
                failed++;
                allErrors.push(`Row ${offset + k + 2}: ${singleErr.message}`);
              }
            }
          } else {
            failed += batch.length;
            allErrors.push(`Row ${offset + 2}: ${batchErr.message}`);
          }
        }
      }

      setBgDock(true, "✅ ব্যাকগ্রাউন্ড আপলোড সম্পন্ন", 100, `সফল: ${imported} • ডুপ্লিকেট: ${duplicates} • ব্যর্থ: ${failed}`);
      $("bulkSummaryReport").classList.remove("hidden");
      $("bulkSummaryReport").innerHTML = `
        <b>${imported > 0 || duplicates > 0 ? "✅ বাল্ক ইমপোর্ট সম্পন্ন হয়েছে:" : "⚠️ বাল্ক ইমপোর্ট রিপোর্ট:"}</b><br>
        • মোট সারি: <b>${rows.length}</b> | সফল: <b style="color:#059669">${imported}</b> | ডুপ্লিকেট: <b style="color:#d97706">${duplicates}</b> | ব্যর্থ: <b style="color:#dc2626">${failed}</b>
        ${allErrors.length ? `<div style="margin-top:6px;color:#b91c1c;font-size:12px"><b>ত্রুটিসমূহ:</b> ${esc(allErrors.slice(0, 10).join(" | "))}</div>` : ""}
      `;
      try { await refresh(); } catch (_) {}
      if (imported > 0) msg(`সফলভাবে ${imported}টি প্রশ্ন ইমপোর্ট হয়েছে!`);
    } catch (err) {
      setBgDock(true, "⚠️ আপলোডে সমস্যা হয়েছে", 100, err.message);
      msg(err.message);
    } finally {
      $("confirmBulkBtn").disabled = false;
      $("cancelBulkBtn").disabled = false;
    }
  };
}

/* RICH QUESTION EDITOR (ADMIN ONLY) */
document.querySelectorAll("[data-open-entry]").forEach(btn => {
  btn.onclick = () => {
    if (!S.isAdmin) return msg("শুধুমাত্র অ্যাডমিন নতুন প্রশ্ন যুক্ত করতে পারেন।");
    openQ(null, btn.dataset.openEntry);
  };
});

function openQ(item = null, defaultType = "MCQ") {
  if (!S.isAdmin) return msg("শুধুমাত্র অ্যাডমিন প্রশ্ন যুক্ত বা এডিট করতে পারেন।");
  const x = item || {};
  const isPolyMode = defaultType === "MCQ_POLY" || Boolean(x.isPoly);
  const qType = defaultType === "MCQ_POLY" ? "MCQ" : (x.type || defaultType);
  const subQs = Array.isArray(x.subQuestions) ? x.subQuestions : [];
  const getSub = idx => subQs[idx]?.text || "";

  $("modalTitle").textContent = item
    ? "প্রশ্ন সম্পাদনা করুন (Edit Question)"
    : (defaultType === "MCQ_POLY" ? "নতুন বহুপদী সমাপ্তিসূচক MCQ (i, ii, iii) যুক্ত করুন" : `নতুন ${qType} যুক্ত করুন`);
  $("questionForm").dataset.id = x.id || "";
  $("questionForm").dataset.isPoly = isPolyMode ? "1" : "0";

  const defaultPolyOpts = [
    { text: "i ও ii", correct: true },
    { text: "i ও iii", correct: false },
    { text: "ii ও iii", correct: false },
    { text: "i, ii ও iii", correct: false }
  ];
  const initialOpts = x.options && x.options.length ? x.options : (defaultType === "MCQ_POLY" ? defaultPolyOpts : []);

  $("questionFields").innerHTML = `
    <div class="qformgrid">
      <div class="formgroup"><label>প্রশ্নের ধরন (Question Type)</label>
        <select name="type" id="qTypeSelect" required>
          ${TYPES.map(t => `<option value="${t}" ${qType === t ? "selected" : ""}>${t}</option>`).join("")}
        </select>
      </div>
      <div class="formgroup"><label>শ্রেণি (Class)</label>
        <select name="classId" id="qClassSelect"><option value="">শ্রেণি নির্বাচন করুন</option>
          ${S.classes.map(c => `<option value="${c.id}" ${String(x.classId) === String(c.id) ? "selected" : ""}>${esc(c.name)}</option>`).join("")}
        </select>
      </div>
      <div class="formgroup"><label>বিষয় (Subject) *</label>
        <select name="subjectId" id="qSubjSelect" required><option value="">বিষয় নির্বাচন করুন</option>
          ${S.subjects.map(s => `<option value="${s.id}" ${String(x.subjectId) === String(s.id) ? "selected" : ""}>${esc(s.name)}</option>`).join("")}
        </select>
      </div>
      <div class="formgroup"><label>অধ্যায় (Chapter)</label>
        <select name="chapterId" id="qChapSelect"><option value="">অধ্যায় নির্বাচন করুন</option>
          ${S.chapters.map(ch => `<option value="${ch.id}" ${String(x.chapterId) === String(ch.id) ? "selected" : ""}>${esc(ch.name)}</option>`).join("")}
        </select>
      </div>
      <div class="formgroup"><label>টপিক (Topic)</label>
        <select name="topicId" id="qTopicSelect"><option value="">টপিক (ঐচ্ছিক)</option>
          ${S.topics.map(tp => `<option value="${tp.id}" ${String(x.topicId) === String(tp.id) ? "selected" : ""}>${esc(tp.name)}</option>`).join("")}
        </select>
      </div>
      <div class="formgroup"><label>নম্বর (Marks)</label><input name="marks" type="number" step="0.5" value="${esc(x.marks || (qType === "CQ" ? 10 : 1))}"></div>
      <div class="formgroup"><label>কঠিনতার মান / স্তর (Difficulty)</label>
        <select name="difficulty">
          ${["Easy", "Medium", "Hard"].map(d => `<option ${x.difficulty === d ? "selected" : ""}>${d}</option>`).join("")}
        </select>
      </div>
      <div class="formgroup"><label>প্রশ্নের উৎস (Source)</label>
        <select name="sourceType">
          ${["Own Questions", "Board Questions", "School Questions", "College Questions", "Model Test Questions", "Admission Questions"].map(s => `<option ${x.sourceType === s ? "selected" : ""}>${s}</option>`).join("")}
        </select>
      </div>
      <div class="formgroup"><label>বোর্ড / প্রতিষ্ঠানের নাম</label><input name="board" value="${esc(x.board || "")}" placeholder="যেমন: Dhaka / Faujdarhat Cadet College"></div>
      <div class="formgroup"><label>পরীক্ষার সাল (Year)</label><input name="year" type="number" value="${esc(x.year || "")}" placeholder="2026"></div>
      <div class="formgroup"><label>ভাষা (Language)</label>
        <select name="language">
          ${["Bangla", "English", "Both"].map(l => `<option ${x.language === l ? "selected" : ""}>${l}</option>`).join("")}
        </select>
      </div>
      <div class="formgroup"><label>ট্যাগ (Tags)</label><input name="tags" value="${esc(x.tags || "")}" placeholder="faraday, cell, organic"></div>

      <div class="formgroup wide">
        <label>প্রশ্ন / উদ্দীপক (LaTeX Math সাপোর্টেড)</label>
        <div class="editor-toolbar">
          <button type="button" class="tb-btn" data-wrap="**"><b>B</b></button>
          <button type="button" class="tb-btn" data-wrap="*"><i>I</i></button>
          <button type="button" class="tb-btn" data-insert="^{2}">x²</button>
          <button type="button" class="tb-btn" data-insert="_{2}">x₂</button>
          <button type="button" class="tb-btn" data-insert="$\\frac{a}{b}$">Fraction</button>
          <button type="button" class="tb-btn" data-insert="$\\sqrt{x}$">√ Root</button>
          <button type="button" class="tb-btn" data-insert="$\\int_{a}^{b} f(x)dx$">∫ Int</button>
          <button type="button" class="tb-btn" data-insert="$\\frac{d}{dx}$">d/dx</button>
          <button type="button" class="tb-btn" data-insert="$\\sum_{i=1}^{n}$">∑ Sum</button>
          <button type="button" class="tb-btn" data-insert="$\\alpha, \\beta, \\theta, \\Delta, \\pi$">α β θ</button>
          <button type="button" class="tb-btn" data-insert="$\\rightarrow$">→</button>
          <button type="button" class="tb-btn" data-insert="$\\rightleftharpoons$">⇌</button>
          <button type="button" class="tb-btn" id="insertPolyStmtBtn" style="background:#ccfbf1;color:#0f766e;font-weight:700">+ বহুপদী বিবৃতি (i, ii, iii)</button>
        </div>
        <textarea name="text" id="qTextArea" required placeholder="এখানে প্রশ্ন বা উদ্দীপক লিখুন...">${esc(x.text || "")}</textarea>
        <div class="math-panel">
          <small style="font-weight:700;color:#475569">লাইভ প্রিভিউ:</small>
          <div id="mathLivePreview" class="math-live-box">${esc(x.text || "")}</div>
        </div>
      </div>

      <div class="formgroup wide ${qType !== "MCQ" ? "hidden" : ""}" id="polyGroup" style="background:#f0fdfa;padding:12px;border-radius:10px;border:1px solid #99f6e4">
        <div class="rowbetween" style="margin-bottom:6px">
          <label style="margin:0;color:#0f766e">বহুপদী সমাপ্তিসূচক বিবৃতিসমূহ (i, ii, iii)</label>
          <button type="button" class="ghost" id="fillPolyOptionsBtn" style="padding:3px 9px;font-size:12px">⚡ অপশনে i ও ii, i ও iii... বসান</button>
        </div>
        <div class="qformgrid">
          <input id="poly_i" placeholder="i. প্রথম বিবৃতি...">
          <input id="poly_ii" placeholder="ii. দ্বিতীয় বিবৃতি...">
          <input id="poly_iii" placeholder="iii. তৃতীয় বিবৃতি...">
          <input id="poly_footer" value="${defaultType === "MCQ_POLY" ? "নিচের কোনটি সঠিক?" : ""}" placeholder="যেমন: নিচের কোনটি সঠিক?">
        </div>
      </div>

      <div class="formgroup wide ${qType !== "MCQ" ? "hidden" : ""}" id="optionsGroup">
        <label>MCQ অপশনসমূহ (সঠিক উত্তরের পাশে টিক দিন)</label>
        <div class="qformgrid">
          ${[0, 1, 2, 3].map(idx => {
            const opt = initialOpts[idx] || {};
            const ltr = ["ক (A)", "খ (B)", "গ (C)", "ঘ (D)"][idx];
            return `<div style="display:flex;gap:6px;align-items:center">
              <input type="radio" name="correctOpt" value="${idx}" ${opt.correct || (idx === 0 && !initialOpts.length) ? "checked" : ""} style="width:auto">
              <input name="opt_${idx}" id="opt_${idx}" value="${esc(opt.text || "")}" placeholder="অপশন ${ltr}">
            </div>`;
          }).join("")}
        </div>
        <div style="margin-top:8px"><label>ব্যাখ্যা (Explanation - ঐচ্ছিক)</label><input name="explanation" value="${esc(x.explanation || "")}"></div>
      </div>

      <div class="formgroup wide ${qType !== "CQ" ? "hidden" : ""}" id="cqGroup">
        <label>সৃজনশীল উপ-প্রশ্নসমূহ (ক, খ, গ, ঘ)</label>
        <div class="qformgrid">
          <input name="cq_a" value="${esc(getSub(0))}" placeholder="ক (জ্ঞানমূলক - ১ নম্বর)">
          <input name="cq_b" value="${esc(getSub(1))}" placeholder="খ (অনুধাবনমূলক - ২ নম্বর)">
          <input name="cq_c" value="${esc(getSub(2))}" placeholder="গ (প্রয়োগমূলক - ৩ নম্বর)">
          <input name="cq_d" value="${esc(getSub(3))}" placeholder="ঘ (উচ্চতর দক্ষতা - ৪ নম্বর)">
        </div>
      </div>

      <div class="formgroup wide">
        <label>ছবি / ডায়াগ্রাম যুক্ত করুন (Google Drive-এ সংরক্ষিত হবে)</label>
        <div class="qformgrid">
          <input type="file" name="imageFile" accept="image/*">
          <input name="imageCaption" value="${esc(x.imageCaption || "")}" placeholder="ছবির ক্যাপশন (Caption)">
          <select name="imageAlign">
            <option value="center" ${x.imageAlign === "center" ? "selected" : ""}>Center Align</option>
            <option value="left" ${x.imageAlign === "left" ? "selected" : ""}>Left Align</option>
            <option value="right" ${x.imageAlign === "right" ? "selected" : ""}>Right Align</option>
          </select>
          <select name="imageWidth">
            <option value="100%" ${x.imageWidth === "100%" ? "selected" : ""}>Full Width (100%)</option>
            <option value="70%" ${x.imageWidth === "70%" ? "selected" : ""}>Medium (70%)</option>
            <option value="45%" ${x.imageWidth === "45%" ? "selected" : ""}>Compact (45%)</option>
          </select>
        </div>
        ${x.imageUrl ? `<img src="${esc(x.imageUrl)}" style="max-height:110px;margin-top:8px;border-radius:6px">` : ""}
      </div>
    </div>
  `;

  $("modal").classList.remove("hidden");

  const subjSel = $("qSubjSelect"), chapSel = $("qChapSelect");
  subjSel.onchange = () => {
    const sid = subjSel.value;
    const filteredChaps = S.chapters.filter(c => !sid || String(c.subjectId) === String(sid));
    chapSel.innerHTML = `<option value="">অধ্যায় নির্বাচন করুন</option>` + filteredChaps.map(c => `<option value="${c.id}">${esc(c.name)}</option>`).join("");
  };

  $("qTypeSelect").onchange = e => {
    const val = e.target.value;
    $("optionsGroup").classList.toggle("hidden", val !== "MCQ");
    $("polyGroup").classList.toggle("hidden", val !== "MCQ");
    $("cqGroup").classList.toggle("hidden", val !== "CQ");
  };

  const ta = $("qTextArea"), live = $("mathLivePreview");
  const updateLive = () => {
    const p1 = $("poly_i")?.value.trim();
    const p2 = $("poly_ii")?.value.trim();
    const p3 = $("poly_iii")?.value.trim();
    const pf = $("poly_footer")?.value.trim();
    let combined = ta.value;
    if (p1 || p2 || p3) {
      combined += "\n" + [p1 ? `i. ${p1}` : "", p2 ? `ii. ${p2}` : "", p3 ? `iii. ${p3}` : "", pf].filter(Boolean).join("\n");
    }
    live.innerHTML = esc(combined).replace(/\n/g, "<br>");
    renderMath(live);
  };
  ta.oninput = updateLive;
  ["poly_i", "poly_ii", "poly_iii", "poly_footer"].forEach(pid => {
    if ($(pid)) $(pid).oninput = updateLive;
  });
  updateLive();

  $("fillPolyOptionsBtn").onclick = () => {
    $("opt_0").value = "i ও ii";
    $("opt_1").value = "i ও iii";
    $("opt_2").value = "ii ও iii";
    $("opt_3").value = "i, ii ও iii";
    updateLive();
  };

  $("insertPolyStmtBtn").onclick = () => {
    $("poly_i").focus();
    $("fillPolyOptionsBtn").click();
  };

  document.querySelectorAll("[data-insert]").forEach(b => {
    b.onclick = () => {
      const start = ta.selectionStart, end = ta.selectionEnd;
      ta.value = ta.value.slice(0, start) + b.dataset.insert + ta.value.slice(end);
      ta.focus();
      updateLive();
    };
  });
  document.querySelectorAll("[data-wrap]").forEach(b => {
    b.onclick = () => {
      const start = ta.selectionStart, end = ta.selectionEnd, w = b.dataset.wrap;
      ta.value = ta.value.slice(0, start) + w + ta.value.slice(start, end) + w + ta.value.slice(end);
      updateLive();
    };
  });
}

if ($("closeModal")) $("closeModal").onclick = () => $("modal").classList.add("hidden");
if ($("cancelModal")) $("cancelModal").onclick = () => $("modal").classList.add("hidden");

async function fileData(file) {
  return new Promise((resolve, reject) => {
    const img = new Image(), reader = new FileReader();
    reader.onload = () => {
      img.onload = () => {
        const c = document.createElement("canvas");
        const scale = Math.min(1, 1100 / Math.max(img.width, img.height));
        c.width = Math.round(img.width * scale);
        c.height = Math.round(img.height * scale);
        c.getContext("2d").drawImage(img, 0, 0, c.width, c.height);
        resolve(c.toDataURL("image/jpeg", 0.72));
      };
      img.onerror = () => reject(new Error("ছবি পড়া যায়নি।"));
      img.src = reader.result;
    };
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

async function uploadImage(data) {
  const base = data.split(",")[1], mime = data.match(/^data:(.*?);/)[1], name = "qbp_" + Date.now() + ".jpg";
  const start = await api("imageStart", { name, mime, total: base.length });
  const id = start.uploadId;
  for (let i = 0; i < base.length; i += 1800) {
    await api("imageChunk", { uploadId: id, index: Math.floor(i / 1800), chunk: base.slice(i, i + 1800) });
  }
  const done = await api("imageFinish", { uploadId: id, total: Math.ceil(base.length / 1800) });
  return done.url;
}

if ($("questionForm")) {
  $("questionForm").onsubmit = async e => {
    e.preventDefault();
    if (!S.isAdmin) return msg("শুধুমাত্র অ্যাডমিন প্রশ্ন সংরক্ষণ করতে পারেন।");
    const f = e.currentTarget, fd = new FormData(f), raw = Object.fromEntries(fd.entries());
    try {
      const file = f.querySelector('[name="imageFile"]').files[0];
      const correctIdx = Number(raw.correctOpt ?? 0);
      const options = [0, 1, 2, 3]
        .map(i => ({ text: String(raw["opt_" + i] || "").trim(), correct: i === correctIdx }))
        .filter(o => o.text);
      const subQuestions = ["a", "b", "c", "d"]
        .map((ltr, idx) => ({ label: ["ক", "খ", "গ", "ঘ"][idx], text: String(raw["cq_" + ltr] || "").trim(), marks: idx + 1 }))
        .filter(sq => sq.text);

      let finalQuestionText = String(raw.text || "").trim();
      const p1 = $("poly_i")?.value.trim();
      const p2 = $("poly_ii")?.value.trim();
      const p3 = $("poly_iii")?.value.trim();
      const pf = $("poly_footer")?.value.trim();
      const hasPolyInputs = Boolean(p1 || p2 || p3);
      if (raw.type === "MCQ" && hasPolyInputs) {
        finalQuestionText += "\n" + [p1 ? `i. ${p1}` : "", p2 ? `ii. ${p2}` : "", p3 ? `iii. ${p3}` : "", pf].filter(Boolean).join("\n");
      }

      const isPoly = Boolean(f.dataset.isPoly === "1" || hasPolyInputs || isPolyTextFrontend(finalQuestionText));

      const payload = {
        type: raw.type, isPoly, classId: raw.classId, subjectId: raw.subjectId, chapterId: raw.chapterId, topicId: raw.topicId,
        marks: Number(raw.marks) || 1, difficulty: raw.difficulty, sourceType: raw.sourceType, board: raw.board,
        year: raw.year, language: raw.language, tags: raw.tags, text: finalQuestionText, explanation: raw.explanation || "",
        options, subQuestions, imageCaption: raw.imageCaption || "", imageAlign: raw.imageAlign, imageWidth: raw.imageWidth, active: true
      };

      if (file) {
        msg("ছবি Google Drive-এ আপলোড হচ্ছে...");
        payload.imageUrl = await uploadImage(await fileData(file));
      } else {
        payload.imageUrl = S.questions.find(q => String(q.id) === String(f.dataset.id))?.imageUrl || "";
      }

      await api("saveQuestion", { id: f.dataset.id, data: payload });
      $("modal").classList.add("hidden");
      await refresh();
      msg("প্রশ্ন সফলভাবে সংরক্ষিত হয়েছে।");
    } catch (err) {
      msg(err.message);
    }
  };
}

function isPolyTextFrontend(txt) {
  const s = String(txt || "");
  return /\bi\.\s/i.test(s) && /\bii\.\s/i.test(s);
}

/* SMART CASCADING FILTERS, QUESTION BANK & PUBLIC PERMISSIONS */
function renderFilters() {
  if (!$("fClass")) return;
  const curCls = $("fClass").value;
  $("fClass").innerHTML = `<option value="">সব শ্রেণি (Class)</option>` + S.classes.map(x => `<option value="${x.id}">${esc(x.name)}</option>`).join("");
  $("fClass").value = S.classes.some(c => String(c.id) === String(curCls)) ? curCls : "";

  const activeCls = $("fClass").value;
  const availSubjects = S.subjects.filter(s => !activeCls || !s.classId || String(s.classId) === String(activeCls));
  const curSub = $("fSubject").value;
  $("fSubject").innerHTML = `<option value="">সব বিষয় (Subject)</option>` + availSubjects.map(x => `<option value="${x.id}">${esc(x.name)}</option>`).join("");
  $("fSubject").value = availSubjects.some(s => String(s.id) === String(curSub)) ? curSub : "";

  const activeSub = $("fSubject").value;
  const availChapters = S.chapters.filter(c =>
    (!activeSub || String(c.subjectId) === String(activeSub)) &&
    (!activeCls || !c.classId || String(c.classId) === String(activeCls))
  );
  const curChap = $("fChapter").value;
  $("fChapter").innerHTML = `<option value="">সব অধ্যায় (Chapter)</option>` + availChapters.map(x => `<option value="${x.id}">${esc(x.name)}</option>`).join("");
  $("fChapter").value = availChapters.some(c => String(c.id) === String(curChap)) ? curChap : "";

  fillTopics("fTopic", $("fChapter").value, availChapters);
  if ($("bulkMoveChapter")) {
    const curBulkChap = $("bulkMoveChapter").value;
    $("bulkMoveChapter").innerHTML = `<option value="">অধ্যায় পরিবর্তন করুন...</option>` + S.chapters.map(x => `<option value="${x.id}">${esc(x.name)}</option>`).join("");
    $("bulkMoveChapter").value = S.chapters.some(c => String(c.id) === String(curBulkChap)) ? curBulkChap : "";
  }

  if ($("fBoard")) {
    const bCur = $("fBoard").value;
    $("fBoard").innerHTML = `<option value="">সব বোর্ড</option>` + S.boards.map(b => `<option value="${esc(b.name)}">${esc(b.name)}</option>`).join("");
    $("fBoard").value = S.boards.some(b => String(b.name) === String(bCur)) ? bCur : "";
  }
}

function filteredQuestions() {
  if (!$("search")) return [...S.questions];
  const q = $("search").value.toLowerCase().trim();
  const cls = $("fClass").value, sub = $("fSubject").value, chap = $("fChapter").value;
  const type = $("fType").value, src = $("fSource").value, brd = $("fBoard").value;
  const yr = $("fYear").value.trim(), diff = $("fDifficulty").value, lang = $("fLanguage").value;
  const fav = $("fFavOnly").checked;
  const sortMode = $("fSort").value || "newest";

  const list = (S.isAdmin ? S.questions : groupedQuestions(S.questions)).filter(x => {
    const optText = Array.isArray(x.options) ? x.options.map(o => o.text).join(" ") : "";
    return (
      (!q || [x.text, ...(x.subQuestions||[]).map(v=>v.text), optText, x.board, x.year, x.tags, clsName(x.classId), subjName(x.subjectId), chapName(x.chapterId)].join(" ").toLowerCase().includes(q)) &&
      (!cls || String(x.classId) === String(cls)) &&
      (!sub || String(x.subjectId) === String(sub)) &&
      (!chap || String(x.chapterId) === String(chap)) && (!$("fTopic").value || x.topicId===$("fTopic").value) &&
      (!type || x.type === type) &&
      (!src || x.sourceType === src) &&
      (!brd || boardMatch(x,brd)) &&
      (!yr || String(x.year).split(/[^0-9০-৯]+/).includes(yr)) &&
      (!diff || normKey(x.difficulty) === normKey(diff)) &&
      (!lang || normKey(x.language) === normKey(lang)) &&
      (!fav || x.favourite)
    );
  });

  if (sortMode === "oldest") return list;
  if (sortMode === "marks_desc") return [...list].sort((a, b) => (Number(b.marks) || 0) - (Number(a.marks) || 0));
  if (sortMode === "marks_asc") return [...list].sort((a, b) => (Number(a.marks) || 0) - (Number(b.marks) || 0));
  return [...list].reverse();
}

if ($("fClass")) {
  $("fClass").addEventListener("change", () => { renderFilters(); renderBank(); });
  $("fSubject").addEventListener("change", () => { renderFilters(); renderBank(); });
  ["search", "fTopic", "fChapter", "fType", "fSource", "fBoard", "fYear", "fDifficulty", "fLanguage", "fFavOnly", "fSort"].forEach(id => {
    if ($(id)) $(id).addEventListener(id === "search" || id === "fYear" ? "input" : "change", renderBank);
  });
}

if ($("resetFiltersBtn")) {
  $("resetFiltersBtn").onclick = () => {
    ["search", "fClass", "fSubject", "fChapter", "fTopic", "fType", "fSource", "fBoard", "fYear", "fDifficulty", "fLanguage"].forEach(id => { if ($(id)) $(id).value = ""; });
    if ($("fSort")) $("fSort").value = "newest";
    if ($("fFavOnly")) $("fFavOnly").checked = false;
    renderFilters();
    renderBank();
  };
}

if ($("viewTableBtn")) $("viewTableBtn").onclick = () => { S.viewMode = "table"; $("viewTableBtn").classList.add("active"); $("viewCardBtn")?.classList.remove("active"); renderBank(); };
if ($("viewCardBtn")) $("viewCardBtn").onclick = () => { S.viewMode = "card"; $("viewCardBtn").classList.add("active"); $("viewTableBtn")?.classList.remove("active"); renderBank(); };

function renderOptionsBlockHtml(q) {
  if(q.type==='CQ') return `<div class="cq-card-content">${q.imageUrl?`<img src="${esc(q.imageUrl)}" alt="উদ্দীপকের চিত্র">`:''}${(q.subQuestions||[]).map((v,i)=>`<div class="cq-card-row"><b>${esc(v.label||'কখগঘ'[i])}.</b><span>${esc(v.text).replace(/\n/g,'<br>')}</span><small>${esc(v.marks||i+1)}</small></div>`).join('')}${q.explanation?`<details onclick="event.stopPropagation()"><summary>উত্তর ও ব্যাখ্যা</summary>${esc(q.explanation).replace(/\n/g,'<br>')}</details>`:''}</div>`;

  if (!Array.isArray(q.options) || !q.options.length) return "";
  return `<div class="bank-opt-mini-grid">
    ${q.options.map((o, idx) => `
      <div class="bank-opt-item ${o.correct ? "is-ans" : ""}">
        <span class="opt-lbl">${getOptLabel(idx, "bn")}</span>
        <span class="opt-txt">${esc(o.text)} ${o.correct ? '<span class="pro-tick">✓</span>' : ""}</span>
      </div>
    `).join("")}
  </div>`;
}

function renderActionButtonsHtml(x) {
  const viewBtn = `<button type="button" class="actionbtn" onclick="openViewQ('${x.id}')" title="View">👁️ ভিউ</button>`;
  const addPaperBtn = `<button type="button" class="actionbtn secondary" onclick="addSingleToPaper('${x.id}')" title="Add to Paper">+ প্রশ্নপত্র</button>`;
  if (!S.isAdmin) {
    return `${viewBtn} ${addPaperBtn}`;
  }
  return `
    ${viewBtn}
    ${addPaperBtn}
    <button type="button" class="actionbtn ${x.favourite ? "fav-on" : ""}" onclick="toggleFav('${x.id}')" title="Favourite">★</button>
    <button type="button" class="actionbtn" onclick="editQ('${x.id}')" title="Edit">✏️</button>
    <button type="button" class="actionbtn" onclick="dupQ('${x.id}')" title="Duplicate">📋</button>
    <button type="button" class="actionbtn" onclick="delQ('${x.id}')" title="Delete">🗑️</button>
  `;
}

function questionPage(rows,id,redraw) {
  const pager=$(id);
  if(!pager)return rows;
  const count=Math.ceil(rows.length/50);
  const page=Math.max(0,Math.min(Number(pager.dataset.page)||0,count-1));
  pager.dataset.page=page;
  pager.hidden=count<2;
  pager.replaceChildren();
  for(const [label,step] of [["Previous",-1],[(page+1)+" / "+count,0],["Next",1]]){
    if(!step){const info=document.createElement("span");info.textContent=label;pager.append(info);continue;}
    const button=document.createElement("button");button.type="button";button.textContent=label;
    button.disabled=page+step<0||page+step>=count;
    button.onclick=()=>{pager.dataset.page=page+step;redraw();};pager.append(button);
  }
  return rows.slice(page*50,page*50+50);
}
function renderBank() {
  if (!$("questionRows") || !$("cardViewWrap")) return;
  const allRows = filteredQuestions();
  const rows = questionPage(allRows,"bankPager",renderBank);
  if ($("questionCount")) $("questionCount").textContent = `${rows.length} টি প্রশ্ন পাওয়া গেছে`;
  if ($("bankEmpty")) $("bankEmpty").classList.toggle("hidden", rows.length > 0);
  updateBulkBar();

  if ($("tableViewWrap")) $("tableViewWrap").classList.toggle("hidden", S.viewMode !== "table");
  $("cardViewWrap").classList.toggle("hidden", S.viewMode !== "card");

  if (S.viewMode === "table") {
    $("questionRows").innerHTML = rows.map(x => `<tr>
      <td><input type="checkbox" class="row-chk" value="${x.id}" ${S.selectedIds.has(String(x.id)) ? "checked" : ""}></td>
      <td>
        <div class="q-stem-text ${x.type==='CQ'?'table-cq':''}">${esc(x.text).replace(/\n/g, "<br>")}${x.imageUrl ? " 🖼️" : ""}</div>
        ${renderOptionsBlockHtml(x)}
      </td>
      <td><span class="badge">${esc(x.type)}</span><br><small>${x.marks || 1} নম্বর</small></td>
      <td><b>${esc(clsName(x.classId))}</b> • ${esc(subjName(x.subjectId))}<br><small>${esc(chapName(x.chapterId))}</small></td>
      <td>${(x.occurrences||[x]).map(o=>`<div class="source-pair">${esc(o.board||x.sourceType||"—")} · ${esc(o.year||"—")}</div>`).join("")}</td>
      <td>${esc(x.difficulty || "Medium")}</td>
      <td>${renderActionButtonsHtml(x)}</td>
    </tr>`).join("");
    renderMath($("questionRows"));
  } else {
    $("cardViewWrap").innerHTML = rows.map(x => proCard(x)).join("");
    renderMath($("cardViewWrap"));
  }

  document.querySelectorAll(".row-chk").forEach(chk => {
    chk.onchange = () => {
      if (chk.checked) S.selectedIds.add(chk.value);
      else S.selectedIds.delete(chk.value);
      chk.closest(".q-card")?.classList.toggle("picked-card",chk.checked);
      updateBulkBar();
    };
  });
}

if ($("selectAllRows")) {
  $("selectAllRows").onchange = e => {
    const rows = filteredQuestions();
    if (e.target.checked) rows.forEach(r => S.selectedIds.add(String(r.id)));
    else S.selectedIds.clear();
    renderBank();
  };
}

function updateBulkBar() {
  if ($("bulkActionBar")) $("bulkActionBar").classList.toggle("hidden", S.selectedIds.size === 0);
  if ($("selectedCount")) $("selectedCount").textContent = S.selectedIds.size;
}

window.openViewQ = id => {
  const q = S.questions.find(x => String(x.id) === String(id));
  if (!q) return;
  $("viewQBody").innerHTML = `
    <p><b>ধরন:</b> ${esc(q.type)} | <b>নম্বর:</b> ${q.marks || 1} | <b>মান:</b> ${esc(q.difficulty)}</p>
    <p><b>শ্রেণি:</b> ${esc(clsName(q.classId))} | <b>বিষয়:</b> ${esc(subjName(q.subjectId))} | <b>অধ্যায়:</b> ${esc(chapName(q.chapterId))}</p>
    <hr>
    <div style="font-size:15.5px;line-height:1.7">${esc(q.text).replace(/\n/g, "<br>")}</div>
    ${q.imageUrl ? `<img src="${esc(q.imageUrl)}" style="max-width:100%;margin:10px 0;border-radius:8px">` : ""}
    ${q.options?.length ? `<ul style="margin-top:10px">${q.options.map((o, i) => `<li><b>${getOptLabel(i, "bn")}</b> ${esc(o.text)}</li>`).join("")}</ul>` : ""}
    ${q.subQuestions?.length ? `<ul style="margin-top:10px">${q.subQuestions.map(s => `<li><b>(${esc(s.label)})</b> ${esc(s.text)}</li>`).join("")}</ul>` : ""}
    ${q.explanation ? `<div class="iconic-explain-box"><div class="iconic-explain-icon">💡</div><div class="iconic-explain-content"><b>ব্যাখ্যা</b><div>${esc(q.explanation)}</div></div></div>` : ""}
  `;
  if(S.isAdmin){const actions=document.createElement('div');actions.className='rowgap';for(const [label,fn] of [['এডিট করুন',()=>{ $('viewQModal').classList.add('hidden');editQ(id);}],['ডিলিট করুন',async()=>{try{await delQ(id);$('viewQModal').classList.add('hidden');}catch(e){msg(e.message);}}]]){const b=document.createElement('button');b.textContent=label;b.onclick=fn;actions.append(b);} $('viewQBody').append(actions);}
  $("viewQModal").classList.remove("hidden");
  renderMath($("viewQBody"));
};
if ($("closeViewQ")) $("closeViewQ").onclick = () => $("viewQModal").classList.add("hidden");

window.editQ = id => {
  if (!S.isAdmin) return msg("শুধুমাত্র অ্যাডমিন প্রশ্ন এডিট করতে পারেন।");
  openQ(S.questions.find(x => String(x.id) === String(id)));
};
window.dupQ = async id => {
  if (!S.isAdmin) return msg("শুধুমাত্র অ্যাডমিন প্রশ্ন ডুপ্লিকেট করতে পারেন।");
  const q = S.questions.find(x => String(x.id) === String(id));
  if (!q) return;
  const copy = { ...q, text: q.text + " (Copy)" };
  delete copy.id;
  await api("saveQuestion", { id: "", data: copy });
  await refresh();
  msg("প্রশ্নটি ডুপ্লিকেট করা হয়েছে।");
};
window.toggleFav = async id => {
  if (!S.isAdmin) return msg("শুধুমাত্র অ্যাডমিন প্রিয় (Favourite) আপডেট করতে পারেন।");
  await api("toggleFavourite", { id });
  await refresh();
};
window.delQ = async id => {
  if (!S.isAdmin) return msg("শুধুমাত্র অ্যাডমিন প্রশ্ন ডিলিট করতে পারেন।");
  if (!confirm("আপনি কি নিশ্চিতভাবে এই প্রশ্নটি ডিলিট করতে চান?")) return;
  await api("deleteQuestion", { id });
  await refresh();
  msg("প্রশ্নটি ডিলিট হয়েছে।");
};
window.addSingleToPaper = id => {
  const q = S.questions.find(x => String(x.id) === String(id));
  if (!q) return;
  S.manualSelectedIds.add(String(id));
  if (!S.paperQuestions.some(x => String(x.id) === String(id))) {
    S.paperQuestions.push({ ...JSON.parse(JSON.stringify(q)), section: q.type });
    renderPaper();
    msg("প্রশ্নটি প্রশ্নপত্রে যুক্ত হয়েছে।");
  } else {
    msg("এই প্রশ্নটি ইতোমধ্যে প্রশ্নপত্রে আছে।");
  }
};

if ($("applyBulkEditBtn")) {
  $("applyBulkEditBtn").onclick = async () => {
    if (!S.isAdmin) return msg("শুধুমাত্র অ্যাডমিন বাল্ক এডিট করতে পারেন।");
    const ids = [...S.selectedIds];
    const updates = {};
    if ($("bulkMoveChapter").value) updates.chapterId = $("bulkMoveChapter").value;
    if ($("bulkSetDiff").value) updates.difficulty = $("bulkSetDiff").value;
    if (!Object.keys(updates).length) return msg("পরিবর্তনের জন্য অধ্যায় বা মান নির্বাচন করুন।");
    await api("bulkUpdateQuestions", { ids, updates });
    S.selectedIds.clear();
    await refresh();
    msg("নির্বাচিত প্রশ্নগুলো আপডেট হয়েছে।");
  };
}

if ($("bulkDeleteBtn")) {
  $("bulkDeleteBtn").onclick = async () => {
    if (!S.isAdmin) return msg("শুধুমাত্র অ্যাডমিন প্রশ্ন ডিলিট করতে পারেন।");
    const ids = [...S.selectedIds];
    if (!confirm(`আপনি কি নিশ্চিতভাবে ${ids.length}টি প্রশ্ন ডিলিট করতে চান?`)) return;
    await api("bulkDeleteQuestions", { ids });
    S.selectedIds.clear();
    await refresh();
    msg("নির্বাচিত প্রশ্নগুলো ডিলিট হয়েছে।");
  };
}

if ($("addSelectedToPaperBtn")) {
  $("addSelectedToPaperBtn").onclick = () => {
    [...S.selectedIds].forEach(id => window.addSingleToPaper(id));
    nav("paper");
    renderPaper();
  };
}

if ($("exportBtn")) {
  $("exportBtn").onclick = async () => {
    if (!S.isAdmin) return msg("এক্সেল এক্সপোর্ট শুধুমাত্র অ্যাডমিনের জন্য সংরক্ষিত।");
    if (!await loadSpreadsheetLibrary()) return msg("Excel লাইব্রেরি লোড হয়নি।");
    const data = filteredQuestions().map(x => ({
      Class: clsName(x.classId), Subject: subjName(x.subjectId), Chapter: chapName(x.chapterId),
      Type: x.type, Question: x.text, Marks: x.marks, Difficulty: x.difficulty, Source: x.sourceType, Board: x.board, Year: x.year
    }));
    const ws = XLSX.utils.json_to_sheet(data), wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Questions");
    XLSX.writeFile(wb, "QuestionBankPro_Filtered_Export.xlsx");
  };
}

/* SMART PAPER GENERATOR */
function updatePaperTopBadges() {
  if ($("manualPickedBadge")) $("manualPickedBadge").textContent = S.manualSelectedIds.size;
  if ($("manualBtnCount")) $("manualBtnCount").textContent = S.manualSelectedIds.size;
  if ($("previewCountBadge")) $("previewCountBadge").textContent = S.paperQuestions.length;
}

function switchPaperSubTab(tabName) {
  document.querySelectorAll("[data-ptab]").forEach(btn => {
    btn.classList.toggle("active", btn.dataset.ptab === tabName);
  });
  if (tabName === "manual") {
    if ($("paperTab-auto")) $("paperTab-auto").classList.add("hidden");
    if ($("paperTab-manual")) $("paperTab-manual").classList.remove("hidden");
    renderManualFilters();
    renderManualCards();
  } else {
    if ($("paperTab-manual")) $("paperTab-manual").classList.add("hidden");
    if ($("paperTab-auto")) $("paperTab-auto").classList.remove("hidden");
    if (tabName === "preview" && S.paperQuestions.length && $("paperPreview")) {
      renderPaper();
      $("paperPreview").scrollIntoView({ behavior: "smooth", block: "start" });
    }
  }
}

document.querySelectorAll("[data-ptab]").forEach(btn => {
  btn.onclick = () => switchPaperSubTab(btn.dataset.ptab);
});

function renderManualFilters() {
  const mCls = $("mClass");
  if (!mCls) return;
  const curCls = mCls.value;
  mCls.innerHTML = `<option value="">সব শ্রেণি</option>` + S.classes.map(x => `<option value="${x.id}">${esc(x.name)}</option>`).join("");
  mCls.value = S.classes.some(c => String(c.id) === String(curCls)) ? curCls : "";

  const activeCls = mCls.value;
  const subs = S.subjects.filter(s => !activeCls || !s.classId || String(s.classId) === String(activeCls));
  const curSub = $("mSubject").value;
  $("mSubject").innerHTML = `<option value="">সব বিষয়</option>` + subs.map(x => `<option value="${x.id}">${esc(x.name)}</option>`).join("");
  $("mSubject").value = subs.some(s => String(s.id) === String(curSub)) ? curSub : "";

  const activeSub = $("mSubject").value;
  const chaps = S.chapters.filter(c =>
    (!activeSub || String(c.subjectId) === String(activeSub)) &&
    (!activeCls || !c.classId || String(c.classId) === String(activeCls))
  );
  const curChap = $("mChapter").value;
  $("mChapter").innerHTML = `<option value="">সব অধ্যায়</option>` + chaps.map(x => `<option value="${x.id}">${esc(x.name)}</option>`).join("");
  $("mChapter").value = chaps.some(c => String(c.id) === String(curChap)) ? curChap : "";

  const topic = $("mTopic"); if (topic) { const oldTopic = topic.value;
  topic.innerHTML = '<option value="">সব টপিক</option>' + S.topics.filter(t=>chaps.some(c=>String(c.id)===String(t.chapterId)) && (!$("mChapter").value || String(t.chapterId)===$("mChapter").value)).map(t=>`<option value="${esc(t.id)}">${esc(t.name)}</option>`).join(""); topic.value=oldTopic; if(topic.selectedIndex<0) topic.value=""; }
  const curBrd = $("mBoard").value;
  $("mBoard").innerHTML = `<option value="">সব বোর্ড</option>` + S.boards.map(b => `<option value="${esc(b.name)}">${esc(b.name)}</option>`).join("");
  $("mBoard").value = S.boards.some(b => String(b.name) === String(curBrd)) ? curBrd : "";
}

function getManualFilteredQuestions() {
  const term = ($("mSearch")?.value || "").toLowerCase().trim();
  const cls = $("mClass")?.value || "";
  const sub = $("mSubject")?.value || "";
  const chap = $("mChapter")?.value || "";
  const type = $("mType")?.value || "";
  const brd = $("mBoard")?.value || "";
  const yr = ($("mYear")?.value || "").trim();
  const diff = $("mDifficulty")?.value || "";

  return groupedQuestions(S.questions).filter(q => {
    const optStr = Array.isArray(q.options) ? q.options.map(o => o.text).join(" ") : "";
    return (
      (!term || [q.text, ...(q.subQuestions||[]).map(v=>v.text), optStr, q.board, q.year, clsName(q.classId), subjName(q.subjectId), chapName(q.chapterId), S.topics.find(t=>t.id===q.topicId)?.name].join(" ").toLowerCase().includes(term)) &&
      (!cls || String(q.classId) === String(cls)) &&
      (!sub || String(q.subjectId) === String(sub)) &&
      (!chap || String(q.chapterId) === String(chap)) &&
      (!$("mTopic").value || String(q.topicId) === $("mTopic").value) &&
      (!type || q.type === type) &&
      (!brd || boardMatch(q,brd)) &&
      (!yr || String(q.year).split(/[^0-9০-৯]+/).includes(yr)) &&
      (!diff || normKey(q.difficulty) === normKey(diff))
    );
  });
}

function renderManualCards() {
  const grid = $("manualCardsGrid");
  if (!grid) return;
  const list = getManualFilteredQuestions();
  if ($("manualCountText")) $("manualCountText").textContent = `${list.length} টি প্রশ্ন পাওয়া গেছে • নির্বাচিত: ${S.manualSelectedIds.size}টি`;
  if ($("manualEmpty")) $("manualEmpty").classList.toggle("hidden", list.length > 0);
  updatePaperTopBadges();

  grid.innerHTML = questionPage(list,"manualPager",renderManualCards).map((q, i) => {
    const picked = S.manualSelectedIds.has(String(q.id));
    return `<div class="q-card ${picked ? "picked-card" : ""}" onclick="toggleManualPick('${q.id}')">
      <div class="qc-top">
        <label onclick="event.stopPropagation()">
          <input type="checkbox" ${picked ? "checked" : ""} onchange="toggleManualPick('${q.id}')">
          <span class="badge">${esc(q.type || "MCQ")}</span>
        </label>
        <span class="muted">#${formatSerialNum(i + 1, "bn")}</span>
      </div>
      <div class="qc-body">
        <div class="q-stem-text"><b>${esc(q.text).replace(/\n/g, "<br>")}</b></div>
        ${renderOptionsBlockHtml(q)}
      </div>
      <div class="qc-meta">${[clsName(q.classId), subjName(q.subjectId), chapName(q.chapterId), q.board, q.year].filter(x => x && x !== "—").map(esc).join(" • ")}</div>
    </div>`;
  }).join("");
  renderMath(grid);
}

window.toggleManualPick = id => {
  const key = String(id);
  if (S.manualSelectedIds.has(key)) S.manualSelectedIds.delete(key);
  else S.manualSelectedIds.add(key);
  renderManualCards();
};

if ($("selectAllManualVisible")) {
  $("selectAllManualVisible").onchange = e => {
    const list = getManualFilteredQuestions();
    if (e.target.checked) list.forEach(q => S.manualSelectedIds.add(String(q.id)));
    else list.forEach(q => S.manualSelectedIds.delete(String(q.id)));
    renderManualCards();
  };
}

if ($("clearManualSelectionBtn")) {
  $("clearManualSelectionBtn").onclick = () => {
    S.manualSelectedIds.clear();
    renderManualCards();
    msg("ম্যানুয়াল সিলেকশন ক্লিয়ার করা হয়েছে।");
  };
}

if ($("applyManualToPaperBtn")) {
  $("applyManualToPaperBtn").onclick = () => {
    if (!S.manualSelectedIds.size) return msg("আগে অন্তত ১টি প্রশ্ন বেছে নিন।");
    const pickedList = groupedQuestions(S.questions)
      .filter(q => S.manualSelectedIds.has(String(q.id)))
      .map(q => ({ ...q, section: q.type || "MCQ" }));
    S.manualBreaks.clear();
    S.paperQuestions = JSON.parse(JSON.stringify(pickedList));
    switchPaperSubTab("auto");
    renderPaper();
    msg(`${pickedList.length}টি বাছাইকৃত প্রশ্ন নিয়ে প্রশ্নপত্র তৈরি হয়েছে!`);
  };
}

if ($("mClass")) {
  $("mClass").addEventListener("change", () => { renderManualFilters(); renderManualCards(); });
  $("mChapter").addEventListener("change", renderManualFilters);
  $("mSubject").addEventListener("change", () => { renderManualFilters(); renderManualCards(); });
  ["mSearch", "mTopic", "mChapter", "mType", "mBoard", "mYear", "mDifficulty"].forEach(id => {
    if ($(id)) $(id).addEventListener(id === "mSearch" || id === "mYear" ? "input" : "change", renderManualCards);
  });
  if ($("resetManualFiltersBtn")) {
    $("resetManualFiltersBtn").onclick = () => {
      ["mSearch", "mClass", "mSubject", "mChapter", "mTopic", "mType", "mBoard", "mYear", "mDifficulty"].forEach(id => { if ($(id)) $(id).value = ""; });
      renderManualFilters();
      renderManualCards();
    };
  }
}

document.querySelectorAll("[data-toggle-wiz]").forEach(h => {
  h.onclick = () => h.parentElement.classList.toggle("collapsed");
});

function syncModeInputs() {
  if (!$("mcqCountGroup")) return;
  const m = S.paperMode;
  $("mcqCountGroup").classList.toggle("hidden", m === "CQ");
  if ($("mcqCognitiveBox")) $("mcqCognitiveBox").classList.toggle("hidden", m === "CQ");
  $("cqCountGroup").classList.toggle("hidden", m === "MCQ");
  if ($("mixedSplitMode")) $("mixedSplitMode").parentElement.classList.toggle("hidden", m !== "CQ_MCQ");

  const hints = {
    MCQ: "শুধু MCQ মোড: জ্ঞান/অনুধাবন/প্রয়োগ % ও বহুপদী হার অনুযায়ী MCQ নির্বাচন হবে।",
    CQ: "শুধু CQ মোড: নির্বাচিত শ্রেণি/বিষয়/অধ্যায় থেকে কেবল সৃজনশীল (CQ) প্রশ্ন দিয়ে প্রশ্নপত্র তৈরি হবে।",
    CQ_MCQ: "মিক্সড (CQ + MCQ) মোড: পেজের অর্ধেকে MCQ এবং অর্ধেকে CQ সাজানো হবে।"
  };
  if ($("paperModeHint")) $("paperModeHint").textContent = hints[m] || hints.CQ_MCQ;
}

document.querySelectorAll("[data-pmode]").forEach(btn => {
  btn.onclick = () => {
    S.paperMode = btn.dataset.pmode;
    document.querySelectorAll("[data-pmode]").forEach(b => b.classList.toggle("active", b === btn));
    syncModeInputs();
  };
});

function renderPaperSelectors() {
  if (!$("pClass")) return;
  const fill = (el, list, lbl) => {
    if (!el) return;
    const v = el.value;
    el.innerHTML = `<option value="">${lbl}</option>` + list.map(x => `<option value="${x.id}">${esc(x.name)}</option>`).join("");
    if (v) el.value = v; if(el.selectedIndex<0) el.value="";
  };
  fill($("pClass"), S.classes, "সব শ্রেণি (Class)");
  fill($("pSubject"), S.subjects.filter(x=>!$("pClass").value || !x.classId || x.classId===$("pClass").value), "সব বিষয় (Subject)");
  const chapters=S.chapters.filter(x=>!$("pSubject").value || x.subjectId===$("pSubject").value);
  fill($("pChapter"),chapters,"সব অধ্যায়"); fillTopics("pTopic",$("pChapter").value,chapters);
  if ($("pBoard")) $("pBoard").innerHTML = `<option value="">সকল বোর্ড</option>` + S.boards.map(b => `<option value="${esc(b.name)}">${esc(b.name)}</option>`).join("");
}

function addChapterRule(chapterId = "", pct = 25) {
  if (!$("chapterRules")) return;
  const row = document.createElement("div");
  row.className = "rule";
  const subId = $("pSubject")?.value || "";
  const chaps = S.chapters.filter(c => !subId || String(c.subjectId) === String(subId));
  row.innerHTML = `<select class="rule-chapter"><option value="">অধ্যায় নির্বাচন</option>${chaps.map(c => `<option value="${c.id}" ${String(c.id) === String(chapterId) ? "selected" : ""}>${esc(c.name)}</option>`).join("")}</select>
    <label>শতকরা ওজন <input class="rule-pct" type="number" min="0" max="100" value="${pct}"></label><label>MCQ সংখ্যা <input class="rule-mcq" type="number" min="0" placeholder="Auto"></label><label>CQ সংখ্যা <input class="rule-cq" type="number" min="0" placeholder="Auto"></label>
    <button type="button">×</button>`;
  row.querySelector("button").onclick = () => row.remove();
  $("chapterRules").appendChild(row);
}
if ($("addChapterRule")) $("addChapterRule").onclick = () => addChapterRule();

if ($("paperLogoInput")) {
  $("paperLogoInput").onchange = async e => {
    const f = e.target.files[0];
    if (f) {
      S.paperLogo = await fileData(f);
      if (S.paperQuestions.length) renderPaper();
    }
  };
}

function allocateChapterCounts(rules,total,key,caps){
 const out=rules.map(r=>key!=="poly"&&r[key]!==undefined&&r[key]!==""?Number(r[key]):null);
 if(out.some(x=>x!==null&&(!Number.isInteger(x)||x<0)))throw Error("অধ্যায়ের সংখ্যা পূর্ণসংখ্যা হতে হবে।");
 let remaining=total-out.reduce((a,b)=>a+(b||0),0); const free=out.map((x,i)=>x===null?i:-1).filter(i=>i>=0);
 if(remaining<0||(!free.length&&remaining))throw Error("অধ্যায়ভিত্তিক সংখ্যা মোট প্রশ্নের সঙ্গে মিলছে না।");
 free.forEach(i=>out[i]=0); const weight=free.reduce((a,i)=>a+rules[i].pct,0); const target=remaining;
 while(remaining>0){const candidates=free.filter(i=>!caps||out[i]<caps[i]);if(!candidates.length)throw Error("অধ্যায় বণ্টন সম্ভব নয়।");candidates.sort((a,b)=>(target*(weight?rules[b].pct/weight:1/free.length)-out[b])-(target*(weight?rules[a].pct/weight:1/free.length)-out[a]));out[candidates[0]]++;remaining--;}
 return out;
}
function shuffle(arr) {
  const a = [...arr];
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [a[i], a[j]] = [a[j], a[i]];
  }
  return a;
}

function pickMcqWithPriority(pool, neededCount, rules, rSum, cogShares, polyNeeded, usedIds, warnings) {
  if (neededCount <= 0) return [];
  const allMcq = pool.filter(q => q.type === "MCQ" && !usedIds.has(String(q.id)));
  const polyPool = allMcq.filter(q => isPolyQuestion(q));
  const nonPolyPool = allMcq.filter(q => !isPolyQuestion(q));

  const targetPoly = Math.min(neededCount, Math.max(0, polyNeeded));
  const targetNormal = Math.max(0, neededCount - targetPoly);
  const picked = [];

  if (targetPoly > 0) {
    if (rules.length) {
      rules.forEach(rule => {
        const portion = rSum ? rule.pct / rSum : 1 / rules.length;
        const cPoly = Math.round(targetPoly * portion);
        const cPool = shuffle(polyPool.filter(q => String(q.chapterId) === String(rule.id) && !usedIds.has(String(q.id))));
        cPool.slice(0, cPoly).forEach(q => { usedIds.add(String(q.id)); picked.push({ ...q, section: "MCQ" }); });
      });
    }
    if (picked.length < targetPoly) {
      shuffle(polyPool.filter(q => !usedIds.has(String(q.id))))
        .slice(0, targetPoly - picked.length)
        .forEach(q => { usedIds.add(String(q.id)); picked.push({ ...q, section: "MCQ" }); });
    }
    if (picked.length < targetPoly) warnings.push(`⚠️ বহুপদী MCQ: প্রয়োজন ${targetPoly}টি, পাওয়া গেছে ${picked.length}টি।`);
  }

  const cogTargets = [
    { key: "knowledge", count: Math.round(targetNormal * cogShares.k) },
    { key: "comprehension", count: Math.round(targetNormal * cogShares.c) },
    { key: "application", count: Math.round(targetNormal * cogShares.a) }
  ];

  const normalPicked = [];
  if (rules.length) {
    rules.forEach(rule => {
      const portion = rSum ? rule.pct / rSum : 1 / rules.length;
      const chapQuota = Math.round(targetNormal * portion);
      const chapAvail = nonPolyPool.filter(q => String(q.chapterId) === String(rule.id) && !usedIds.has(String(q.id)));

      cogTargets.forEach(ct => {
        const subQuota = Math.max(0, Math.round(ct.count * portion));
        const matchCog = shuffle(chapAvail.filter(q => getCognitiveTier(q) === ct.key && !usedIds.has(String(q.id))));
        matchCog.slice(0, subQuota).forEach(q => { usedIds.add(String(q.id)); normalPicked.push({ ...q, section: "MCQ" }); });
      });

      const alreadyInChap = normalPicked.filter(q => String(q.chapterId) === String(rule.id)).length;
      if (alreadyInChap < chapQuota) {
        shuffle(chapAvail.filter(q => !usedIds.has(String(q.id))))
          .slice(0, chapQuota - alreadyInChap)
          .forEach(q => { usedIds.add(String(q.id)); normalPicked.push({ ...q, section: "MCQ" }); });
      }
    });
  } else {
    cogTargets.forEach(ct => {
      const matchCog = shuffle(nonPolyPool.filter(q => getCognitiveTier(q) === ct.key && !usedIds.has(String(q.id))));
      matchCog.slice(0, ct.count).forEach(q => { usedIds.add(String(q.id)); normalPicked.push({ ...q, section: "MCQ" }); });
    });
  }

  if (normalPicked.length < targetNormal) {
    shuffle(nonPolyPool.filter(q => !usedIds.has(String(q.id))))
      .slice(0, targetNormal - normalPicked.length)
      .forEach(q => { usedIds.add(String(q.id)); normalPicked.push({ ...q, section: "MCQ" }); });
  }

  picked.push(...normalPicked.slice(0, targetNormal));

  if (picked.length < neededCount) {
    const fallback = shuffle(allMcq.filter(q => !usedIds.has(String(q.id)))).slice(0, neededCount - picked.length);
    fallback.forEach(q => { usedIds.add(String(q.id)); picked.push({ ...q, section: "MCQ" }); });
  }

  if (picked.length < neededCount) warnings.push(`⚠️ MCQ: প্রয়োজন ${neededCount}টি, ডাটাবেসে পাওয়া গেছে ${picked.length}টি।`);
  return picked.slice(0, neededCount);
}

function pickCqWithPriority(pool, neededCount, rules, rSum, cogShares, usedIds, warnings) {
  if (neededCount <= 0) return [];
  const byType = pool.filter(q => q.type === "CQ" && !usedIds.has(String(q.id)));
  const picked = [];

  if (rules.length) {
    rules.forEach(rule => {
      const portion = rSum ? rule.pct / rSum : 1 / rules.length;
      const chapCount = Math.max(0, Math.round(neededCount * portion));
      const chapPool = shuffle(byType.filter(q => String(q.chapterId) === String(rule.id) && !usedIds.has(String(q.id))));
      chapPool.slice(0, chapCount).forEach(q => { usedIds.add(String(q.id)); picked.push({ ...q, section: "CQ" }); });
    });
  }

  if (picked.length < neededCount) {
    shuffle(byType.filter(q => !usedIds.has(String(q.id))))
      .slice(0, neededCount - picked.length)
      .forEach(q => { usedIds.add(String(q.id)); picked.push({ ...q, section: "CQ" }); });
  }

  if (picked.length < neededCount) warnings.push(`⚠️ CQ: প্রয়োজন ${neededCount}টি, ডাটাবেসে পাওয়া গেছে ${picked.length}টি।`);
  return picked.slice(0, neededCount);
}

if ($("generate")) {
  $("generate").onclick = () => {
    const subjectId = $("pSubject").value;
    const classId = $("pClass").value;
    const mcqTarget = S.paperMode === "CQ" ? 0 : (Number($("pMcqTarget").value) || 0);
    const cqTarget = S.paperMode === "MCQ" ? 0 : (Number($("pCqTarget").value) || 0);

    if (mcqTarget <= 0 && cqTarget <= 0) return msg("অনুগ্রহ করে অন্তত ১টি MCQ বা CQ সংখ্যা দিন।");

    const kPct = Number($("knowledgePct")?.value) || 0;
    const cPct = Number($("comprehensionPct")?.value) || 0;
    const aPct = Number($("applicationPct")?.value) || 0;
    const cogSum = kPct + cPct + aPct || 100;
    const cogShares = { k: kPct / cogSum, c: cPct / cogSum, a: aPct / cogSum };

    const polyPct = Number($("polyMcqPct")?.value) || 0;
    const polyCountInput = Number($("polyMcqCount")?.value) || 0;
    const polyNeeded = polyPct > 0 ? Math.round((mcqTarget * polyPct) / 100) : polyCountInput;

    const rules = [...document.querySelectorAll(".rule")]
      .map(r => ({ id: r.querySelector(".rule-chapter").value, pct: Number(r.querySelector(".rule-pct").value) || 0, mcq:r.querySelector(".rule-mcq")?.value, cq:r.querySelector(".rule-cq")?.value }))
      .filter(x => x.id);
    const rSum = rules.reduce((a, b) => a + b.pct, 0);

    const pool = groupedQuestions(S.questions).filter(q =>
      (!classId || !q.classId || String(q.classId) === String(classId)) &&
      (!subjectId || String(q.subjectId) === String(subjectId)) &&
      (!$("pSource")?.value || q.sourceType === $("pSource").value) &&
      (!$("pBoard")?.value || boardMatch(q,$("pBoard").value)) && (rules.length ? rules.some(r=>r.id===q.chapterId) : (!$("pChapter")?.value || q.chapterId===$("pChapter")?.value)) && (!$("pTopic")?.value || q.topicId===$("pTopic")?.value)
    );

    const warnings = [];
    const locked=S.paperQuestions.filter(q=>q.studioLocked);
    if(locked.some(q=>!pool.some(candidate=>String(candidate.id)===String(q.id))))return msg("A locked question is outside the current filters.");
    const reserved=(type,chapter)=>locked.filter(q=>q.type===type&&(!chapter||q.chapterId===chapter)).length;
    if(reserved("MCQ")>mcqTarget||reserved("CQ")>cqTarget||locked.some(q=>!["MCQ","CQ"].includes(q.type)))return msg("Increase the targets or unlock questions first.");
    const usedIds = new Set(locked.map(q=>String(q.id)));
    let pickedMcq=[], pickedCq=[];
    try {
      if(rules.length){
        if(new Set(rules.map(r=>r.id)).size!==rules.length) throw Error("একই অধ্যায় একবার নির্বাচন করুন।");
        const mq=allocateChapterCounts(rules,mcqTarget,"mcq"), cq=allocateChapterCounts(rules,cqTarget,"cq");
        const pq=allocateChapterCounts(rules,Math.min(mcqTarget,polyNeeded),"poly",mq);
        rules.forEach((r,i)=>{const local=pool.filter(q=>q.chapterId===r.id);if(mq[i]<reserved("MCQ",r.id)||cq[i]<reserved("CQ",r.id))throw Error("Chapter allocation is smaller than its locked selection.");pickedMcq.push(...pickMcqWithPriority(local,mq[i]-reserved("MCQ",r.id),[],0,cogShares,pq[i],usedIds,warnings));pickedCq.push(...pickCqWithPriority(local,cq[i]-reserved("CQ",r.id),[],0,cogShares,usedIds,warnings));});
      }else{pickedMcq=pickMcqWithPriority(pool,mcqTarget-reserved("MCQ"),[],0,cogShares,polyNeeded,usedIds,warnings);pickedCq=pickCqWithPriority(pool,cqTarget-reserved("CQ"),[],0,cogShares,usedIds,warnings);}
    }catch(e){return msg(e.message);}


    if ($("selectionWarnings")) {
      $("selectionWarnings").classList.toggle("hidden", warnings.length === 0);
      $("selectionWarnings").innerHTML = warnings.join("<br>");
    }

    S.manualBreaks.clear();
    S.paperQuestions = JSON.parse(JSON.stringify([...locked.filter(q=>q.type==="MCQ"),...pickedMcq,...locked.filter(q=>q.type==="CQ"),...pickedCq]));
    if (!S.paperQuestions.length) return msg("নির্বাচিত ফিল্টারে কোনো প্রশ্ন পাওয়া যায়নি।");
    switchPaperSubTab("auto");
    renderPaper();
    msg(`মোট ${S.paperQuestions.length}টি প্রশ্ন নিয়ে প্রশ্নপত্র তৈরি হয়েছে।`);
  };
}

function getColumnRuleCss() {
  const baseStyle = $("colLineStyle")?.value || "1px solid #475569";
  if (baseStyle === "none") return "none";
  const width = $("colLineWidth")?.value || "1px";
  return baseStyle.replace(/^\d+(\.\d+)?px/, width);
}

function buildQuestionBlockHtml(q, idx, serialStyle, optLayoutMode) {
  const qNumLabel = formatSerialNum(idx + 1, serialStyle);
  const formattedText = paperMarkup(q);
  const optsClass = optLayoutMode === "stacked" ? "opts stacked" : "opts";
  const isCq = (q.section === "CQ" || q.type === "CQ");
  const markClass = isCq ? "cq-mark-tag" : "mcq-mark-tag";
  const markKind = isCq ? "cq" : "mcq";

  return `
    <div class="qblock" draggable="true" data-pidx="${idx}">
      <span class="qtools">
        <button type="button" onclick="toggleQuestionLock(${idx})" aria-pressed="${!!q.studioLocked}">${q.studioLocked?"Unlock":"Lock"}</button>
        <button type="button" onclick="toggleManualBreak(${idx})" title="এই প্রশ্নের আগে নতুন পেজ শুরু করুন">📄+</button>
        <button type="button" onclick="translateSinglePaperQ(${idx})" title="রসায়ন পরিভাষাসহ অনুবাদ">🌐</button>
        <button type="button" onclick="replacePaperQ(${idx})" title="একই চ্যাপ্টারের প্রশ্ন থেকে বদলান">🔄</button>
        <button type="button" onclick="removePaperQ(${idx})" title="Remove">✕</button>
      </span>
      <span class="qtitle"><span class="q-serial-num">${qNumLabel}.</span> <span contenteditable="true" data-raw="${esc(q.text)}" onblur="syncEditedQText(${idx}, this)">${formattedText}</span></span> <small class="${markClass}" data-mark-kind="${markKind}">[${formatSerialNum(q.marks || 1, serialStyle)}]</small>
      ${q.imageUrl ? `<img src="${esc(q.imageUrl)}" style="width:${q.imageWidth || "100%"};margin:6px auto;display:block">` : ""}
      ${q.options?.length ? `<div class="${optsClass}">${q.options.map((o, j) => `<div class="mcq-opt-cell ${o.correct ? "is-correct-opt" : ""}"><b>${getOptLabel(j, serialStyle)}</b> <span contenteditable="true" data-raw="${esc(o.text)}" onblur="syncEditedOptText(${idx}, ${j}, this)">${paperMarkup(o)}</span></div>`).join("")}</div>` : ""}
      ${S.showAnswerSheet && q.explanation ? `<div class="paper-explanation"><b>ব্যাখ্যা:</b> ${esc(q.explanation)}</div>` : ""}
      ${q.subQuestions?.length ? `<div class="subqs">${q.subQuestions.map((s, sj) => `<div><b>(${esc(s.label)})</b> <span contenteditable="true" data-raw="${esc(s.text)}" onblur="syncEditedSubQText(${idx}, ${sj}, this)">${paperMarkup(s)}</span> <span class="cq-mark-tag" data-mark-kind="cq">[${formatSerialNum(s.marks, serialStyle)}]</span></div>`).join("")}</div>` : ""}
    </div>
  `;
}

function renderPaper() {
  updatePaperTopBadges();
  const preview = $("paperPreview");
  if (!preview) return;
  const size = ($("paperSize")?.value || "A4").toLowerCase();
  const orient = $("paperOrientation")?.value || "portrait";
  const fontFamily = $("paperFont")?.value || "'Kalpurush', 'Hind Siliguri', sans-serif";
  const serialStyle = $("optSerialStyle")?.value || "bn";
  const optLayoutMode = $("optLayoutMode")?.value || "grid";
  const col = Number($("paperColumns")?.value) || 2;
  const align = $("paperAlign")?.value || "left";
  const fontSize = $("paperFontSize")?.value || "11";
  const colRule = getColumnRuleCss();
  const autoBreakEvery = Number($("autoPageBreakAfter")?.value) || 0;
  const mixedSplitMode = $("mixedSplitMode")?.value || "continuous";

  preview.className = `paperpreview ${size} ${orient}`;
  preview.style.fontFamily = fontFamily;

  const totalSelectedMarks = S.paperQuestions.reduce((acc, q) => acc + (Number(q.marks) || 1), 0);
  if(S.paperQuestions.length) $("pMarks").value=totalSelectedMarks;
  const mcqCount = S.paperQuestions.filter(q => q.section === "MCQ" || q.type === "MCQ").length;
  const cqCount = S.paperQuestions.filter(q => q.section === "CQ" || q.type === "CQ").length;

  if ($("paperStatsStrip")) {
    $("paperStatsStrip").classList.remove("hidden");
    $("paperStatsStrip").innerHTML = `
      <span>মোড: <b>${S.paperMode === "CQ_MCQ" ? "CQ + MCQ" : S.paperMode}</b></span>
      <span>মোট প্রশ্ন: <b>${S.paperQuestions.length}টি</b> (MCQ: ${mcqCount}, CQ: ${cqCount})</span>
      <span>মোট নম্বর: <b>${totalSelectedMarks}</b></span>
      <span>কলাম: <b>${col}</b> • অপশন: <b>${optLayoutMode === "stacked" ? "নিচে নিচে" : "পাশাপাশি"}</b></span>
    `;
  }

  let bodyHtml = "";

  if (S.paperMode === "CQ_MCQ" && mixedSplitMode === "half_page" && mcqCount > 0 && cqCount > 0) {
    let mcqHtml = `<div class="sectionhead" contenteditable="true">ক-বিভাগ: বহুনির্বাচনী প্রশ্ন (MCQ)</div>`;
    let cqHtml = `<div class="sectionhead" contenteditable="true">খ-বিভাগ: সৃজনশীল প্রশ্ন (CQ)</div>`;

    S.paperQuestions.forEach((q, idx) => {
      const breakHtml = (S.manualBreaks.has(idx) || (autoBreakEvery > 0 && idx > 0 && idx % autoBreakEvery === 0))
        ? `<div class="page-break-marker">--- নতুন পেজ শুরু ---</div>`
        : "";
      const block = breakHtml + buildQuestionBlockHtml(q, idx, serialStyle, optLayoutMode);
      if (q.section === "MCQ" || q.type === "MCQ") mcqHtml += block;
      else cqHtml += block;
    });

    bodyHtml = `
      <div class="half-zone mcq-half">
        <div class="paperbody" style="column-count:${col};column-rule:${colRule};text-align:${align};font-size:${fontSize}pt">${mcqHtml}</div>
      </div>
      <div class="half-zone cq-half">
        <div class="paperbody" style="column-count:${col};column-rule:${colRule};text-align:${align};font-size:${fontSize}pt">${cqHtml}</div>
      </div>
    `;
  } else {
    let inner = "";
    let lastSec = "";
    S.paperQuestions.forEach((q, idx) => {
      if (S.manualBreaks.has(idx) || (autoBreakEvery > 0 && idx > 0 && idx % autoBreakEvery === 0)) {
        inner += `<div class="page-break-marker">--- নতুন পেজ শুরু ---</div>`;
      }
      if (q.section !== lastSec) {
        lastSec = q.section;
        const secLabel = lastSec === "MCQ" ? "বহুনির্বাচনী প্রশ্ন (MCQ)" : (lastSec === "CQ" ? "সৃজনশীল প্রশ্ন (CQ)" : lastSec);
        inner += `<div class="sectionhead" contenteditable="true" onclick="togglePaperSection(this)">${esc(secLabel)}</div>`;
      }
      inner += buildQuestionBlockHtml(q, idx, serialStyle, optLayoutMode);
    });
    bodyHtml = `<div class="paperbody" style="column-count:${col};column-rule:${colRule};text-align:${align};font-size:${fontSize}pt">${inner}</div>`;
  }

  preview.innerHTML = `
    <div class="paperhead">
      ${S.paperLogo ? `<img src="${S.paperLogo}" class="paper-logo">` : ""}
      <h2 contenteditable="true" id="editableInst">${esc($("pInstitution")?.value || "")}</h2>
      <h3 contenteditable="true" id="editableExam">${esc([$("pExam")?.value,$("pExamYear")?.value].filter(Boolean).join(" — "))}</h3>
      <div class="paper-meta-row" contenteditable="true" id="editableMeta">
        <span>শ্রেণি: ${esc(clsName($("pClass")?.value))}</span>
        <span>বিষয়: ${esc(subjName($("pSubject")?.value))}</span>
        <span data-header-field="pTime">${$("pTime")?.value ? "সময়: "+esc($("pTime").value):""}</span>
        <span>পূর্ণমান: ${esc($("pMarks")?.value)}</span>
      </div>
      <div class="paper-inst" contenteditable="true" id="editableInstNote">${esc($("pInstructions")?.value)}</div><div class="paper-inst" contenteditable="true" id="editableExtra">${esc($("pExtraText")?.value||"")}</div>
    </div>
    ${bodyHtml}
  `;

  applyPaperDisplayState();
  renderMath(preview);
  enablePaperDragDrop();
}

function applyPaperDisplayState() {
  const preview = $("paperPreview");
  if (!preview) return;
  const boldSerial = $("toggleSerialBold") ? $("toggleSerialBold").checked : true;
  const showCq = $("toggleCqMarks") ? $("toggleCqMarks").checked : true;
  const showMcq = $("toggleMcqMarks") ? $("toggleMcqMarks").checked : false;

  preview.classList.toggle("bold-serials", boldSerial);
  preview.classList.toggle("normal-serials", !boldSerial);
  preview.classList.toggle("hide-cq-marks", !showCq);
  preview.classList.toggle("hide-mcq-marks", !showMcq);
  preview.classList.toggle("show-answer-sheet", !!S.showAnswerSheet);

  const sheet = $("horizontalAnswerSheet");
  const grid = $("horizontalAnswerGrid");
  const header = $("answerSheetHeader");
  const btn = $("toggleAnswerSheetBtn");
  if (btn) btn.classList.toggle("active", !!S.showAnswerSheet);

  if (!sheet || !grid) return;
  if (!S.showAnswerSheet) {
    sheet.classList.add("hidden");
    return;
  }

  const inst = esc($("pInstitution")?.value || "");
  const exam = esc($("pExam")?.value || "");
  const yr = esc($("pExamYear")?.value || "");
  if (header) {
    header.innerHTML = `
      ${inst ? `<h3>${inst}</h3>` : ""}
      <p>${exam}${yr ? ` — ${yr}` : ""} | উত্তরমালা (Answer Key)</p>
    `;
  }

  const serialStyle = $("optSerialStyle") ? $("optSerialStyle").value : "bn";
  const mcqs = S.paperQuestions.filter(q => (q.section === "MCQ" || q.type === "MCQ") && Array.isArray(q.options) && q.options.length);
  if (!mcqs.length) {
    grid.innerHTML = `<tr><td>কোনো MCQ উত্তর পাওয়া যায়নি</td></tr>`;
    sheet.classList.remove("hidden");
    return;
  }

  const optLettersBn = ["ক", "খ", "গ", "ঘ"];
  const colsPerRow = 10;
  let tableRowsHtml = "";

  for (let i = 0; i < mcqs.length; i += colsPerRow) {
    let rowCells = "";
    for (let c = 0; c < colsPerRow; c++) {
      const qIndex = i + c;
      if (qIndex < mcqs.length) {
        const q = mcqs[qIndex];
        const qNo = formatSerialNum(qIndex + 1, serialStyle);
        const ansIdx = q.options.findIndex(o => Boolean(o.correct));
        const ansBadge = ansIdx < 0 ? "—" : serialStyle === "bn"
          ? (optLettersBn[ansIdx] || "—")
          : (serialStyle === "en_lower" ? String.fromCharCode(97 + ansIdx) : String.fromCharCode(65 + ansIdx));
        rowCells += `<td><strong>${qNo}।</strong> ${ansBadge}</td>`;
      } else {
        rowCells += `<td></td>`;
      }
    }
    tableRowsHtml += `<tr>${rowCells}</tr>`;
  }

  grid.innerHTML = tableRowsHtml;
  sheet.classList.remove("hidden");
}

window.syncPaperDisplayOptions = () => {
  renderPaper();
};

window.toggleHorizontalAnswerSheet = () => {
  S.showAnswerSheet = !S.showAnswerSheet;
  renderPaper();
};

window.formatSelectionText = cmd => {
  const preview = $("paperPreview");
  if (!preview) return;
  preview.setAttribute("contenteditable", "true");
  const sel = window.getSelection();
  if (sel && sel.rangeCount > 0 && preview.contains(sel.anchorNode)) {
    const range = sel.getRangeAt(0);
    const tag = document.createElement(cmd === "bold" ? "strong" : "em");
    try {
      range.surroundContents(tag);
      return;
    } catch (_) {}
  }
  document.execCommand(cmd, false, null);
};

window.toggleManualBreak = idx => {
  if (S.manualBreaks.has(idx)) S.manualBreaks.delete(idx);
  else S.manualBreaks.add(idx);
  renderPaper();
  msg("পেজ ব্রেক আপডেট হয়েছে।");
};

if ($("insertPageBreakBtn")) {
  $("insertPageBreakBtn").onclick = () => {
    if (!S.paperQuestions.length) return msg("আগে প্রশ্নপত্র তৈরি করুন।");
    const mid = Math.max(1, Math.floor(S.paperQuestions.length / 2));
    window.toggleManualBreak(mid);
  };
}

function cleanPaperMarkup(el) {
  const formats=new Set(["B","STRONG","I","EM","U","S","STRIKE","SUP","SUB","BR","DIV","P","UL","OL","LI","TABLE","TBODY","TR","TD","TH","SPAN","FONT"]);
  function copy(node){
    if(node.nodeType===3)return esc(node.textContent);
    if(node.nodeType!==1)return "";
    if(node.tagName==="IMG"){const url=node.getAttribute("src")||"";return /^https:\/\//i.test(url)?'<img src="'+esc(url)+'" alt="">':"";}
    const children=Array.from(node.childNodes,copy).join("");
    if(!formats.has(node.tagName))return children;
    if(node.tagName==="BR")return "<br>";
    const tag=node.tagName==="FONT"?"span":node.tagName.toLowerCase();
    const styles=[];
    for(const key of ["color","background-color","font-weight","font-style","text-decoration"]){
      const val=node.style.getPropertyValue(key)||(key==="color"?node.getAttribute("color"):"");
      if(val&&/^[\w#, ().%-]+$/.test(val))styles.push(key+":"+val);
    }
    return "<"+tag+(styles.length?' style="'+styles.join(";")+'"':"")+">"+children+"</"+tag+">";
  }
  return Array.from(el.childNodes,copy).join("");
}
function paperMarkup(record){
  if(!record.studioMarkup||record.studioText!==record.text)return esc(record.text).replace(/\n/g,"<br>");
  const template=document.createElement("template");template.innerHTML=record.studioMarkup;
  return cleanPaperMarkup(template.content);
}
function commitField(record,el){
  if(!record)return;
  record.text=el.innerText.trim();
  if(el.children.length&&!el.querySelector(".katex")){record.studioMarkup=cleanPaperMarkup(el);record.studioText=record.text;}
  else {delete record.studioMarkup;delete record.studioText;}
}
window.syncEditedQText=(i,el)=>commitField(S.paperQuestions[i],el);
window.syncEditedOptText=(i,j,el)=>commitField(S.paperQuestions[i]?.options?.[j],el);
window.syncEditedSubQText=(i,j,el)=>commitField(S.paperQuestions[i]?.subQuestions?.[j],el);
function enablePaperDragDrop() {
  let dragIdx = null;
  document.querySelectorAll(".qblock[draggable]").forEach(el => {
    el.ondragstart = () => { dragIdx = Number(el.dataset.pidx); };
    el.ondragover = e => e.preventDefault();
    el.ondrop = () => {
      const dropIdx = Number(el.dataset.pidx);
      if (dragIdx === null || dragIdx === dropIdx) return;
      const [moved] = S.paperQuestions.splice(dragIdx, 1);
      S.paperQuestions.splice(dropIdx, 0, moved);
      renderPaper();
    };
  });
}

window.toggleQuestionLock = idx => {const q=S.paperQuestions[idx]; if(q){q.studioLocked=!q.studioLocked;renderPaper();}};
window.removePaperQ = idx => { S.paperQuestions.splice(idx, 1); renderPaper(); };

/* SAME-CHAPTER QUESTION PICKER MODAL FOR REPLACE */
window.replacePaperQ = idx => {
  const cur = S.paperQuestions[idx];
  if (!cur) return;
  if(cur.studioLocked)return msg("Unlock this question before replacing it.");
  S.replacingIndex = idx;
  const usedIds = new Set(S.paperQuestions.map(x => String(x.id)));

  const sameChapterPool = S.questions.filter(q =>
    q.type === cur.type &&
    (!cur.subjectId || String(q.subjectId) === String(cur.subjectId)) &&
    (!cur.chapterId || String(q.chapterId) === String(cur.chapterId)) &&
    !usedIds.has(String(q.id))
  );

  $("replaceContextInfo").textContent = `শ্রেণি: ${clsName(cur.classId)} • বিষয়: ${subjName(cur.subjectId)} • অধ্যায়: ${chapName(cur.chapterId)} • ধরন: ${cur.type} (${sameChapterPool.length}টি প্রশ্ন পাওয়া গেছে)`;
  $("replaceSearchInput").value = "";
  renderReplaceCandidates(sameChapterPool);
  $("replaceModal").classList.remove("hidden");

  $("replaceSearchInput").oninput = () => {
    const term = $("replaceSearchInput").value.toLowerCase().trim();
    const filtered = !term
      ? sameChapterPool
      : sameChapterPool.filter(q => String(q.text || "").toLowerCase().includes(term));
    renderReplaceCandidates(filtered);
  };
};

function renderReplaceCandidates(list) {
  const box = $("replaceCandidatesList");
  if (!list.length) {
    box.innerHTML = `<div class="empty">এই চ্যাপ্টারে বদলানোর মতো আর কোনো নতুন প্রশ্ন পাওয়া যায়নি।</div>`;
    return;
  }
  box.innerHTML = list.map(q => `
    <div class="replace-item">
      <div style="flex:1">
        <b>${esc(q.text)}</b><br>
        <small style="color:#475569">নম্বর: ${q.marks || 1} • মান: ${esc(q.difficulty || "Medium")} • বোর্ড: ${esc(q.board || "—")}</small>
      </div>
      <button type="button" class="primary" onclick="confirmReplaceCandidate('${q.id}')">এই প্রশ্ন নিন</button>
    </div>
  `).join("");
  renderMath(box);
}

window.confirmReplaceCandidate = candId => {
  const idx = S.replacingIndex;
  const cur = S.paperQuestions[idx];
  const cand = S.questions.find(q => String(q.id) === String(candId));
  if (!cur || !cand) return;
  S.paperQuestions[idx] = { ...JSON.parse(JSON.stringify(cand)), section: cur.section };
  $("replaceModal").classList.add("hidden");
  renderPaper();
  msg("একই চ্যাপ্টারের প্রশ্ন দিয়ে সফলভাবে বদলানো হয়েছে।");
};

if ($("closeReplaceModal")) $("closeReplaceModal").onclick = () => $("replaceModal").classList.add("hidden");

/* CHEMISTRY-AWARE TRANSLATION WITH MULTI-SERVER FALLBACK & LATEX PROTECTION */
const CHEM_GLOSSARY_BN_TO_EN = [
  ["তড়িৎ বিশ্লেষ্য", "Electrolyte"],
  ["তড়িৎ বিশ্লেষণ", "Electrolysis"],
  ["তড়িৎদ্বার বিভব", "Electrode potential"],
  ["লবণ সেতু", "Salt bridge"],
  ["জারণ অর্ধবিক্রিয়া", "Oxidation half-reaction"],
  ["বিজারণ অর্ধবিক্রিয়া", "Reduction half-reaction"],
  ["কোষ বিভব", "Cell potential"],
  ["ফ্যারাডে", "Faraday"],
  ["মোলারিটি", "Molarity"],
  ["মোলালিটি", "Molality"],
  ["নরমানালিটি", "Normality"],
  ["অরবিটাল", "Orbital"],
  ["শক্তিস্তর", "Energy level"],
  ["বর্ণালি", "Spectrum"],
  ["সমযোজী", "Covalent"],
  ["আয়নিক", "Ionic"],
  ["ক্ষারক", "Base"],
  ["অম্ল", "Acid"],
  ["বিক্রিয়া", "Reaction"]
];

function applyGlossaryBeforeTranslate(text, targetLang) {
  let out = String(text || "");
  if (targetLang === "en") {
    CHEM_GLOSSARY_BN_TO_EN.forEach(([bn, en]) => {
      out = out.split(bn).join(en);
    });
  }
  return out;
}

function protectMathTokens(text) {
  const tokens = [];
  const masked = String(text || "").replace(/\$\$[\s\S]*?\$\$|\$[^$\n]+\$/g, match => {
    const idx = tokens.length;
    tokens.push(match);
    return `[[MATH_${idx}]]`;
  });
  return { masked, tokens };
}

function restoreMathTokens(text, tokens) {
  return String(text || "").replace(/\[\[\s*MATH_(\d+)\s*\]\]/gi, (_, idx) => {
    const i = Number(idx);
    return Number.isInteger(i) && tokens[i] !== undefined ? tokens[i] : "";
  });
}

async function fetchGoogleTranslateFree(preparedText, sl, tl) {
  const url = `https://translate.googleapis.com/translate_a/single?client=gtx&sl=${sl}&tl=${tl}&dt=t&q=${encodeURIComponent(preparedText)}`;
  const res = await fetch(url, { method: "GET" });
  if (!res.ok) throw new Error(`Google GTX HTTP ${res.status}`);
  const data = await res.json();
  const out = Array.isArray(data?.[0]) ? data[0].map(item => item?.[0] || "").join("") : "";
  if (!out.trim()) throw new Error("Empty Google GTX response");
  return out;
}

async function fetchMyMemoryTranslate(preparedText, sl, tl) {
  const langPair = `${sl === "bn" ? "bn-BD" : "en-GB"}|${tl === "en" ? "en-GB" : "bn-BD"}`;
  const url = `https://api.mymemory.translated.net/get?q=${encodeURIComponent(preparedText)}&langpair=${encodeURIComponent(langPair)}`;
  const res = await fetch(url, { method: "GET" });
  if (!res.ok) throw new Error(`MyMemory HTTP ${res.status}`);
  const data = await res.json();
  const out = data?.responseData?.translatedText || "";
  if (!out.trim() || /MYMEMORY WARNING/i.test(out)) {
    throw new Error("MyMemory quota/empty response");
  }
  return out;
}

async function fetchAppsScriptTranslate(preparedText, sl, tl) {
  if (!S.api) throw new Error("Apps Script URL not configured");
  const res = await api("translateText", { text: preparedText, sourceLang: sl, targetLang: tl }, { showLoader: false, timeoutMs: 25000 });
  const out = res?.translatedText || res?.text || res?.data?.translatedText || "";
  if (!String(out).trim()) throw new Error("Apps Script returned empty translation");
  return String(out);
}

async function translateTextFree(text, targetLang = "en") {
  const clean = String(text || "").trim();
  if (!clean) return clean;

  const { masked, tokens } = protectMathTokens(clean);
  const prepared = applyGlossaryBeforeTranslate(masked, targetLang);
  const sl = targetLang === "en" ? "bn" : "en";

  const providers = [
    () => fetchGoogleTranslateFree(prepared, sl, targetLang),
    () => fetchMyMemoryTranslate(prepared, sl, targetLang),
    () => fetchAppsScriptTranslate(prepared, sl, targetLang)
  ];

  let lastError = null;
  for (const runProvider of providers) {
    try {
      const rawTranslated = await runProvider();
      return restoreMathTokens(rawTranslated, tokens).trim();
    } catch (err) {
      lastError = err;
    }
  }

  throw new Error(`সব অনুবাদ সার্ভার ব্যর্থ হয়েছে (${lastError?.message || "Network error"})।`);
}

window.translateSinglePaperQ = async idx => {
  const q = S.paperQuestions[idx];
  if (!q) return;
  const hasBengali = /[\u0980-\u09FF]/.test(q.text);
  const targetLang = hasBengali ? "en" : "bn";
  setBgDock(true, "🌐 কেমিস্ট্রি ও ম্যাথ সংরক্ষিত অনুবাদ...", 50, "অপেক্ষা করুন...");
  try {
    q.text = await translateTextFree(q.text, targetLang);
    if (Array.isArray(q.options)) {
      for (const opt of q.options) opt.text = await translateTextFree(opt.text, targetLang);
    }
    if (Array.isArray(q.subQuestions)) {
      for (const sq of q.subQuestions) sq.text = await translateTextFree(sq.text, targetLang);
    }
    if ($("optSerialStyle")) $("optSerialStyle").value = targetLang === "en" ? "en_lower" : "bn";
    renderPaper();
    setBgDock(false);
    msg(targetLang === "en" ? "প্রশ্নটি ইংরেজিতে অনূদিত হয়েছে।" : "প্রশ্নটি বাংলায় অনূদিত হয়েছে।");
  } catch (err) {
    setBgDock(false);
    msg(err.message);
  }
};

window.togglePaperSection = h => {
  let n = h.nextElementSibling;
  while (n && !n.classList.contains("sectionhead")) {
    n.classList.toggle("hidden");
    n = n.nextElementSibling;
  }
};

["paperFont", "optLayoutMode", "optSerialStyle", "paperColumns", "colLineStyle", "colLineWidth", "paperSize", "paperOrientation", "paperAlign", "paperFontSize", "autoPageBreakAfter", "mixedSplitMode"].forEach(id => {
  if ($(id)) $(id).onchange = () => { if (S.paperQuestions.length) renderPaper(); };
});

if ($("clearPaperBtn")) {
  $("clearPaperBtn").onclick = () => {
    S.paperQuestions = [];
    S.manualBreaks.clear();
    S.showAnswerSheet = false;
    updatePaperTopBadges();
    if ($("paperStatsStrip")) $("paperStatsStrip").classList.add("hidden");
    if ($("horizontalAnswerSheet")) $("horizontalAnswerSheet").classList.add("hidden");
    if ($("paperPreview")) $("paperPreview").innerHTML = `<div class="placeholder"><div>📄</div><b>প্রশ্নপত্র রিসেট করা হয়েছে</b></div>`;
  };
}
if ($("printPaper")) $("printPaper").onclick = () => { if (!S.paperQuestions.length) return msg("আগে প্রশ্নপত্র তৈরি করুন।"); window.print(); };

if ($("downloadDocxBtn")) {
  $("downloadDocxBtn").onclick = () => {
    if (!S.paperQuestions.length) return msg("আগে প্রশ্নপত্র তৈরি করুন।");
    const clone = $("paperPreview").cloneNode(true);
    clone.querySelectorAll(".qtools, .no-print").forEach(el => el.remove());
    clone.querySelectorAll("[contenteditable]").forEach(el => el.removeAttribute("contenteditable"));
    clone.querySelectorAll(".katex-mathml").forEach(el => el.remove());

    const col = Number($("paperColumns")?.value) || 2;
    const fontFamily = $("paperFont")?.value || "'Kalpurush', 'Hind Siliguri', sans-serif";
    const fontSize = $("paperFontSize")?.value || "11";
    const pageSize = $("paperSize")?.value || "A4";
    const isLegal = pageSize === "Legal";
    const pageW = isLegal ? "8.5in" : "210mm";
    const pageH = isLegal ? "14in" : "297mm";
    const showLine = ($("colLineStyle")?.value || "none") !== "none" ? "true" : "false";

    const wordHtml = `
      <html xmlns:o="urn:schemas-microsoft-com:office:office"
            xmlns:w="urn:schemas-microsoft-com:office:word"
            xmlns="http://www.w3.org/TR/REC-html40">
      <head>
        <meta charset="utf-8">
        <meta http-equiv="Content-Type" content="text/html; charset=utf-8">
        <title>Question Paper</title>
        <style>
          @page WordSection1 {
            size: ${pageW} ${pageH};
            margin: 0.5in 0.5in 0.5in 0.5in;
            mso-header-margin: 0.3in;
            mso-footer-margin: 0.3in;
            mso-columns: ${col} even 0.25in;
            mso-column-separator: ${showLine};
          }
          div.WordSection1 { page: WordSection1; }
          body { font-family: ${fontFamily}; font-size: ${fontSize}pt; line-height: 1.42; color: #000000; }
          table { border-collapse: collapse; width: 100%; }
          td, th { vertical-align: top; padding: 2pt 4pt; }
          .paperhead { text-align: center; border-bottom: 1.5pt solid #000; padding-bottom: 6pt; margin-bottom: 8pt; }
          .paperhead h2 { margin: 0; font-size: 15pt; font-weight: bold; }
          .paperhead h3 { margin: 2pt 0; font-size: 12pt; font-weight: bold; }
          .sectionhead { font-weight: bold; text-align: center; background: #f1f5f9; border-top: 1pt solid #000; border-bottom: 1pt solid #000; padding: 3pt; margin: 8pt 0 6pt; }
          .qblock { margin-bottom: 7pt; page-break-inside: avoid; }
          .opts { margin-left: 14pt; margin-top: 2pt; }
          .subqs { margin-left: 14pt; margin-top: 2pt; }
          .page-break-marker { page-break-before: always; break-before: page; }
        </style>
      </head>
      <body><div class="WordSection1">${clone.innerHTML}</div></body>
      </html>
    `;

    const blob = new Blob(["\ufeff", wordHtml], { type: "application/msword;charset=utf-8" });
    const a = document.createElement("a");
    const title = ($("editableExam")?.innerText || $("pExam")?.value || "Question_Paper")
      .trim()
      .replace(/[^\w\u0980-\u09FF]+/g, "_");
    a.href = URL.createObjectURL(blob);
    a.download = `${title}.doc`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(a.href), 1500);
    msg("Editable Word (.doc) ফাইল ডাউনলোড শুরু হয়েছে!");
  };
}

if ($("downloadPdfBtn")) {
  $("downloadPdfBtn").onclick = async () => {
    if (!S.paperQuestions.length) return msg("আগে প্রশ্নপত্র তৈরি করুন।");
    const el = $("paperPreview");
    const clone = el.cloneNode(true);
    clone.querySelectorAll(".qtools").forEach(x => x.remove());
    clone.style.border = "none";
    clone.style.padding = "0";
    clone.style.transform = "none";

    const size = ($("paperSize")?.value || "A4").toLowerCase();
    const orient = $("paperOrientation")?.value || "portrait";
    const title = ($("editableExam")?.innerText || $("pExam")?.value || "Question_Paper").replace(/[^\w\u0980-\u09FF]+/g, "_");

    if (!window.html2pdf) {
      window.print();
      return;
    }

    setBgDock(true, "📕 PDF তৈরি হচ্ছে...", 60, "অপেক্ষা করুন...");
    try {
      await html2pdf().set({
        margin: [10, 10, 10, 10],
        filename: `${title}.pdf`,
        image: { type: "jpeg", quality: 0.98 },
        html2canvas: { scale: 2, useCORS: true },
        jsPDF: { unit: "mm", format: size, orientation: orient }
      }).from(clone).save();
      setBgDock(false);
      msg("PDF সফলভাবে ডাউনলোড হয়েছে!");
    } catch (err) {
      setBgDock(false);
      window.print();
    }
  };
}

if ($("savePaper")) {
  $("savePaper").onclick = async () => {
    if (!S.isAdmin) return msg("শুধুমাত্র অ্যাডমিন প্রশ্নপত্র সংরক্ষণ করতে পারেন।");
    if (!S.paperQuestions.length) return msg("আগে প্রশ্নপত্র তৈরি করুন।");
    await api("savePaper", {
      title: $("editableExam")?.innerText || $("pExam")?.value || "Examination",
      institution: $("editableInst")?.innerText || $("pInstitution")?.value,
      subjectId: $("pSubject")?.value,
      classId: $("pClass")?.value,
      examName: $("editableExam")?.innerText || $("pExam")?.value,
      examYear: $("pExamYear")?.value,
      time: $("pTime")?.value,
      fullMarks: $("pMarks")?.value,
      layout: $("paperColumns")?.value,
      paperSize: $("paperSize")?.value,
      orientation: $("paperOrientation")?.value,
      instructions: $("editableInstNote")?.innerText || $("pInstructions")?.value,
      items: S.paperQuestions.map((q, i) => ({ questionId: q.id, section: q.section, order: i + 1, marks: q.marks || 1 }))
    });
    await refresh();
    msg("প্রশ্নপত্র ডাটাবেসে সংরক্ষিত হয়েছে।");
  };
}

/* PENDING APPROVAL QUEUE */
function renderPendingQueue() {
  const box = $("pendingQueueList");
  if (!box) return;
  if (!S.pendingQuestions.length) {
    box.innerHTML = `<div class="empty">অপেক্ষমাণ কোনো প্রশ্ন নেই।</div>`;
    return;
  }
  box.innerHTML = S.pendingQuestions.map((pq, idx) => `
    <div class="recent-item">
      <div>
        <b>${formatSerialNum(idx + 1, "bn")}. [${esc(pq.type || "MCQ")}] ${esc(pq.text)}</b>
        <small>${[clsName(pq.classId), subjName(pq.subjectId), chapName(pq.chapterId)].filter(x => x && x !== "—").map(esc).join(" • ") || "—"}</small>
      </div>
      <div class="rowgap">
        <button type="button" class="actionbtn" onclick="openQ(S.pendingQuestions[${idx}])">এডিট</button>
        <button type="button" class="actionbtn success-btn" onclick="approvePendingItem(${idx})">✔ Approve</button>
        <button type="button" class="actionbtn danger-btn" onclick="rejectPendingItem(${idx})">✕ Reject</button>
      </div>
    </div>
  `).join("");
}

window.approvePendingItem = async idx => {
  if (!S.isAdmin) return msg("শুধুমাত্র অ্যাডমিন অনুমোদন দিতে পারেন।");
  const item = S.pendingQuestions[idx];
  if (!item) return;
  S.pendingQuestions.splice(idx, 1);
  saveLocalExtras();
  if (S.api) {
    try { await api("saveQuestion", { id: "", data: item }); await refresh(); }
    catch (_) { S.questions.push({ ...item, id: "q_" + Date.now() }); }
  } else {
    S.questions.push({ ...item, id: "q_" + Date.now() });
  }
  renderAll();
  msg("প্রশ্নটি অনুমোদিত হয়ে প্রশ্নব্যাংকে যুক্ত হয়েছে!");
};

window.rejectPendingItem = idx => {
  if (!S.isAdmin) return msg("শুধুমাত্র অ্যাডমিন বাতিল করতে পারেন।");
  S.pendingQuestions.splice(idx, 1);
  saveLocalExtras();
  renderAll();
  msg("পেন্ডিং প্রশ্ন বাতিল করা হয়েছে।");
};

/* ADMIN DUPLICATE AUTO-SEARCH & CLEANER */
function normalizeDupKey(q) {
  const norm = v => String(v ?? '').normalize('NFC').trim().replace(/\s+/g,' ');
  if (!norm(q.text)) return '';
  return JSON.stringify([q.type,q.classId,q.subjectId,q.chapterId,q.topicId,norm(q.text),q.imageUrl||'',(q.options||[]).map(o=>[norm(o.text),!!o.correct]).sort((a,b)=>JSON.stringify(a).localeCompare(JSON.stringify(b))),(q.subQuestions||[]).map(x=>[norm(x.text),x.marks])]);
}

if ($("scanDuplicatesBtn")) {
  $("scanDuplicatesBtn").onclick = () => {
    if (!S.isAdmin) return msg("শুধুমাত্র অ্যাডমিন ডুপ্লিকেট স্ক্যান করতে পারেন।");
    const seen = new Map();
    const dupGroups = [];
    const idsToDelete = [];

    S.questions.forEach(q => {
      const key = normalizeDupKey(q);
      if (!key || key.endsWith("::")) return;
      if (!seen.has(key)) {
        seen.set(key, [q]);
      } else {
        seen.get(key).push(q);
      }
    });

    seen.forEach(group => {
      if (group.length > 1) {
        dupGroups.push(group);
        for (let i = 1; i < group.length; i++) {
          idsToDelete.push(String(group[i].id));
        }
      }
    });

    S.duplicateIdsToRemove = idsToDelete;
    const listBox = $("duplicateGroupsList");

    if (!dupGroups.length) {
      $("duplicateScanSummary").innerHTML = `<span style="color:#15803d;font-weight:700">✅ কোনো ডুপ্লিকেট প্রশ্ন পাওয়া যায়নি!</span>`;
      $("removeAllDuplicatesBtn").classList.add("hidden");
      listBox.innerHTML = "";
      return;
    }

    $("duplicateScanSummary").innerHTML = `<b>${dupGroups.length}</b>টি ডুপ্লিকেট গ্রুপ পাওয়া গেছে। <b>১টি করে রেখে মোট ${idsToDelete.length}টি অতিরিক্ত ডুপ্লিকেট প্রশ্ন</b> পর্যালোচনা করা যাবে।`;
    $("removeAllDuplicatesBtn").classList.remove("hidden");
    $("removeAllDuplicatesBtn").textContent = `🗑️ ১টি রেখে সব ডুপ্লিকেট বাদ দিন (${idsToDelete.length}টি)`;

    listBox.innerHTML = dupGroups.map((grp, gIdx) => `
      <div class="recent-item">
        <div>
          <b>গ্রুপ #${formatSerialNum(gIdx + 1, "bn")} (${formatSerialNum(grp.length, "bn")}টি কপি)</b>
          <h3>${esc(grp[0].text)}</h3><div class="dup-grid">${grp.map(q=>`<div class="dup-copy"><div>${renderOptionsBlockHtml(q)}</div><small>${qbpTags(q)}</small><button type="button" data-dup-id="${esc(q.id)}">প্রশ্ন দেখুন</button></div>`).join("")}</div>
        </div>
        <span class="badge">${esc(grp[0].type || "MCQ")}</span>
      </div>
    `).join("");
    listBox.querySelectorAll("[data-dup-id]").forEach(b=>b.onclick=()=>openViewQ(b.dataset.dupId));
    renderMath(listBox);
  };
}

if ($("removeAllDuplicatesBtn")) {
  $("removeAllDuplicatesBtn").onclick = async () => {
    if (!S.isAdmin) return msg("শুধুমাত্র অ্যাডমিন ডুপ্লিকেট মুছতে পারেন।");
    const ids = [...S.duplicateIdsToRemove];
    if (!ids.length) return;
    if (!confirm(`প্রতিটি ডুপ্লিকেট প্রশ্নের ১টি রেখে বাকি ${ids.length}টি ডুপ্লিকেট প্রশ্ন ডাটাবেস থেকে মুছে ফেলবেন?`)) return;

    try {
      if (S.api) {
        await api("bulkDeleteQuestions", { ids }, { showLoader: true });
        await refresh();
      } else {
        const delSet = new Set(ids);
        S.questions = S.questions.filter(q => !delSet.has(String(q.id)));
        renderAll();
      }
      S.duplicateIdsToRemove = [];
      $("removeAllDuplicatesBtn").classList.add("hidden");
      $("duplicateScanSummary").innerHTML = `<span style="color:#15803d;font-weight:700">✅ ${ids.length}টি ডুপ্লিকেট প্রশ্ন মুছে ফেলা হয়েছে এবং প্রতিটি প্রশ্নের ১টি কপি সংরক্ষিত আছে।</span>`;
      $("duplicateGroupsList").innerHTML = "";
      msg(`১টি করে রেখে ${ids.length}টি ডুপ্লিকেট প্রশ্ন বাদ দেওয়া হয়েছে!`);
    } catch (err) {
      msg(err.message);
    }
  };
}

/* ACADEMIC SETUP & SETTINGS/FONT/PASSWORD/BACKUP */
function renderSetup() {
  if (!$("setupTitle") || !$("setupRows")) return;
  const tab = S.tab;
  const headers = {
    classes: ["শ্রেণি (Class)", "স্তর (Level)", "বিভাগ (Group)"],
    subjects: ["বিষয় (Subject)", "কোড", "শ্রেণি", "ভাষা"],
    chapters: ["অধ্যায় (Chapter)", "বিষয়", "শ্রেণি", "নম্বর"],
    topics: ["টপিক (Topic)", "অধ্যায়"],
    boards: ["বোর্ড (Board)", "কোড"]
  };
  $("setupTitle").textContent = tab.toUpperCase();
  $("setupHead").innerHTML = "<tr>" + headers[tab].map(x => `<th>${x}</th>`).join("") + "<th>অ্যাকশন</th></tr>";
  const list = S[tab] || [];
  $("setupRows").innerHTML = list.map(x => {
    const vals = tab === "classes" ? [x.name, x.level, x.group]
      : tab === "subjects" ? [x.name, x.code, clsName(x.classId), x.language]
      : tab === "chapters" ? [x.name, subjName(x.subjectId), clsName(x.classId), x.number]
      : tab === "topics" ? [x.name, chapName(x.chapterId)]
      : [x.name, x.code];
    return `<tr>${vals.map(v => `<td>${esc(v || "—")}</td>`).join("")}
      <td><button type="button" class="actionbtn" onclick="openAcademic('${tab}','${x.id}')">এডিট</button>
      <button type="button" class="actionbtn" onclick="delAcademic('${tab}','${x.id}')">ডিলিট</button></td></tr>`;
  }).join("");
  if ($("setupEmpty")) $("setupEmpty").classList.toggle("hidden", list.length > 0);
}

document.querySelectorAll("[data-tab]").forEach(b => {
  b.onclick = () => {
    S.tab = b.dataset.tab;
    document.querySelectorAll(".tab").forEach(x => x.classList.toggle("active", x === b));
    renderSetup();
  };
});

window.openAcademic = (tab, id = null) => {
  if (!S.isAdmin) return msg("শুধুমাত্র অ্যাডমিন একাডেমিক সেটআপ পরিবর্তন করতে পারেন।");
  const x = id ? S[tab].find(i => String(i.id) === String(id)) : {};
  $("academicModalTitle").textContent = (id ? "সম্পাদনা: " : "নতুন যুক্ত করুন: ") + tab;
  $("academicForm").dataset.tab = tab;
  $("academicForm").dataset.id = id || "";
  let html = `<div class="formgroup"><label>নাম (Name) *</label><input name="name" value="${esc(x.name || "")}" required></div>`;
  if (tab === "classes") {
    html += `<div class="formgroup"><label>স্তর (Level)</label><input name="level" value="${esc(x.level || "")}" placeholder="Secondary / Higher Secondary"></div>
             <div class="formgroup"><label>বিভাগ (Group)</label><input name="group" value="${esc(x.group || "")}" placeholder="Science / General"></div>`;
  } else if (tab === "subjects") {
    html += `<div class="formgroup"><label>কোড (Code)</label><input name="code" value="${esc(x.code || "")}"></div>
             <div class="formgroup"><label>শ্রেণি (Class)</label><select name="classId"><option value="">সকল শ্রেণি</option>${S.classes.map(c => `<option value="${c.id}" ${String(x.classId) === String(c.id) ? "selected" : ""}>${esc(c.name)}</option>`).join("")}</select></div>`;
  } else if (tab === "chapters") {
    html += `<div class="formgroup"><label>বিষয় (Subject) *</label><select name="subjectId" required><option value="">নির্বাচন করুন</option>${S.subjects.map(s => `<option value="${s.id}" ${String(x.subjectId) === String(s.id) ? "selected" : ""}>${esc(s.name)}</option>`).join("")}</select></div>
             <div class="formgroup"><label>শ্রেণি (Class)</label><select name="classId"><option value="">নির্বাচন করুন</option>${S.classes.map(c => `<option value="${c.id}" ${String(x.classId) === String(c.id) ? "selected" : ""}>${esc(c.name)}</option>`).join("")}</select></div>
             <div class="formgroup"><label>অধ্যায় নম্বর</label><input name="number" type="number" value="${esc(x.number || "")}"></div>`;
  } else if (tab === "topics") {
    html += `<div class="formgroup"><label>অধ্যায় (Chapter) *</label><select name="chapterId" required><option value="">নির্বাচন করুন</option>${S.chapters.map(c => `<option value="${c.id}" ${String(x.chapterId) === String(c.id) ? "selected" : ""}>${esc(c.name)}</option>`).join("")}</select></div>`;
  } else if (tab === "boards") {
    html += `<div class="formgroup"><label>কোড</label><input name="code" value="${esc(x.code || "")}"></div>`;
  }
  $("academicFields").innerHTML = html;
  $("academicModal").classList.remove("hidden");
};

if ($("addAcademic")) $("addAcademic").onclick = () => window.openAcademic(S.tab);
if ($("closeAcademic")) $("closeAcademic").onclick = () => $("academicModal").classList.add("hidden");
if ($("cancelAcademic")) $("cancelAcademic").onclick = () => $("academicModal").classList.add("hidden");

if ($("academicForm")) {
  $("academicForm").onsubmit = async e => {
    e.preventDefault();
    if (!S.isAdmin) return msg("শুধুমাত্র অ্যাডমিন সেটআপ সংরক্ষণ করতে পারেন।");
    const f = e.currentTarget;
    const data = Object.fromEntries(new FormData(f).entries());
    await api("saveAcademic", { entity: f.dataset.tab, id: f.dataset.id, data });
    $("academicModal").classList.add("hidden");
    await refresh();
    msg("সফলভাবে সংরক্ষিত হয়েছে।");
  };
}

window.delAcademic = async (tab, id) => {
  if (!S.isAdmin) return msg("শুধুমাত্র অ্যাডমিন ডিলিট করতে পারেন।");
  if (!confirm("আপনি কি নিশ্চিতভাবে এটি ডিলিট করতে চান?")) return;
  try {
    await api("deleteAcademic", { entity: tab, id });
    await refresh();
    msg("ডিলিট সম্পন্ন হয়েছে।");
  } catch (e) {
    msg(e.message);
  }
};

if ($("applyGeneralFontBtn")) {
  $("applyGeneralFontBtn").onclick = () => {
    applyGeneralFont($("generalFontSelect").value, $("generalFontSizeSelect").value);
    msg("ওয়েবসাইটের জেনারেল ফন্ট ও সাইজ পরিবর্তন করা হয়েছে!");
  };
}

if ($("changePassBtn")) {
  $("changePassBtn").onclick = async () => {
    if (!S.isAdmin) return msg("শুধুমাত্র অ্যাডমিন পাসওয়ার্ড পরিবর্তন করতে পারেন।");
    const cur = $("curPassInput").value.trim();
    const next = $("newPassInput").value.trim();
    const check = await api("verifyAdmin", {password:cur}); if (!check.authenticated) return msg("বর্তমান পাসওয়ার্ড সঠিক নয়।");
    if (next.length < 8) return msg("নতুন পাসওয়ার্ড কমপক্ষে ৪ অক্ষরের হতে হবে।");
    try { await api("setAdminPass", {password:next}); S.token=""; S.isAdmin=false; applyAdminState(); } catch(e) { return msg(e.message); }
    $("curPassInput").value = "";
    $("newPassInput").value = "";
    msg("অ্যাডমিন পাসওয়ার্ড সফলভাবে আপডেট হয়েছে!");
  };
}

function renderAdminLogs() {
  const body = $("adminLoginLogsBody");
  if (!body) return;
  if (!S.adminLoginLogs.length) {
    body.innerHTML = `<tr><td colspan="4" style="text-align:center;color:#64748b">কোনো অ্যাডমিন লগইন লগ নেই।</td></tr>`;
    return;
  }
  body.innerHTML = S.adminLoginLogs.map((l, idx) => `<tr>
    <td>${formatSerialNum(idx + 1, "bn")}</td>
    <td>${esc(l.event)}</td>
    <td><span class="badge">${esc(l.status)}</span></td>
    <td><small>${esc(l.time)}</small></td>
  </tr>`).join("");
}

function renderUploadLogs() {
  if (!$("uploadLogsBody")) return;
  $("uploadLogsBody").innerHTML = (S.uploadLogs || []).map(l => `<tr>
    <td>${String(l.createdAt || "").slice(0, 16).replace("T", " ")}</td>
    <td>${esc(l.fileName)}</td><td>${esc(l.questionType)}</td><td>${l.totalRows}</td>
    <td style="color:#059669;font-weight:700">${l.imported}</td><td>${l.duplicates}</td><td style="color:#dc2626">${l.failed}</td>
    <td><small>${esc(l.errors || "OK")}</small></td>
  </tr>`).join("");
}

if ($("saveUrl")) $("saveUrl").onclick = () => { if(!S.isAdmin)return; msg("নতুন URL যাচাই করতে লগআউট করে নতুন URL দিয়ে লগইন করুন।"); };
if ($("testUrl")) $("testUrl").onclick = async () => { if(!S.isAdmin)return; await refresh(); };
if ($("migrateDbBtn")) {
  $("migrateDbBtn").onclick = async () => {
    if (!confirm("বিদ্যমান ডেটা অক্ষুণ্ণ রেখে ডাটাবেস v4.2-তে আপগ্রেড করতে চান?")) return;
    const res = await api("migrateDatabase");
    msg(res.message);
    await refresh();
  };
}

if ($("backupCloudBtn")) {
  $("backupCloudBtn").onclick = async () => {
    await api("backupDatabase");
    msg("Google Drive-এ স্ন্যাপশট ব্যাকআপ সম্পন্ন হয়েছে!");
  };
}

if ($("backupJsonBtn")) {
  $("backupJsonBtn").onclick = async () => {
    const res = await api("backupDatabase");
    const blob = new Blob([JSON.stringify(res.dump, null, 2)], { type: "application/json" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = `QuestionBankPro_FullBackup_${new Date().toISOString().slice(0, 10)}.json`;
    a.click();
  };
}

if ($("backupAll")) {
  $("backupAll").onclick = async () => {
    if (!await loadSpreadsheetLibrary()) return msg("Excel লাইব্রেরি লোড হয়নি।");
    const ws = XLSX.utils.json_to_sheet(S.questions), wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "AllQuestions");
    XLSX.writeFile(wb, "QuestionBankPro_All_Backup.xlsx");
  };
}

if ($("restoreJsonBtn")) $("restoreJsonBtn").onclick = () => $("restoreFileInput").click();
if ($("restoreFileInput")) {
  $("restoreFileInput").onchange = async e => {
    const file = e.target.files[0];
    if (!file) return;
    if (!confirm("সতর্কতা: ব্যাকআপ রিস্টোর করলে বর্তমান শিটগুলো ব্যাকআপ ফাইল অনুযায়ী আপডেট হবে। এগিয়ে যাবেন?")) return;
    try {
      const json = JSON.parse(await file.text());
      const res = await api("restoreDatabase", { backupData: json });
      msg(res.message);
      await refresh();
    } catch (err) {
      msg(err.message);
    } finally {
      e.target.value = "";
    }
  };
}

if ($("lang")) {
  $("lang").onclick = () => {
    S.lang = S.lang === "bn" ? "en" : "bn";
    storage.setItem("qbp_lang", S.lang);
    document.querySelectorAll("[data-en][data-bn]").forEach(x => (x.textContent = x.dataset[S.lang]));
    $("lang").textContent = S.lang === "bn" ? "English" : "বাংলা";
  };
}

if ($("year")) $("year").textContent = new Date().getFullYear();
if ($("apiUrl")) $("apiUrl").value = S.api;
applyGeneralFont(S.generalFont, S.generalFontSize);
loadLocalExtras();
hydrateQuestionsAndAcademicAuto();
syncModeInputs();
renderAll();
if (S.api) setTimeout(async () => {const data=await bankCache.load(pilotCacheKey()); if(data){Object.assign(S,data); renderAll(); conn(false,"Cached · syncing");} await refresh();},0); else conn(false, "সংযুক্ত নয়");

/* ENHANCEMENTS: ENGLISH FILTER, POPOVER CONFIG, FIT-TO-SCREEN & FULL PAPER TRANSLATION */
if ($("quickEnFilterBtn")) {
  $("quickEnFilterBtn").onclick = () => {
    const sel = $("fLanguage");
    const nextEn = sel.value !== "English";
    sel.value = nextEn ? "English" : "";
    $("quickEnFilterBtn").classList.toggle("active", nextEn);
    renderBank();
  };
}

document.querySelectorAll(".config-pop-btn").forEach(btn => {
  btn.onclick = () => {
    const targetId = btn.dataset.pop;
    const targetEl = $(targetId);
    if (!targetEl) return;
    const willOpen = targetEl.classList.contains("hidden");
    document.querySelectorAll(".config-popover").forEach(p => p.classList.add("hidden"));
    document.querySelectorAll(".config-pop-btn").forEach(b => b.classList.remove("active"));
    if (willOpen) {
      targetEl.classList.remove("hidden");
      btn.classList.add("active");
    }
  };
});

document.querySelectorAll(".close-pop-btn").forEach(btn => {
  btn.onclick = () => {
    document.querySelectorAll(".config-popover").forEach(p => p.classList.add("hidden"));
    document.querySelectorAll(".config-pop-btn").forEach(b => b.classList.remove("active"));
  };
});

if ($("fitScreenToggleBtn")) {
  $("fitScreenToggleBtn").onclick = () => {
    const vp = $("previewFitViewport");
    if (!vp) return;
    const isFit = vp.classList.toggle("fit-screen-mode");
    $("fitScreenToggleBtn").classList.toggle("active", isFit);
  };
}

function convertDigits(str, toEn = true) {
  const bn = ["০", "১", "২", "৩", "৪", "৫", "৬", "৭", "৮", "৯"];
  const en = ["0", "1", "2", "3", "4", "5", "6", "7", "8", "9"];
  let s = String(str || "");
  for (let i = 0; i < 10; i++) {
    s = toEn ? s.split(bn[i]).join(en[i]) : s.split(en[i]).join(bn[i]);
  }
  return s;
}

if ($("translateAllBtn")) {
  $("translateAllBtn").onclick = async () => {
    if (!S.paperQuestions.length) return msg("আগে প্রশ্নপত্র তৈরি করুন।");
    const sampleText = [$("pInstitution")?.value || "", ...S.paperQuestions.map(q => q.text)].join(" ");
    const hasBengali = /[\u0980-\u09FF]/.test(sampleText);
    const targetLang = hasBengali ? "en" : "bn";
    const totalSteps = S.paperQuestions.length + 4;
    let step = 0;

    const updateProgress = label => {
      step++;
      const pct = Math.min(100, Math.round((step / totalSteps) * 100));
      setBgDock(true, `🌐 অনুবাদ চলছে (${pct}%)`, pct, label);
    };

    setBgDock(true, "🌐 কলেজের নাম ও সম্পূর্ণ প্রশ্নপত্র অনুবাদ হচ্ছে...", 5, "শুরু হচ্ছে...");
    try {
      for (const fid of ["pInstitution", "pExam", "pTime", "pInstructions"]) {
        updateProgress("হেডার ও পরীক্ষার তথ্য অনুবাদ হচ্ছে...");
        const el = $(fid);
        if (el && el.value.trim()) {
          el.value = await translateTextFree(el.value.trim(), targetLang);
        }
      }
      if ($("pExamYear")) $("pExamYear").value = convertDigits($("pExamYear").value, targetLang === "en");
      if ($("pMarks")) $("pMarks").value = convertDigits($("pMarks").value, targetLang === "en");

      for (let i = 0; i < S.paperQuestions.length; i++) {
        updateProgress(`${i + 1} / ${S.paperQuestions.length} প্রশ্ন অনুবাদ হচ্ছে...`);
        const q = S.paperQuestions[i];
        q.text = await translateTextFree(q.text, targetLang);
        if (Array.isArray(q.options)) {
          for (const opt of q.options) opt.text = await translateTextFree(opt.text, targetLang);
        }
        if (Array.isArray(q.subQuestions)) {
          for (const sq of q.subQuestions) sq.text = await translateTextFree(sq.text, targetLang);
        }
      }

      if ($("optSerialStyle")) $("optSerialStyle").value = targetLang === "en" ? "en_lower" : "bn";
      renderPaper();

      const metaEl = $("editableMeta");
      if (metaEl && targetLang === "en") {
        metaEl.innerHTML = await translateTextFree(metaEl.innerText, "en");
      }

      if ($("paperPreview")) {
        $("paperPreview").classList.toggle("lang-en", targetLang === "en");
      }
      applyPaperDisplayState();
      setBgDock(false);
      msg(targetLang === "en" ? "কলেজের নামসহ সম্পূর্ণ প্রশ্নপত্র ইংরেজিতে অনূদিত হয়েছে।" : "কলেজের নামসহ সম্পূর্ণ প্রশ্নপত্র বাংলায় অনূদিত হয়েছে।");
    } catch (err) {
      setBgDock(false);
      msg(err.message);
    }
  };
}

if ($("connectPublic")) $("connectPublic").onclick = () => S.isAdmin ? nav("settings") : openAdminLoginModal();
storage.removeItem("qbp_admin_pass");
let syncBusy=false;
setInterval(async()=>{if(!S.api || syncBusy || document.hidden || document.querySelector(".view.active")?.id === "view-settings") return; syncBusy=true; try { await refresh(); } finally {syncBusy=false;}},60000);
function makeMcqSets(questions,count) {
 const mcqs=questions.filter(q=>q.type==="MCQ");
 if(mcqs.some(q=>!q.options || q.options.filter(o=>o.correct).length!==1)) throw Error("প্রতিটি MCQ-তে একটি সঠিক উত্তর নির্ধারণ করুন।");
 const base=shuffle(mcqs); return Array.from({length:count},(_,i)=>({label:String.fromCharCode(65+i),questions:base.slice(i%base.length).concat(base.slice(0,i%base.length)).map(q=>({...q,options: /উপরের সব|উপরের কোন|all of the above|none of the above|both [ab]/i.test(q.options.map(o=>o.text).join(" ")) ? q.options.slice() : shuffle(q.options)}))}));
}
if ($("printSets")) $("printSets").onclick=()=>{
 try {
 const sets=makeMcqSets(S.paperQuestions,Number($("mcqSetCount").value)); if(!sets[0]?.questions.length) return msg("আগে MCQ নির্বাচন করুন।");
 const w=window.open("","_blank"); if(!w) return msg("পপআপ অনুমতি দিন।");
 const serial=$("optSerialStyle")?.value||"bn"; const title=esc($("pInstitution")?.value||"");
 const pages=sets.map(s=>`<section><h2>${title}</h2><h3>${esc($("pExam")?.value||"")} — MCQ Set ${s.label}</h3><div class="questions">${s.questions.map((q,i)=>buildQuestionBlockHtml(q,i,serial,"grid")).join("")}</div></section>`).join("");
 const cq=S.paperQuestions.filter(q=>q.type!=="MCQ");
 const other=cq.length?`<section><h2>${title}</h2><h3>CQ / অন্যান্য (সকল সেটের জন্য)</h3>${cq.map((q,i)=>buildQuestionBlockHtml(q,i,serial,"grid")).join("")}</section>`:"";
 const keys=`<section><h2>উত্তরমালা</h2>${sets.map(s=>`<h3>Set ${s.label}</h3><table class="keytable">${Array.from({length:Math.ceil(s.questions.length/10)},(_,r)=>`<tr>${s.questions.slice(r*10,r*10+10).map((q,i)=>`<td>${formatSerialNum(r*10+i+1,serial)}. ${getOptLabel(q.options.findIndex(o=>o.correct),serial)}</td>`).join("")}</tr>`).join("")}</table>`).join("")}</section>`;
 w.document.write(`<!doctype html><html lang="bn"><meta charset="utf-8"><title>MCQ Sets</title><style>body{font-family:Arial,sans-serif;margin:20px}.keytable{border-collapse:collapse;width:100%;table-layout:fixed}.keytable td{border:1px solid #555;padding:6px;text-align:center}section{break-after:page}section:last-child{break-after:auto}h2,h3{text-align:center}.questions{columns:2;column-gap:24px}.qblock{break-inside:avoid;margin:0 0 12px}.qtools{display:none}.opts,.keys{display:grid;grid-template-columns:repeat(2,1fr);gap:5px}.keys{grid-template-columns:repeat(10,1fr)}@media print{button{display:none}}</style><button onclick="window.print()">Print / PDF</button>${pages}${other}${keys}</html>`); w.document.close(); w.document.querySelectorAll('[contenteditable]').forEach(e=>{e.removeAttribute('contenteditable');e.removeAttribute('onblur')});
 } catch(e){msg(e.message);}
};

function groupedQuestions(rows) {
 const groups=new Map(); const norm=x=>String(x??"").normalize("NFC").trim().replace(/\s+/g," ").toLowerCase();
 for(const q of rows){if(q.active===false) continue; const key=JSON.stringify([q.type,q.classId,q.subjectId,q.chapterId,q.topicId,norm(q.text),q.imageUrl,(q.options||[]).map(o=>[norm(o.text),!!o.correct]).sort((a,b)=>JSON.stringify(a).localeCompare(JSON.stringify(b))),(q.subQuestions||[]).map(s=>norm(s.text))]); const prev=groups.get(key); if(!prev){groups.set(key,{...q,occurrences:[{board:q.board,year:q.year}]});continue;} prev.occurrences.push({board:q.board,year:q.year}); for(const k of ["board","year"]) prev[k]=[...new Set([prev[k],q[k]].flatMap(v=>String(v||"").split(/[,;|]+/)).map(v=>v.trim()).filter(Boolean))].join(", "); }
 return [...groups.values()];
}
const pasteBox=document.createElement('div'); pasteBox.className='card'; pasteBox.innerHTML='<h3>Google Sheets / Excel থেকে কপি-পেস্ট</h3><p>MCQ: Class, Subject, Chapter, Topic, Question, Option A, Option B, Option C, Option D, Right Answer, Board, Year (প্রথম লাইনে header)</p><textarea id="pasteRows" rows="5" style="width:100%" placeholder="Tab-separated rows"></textarea><button id="pasteImport" type="button">Import MCQ</button>'; $('view-settings').appendChild(pasteBox); $('pasteImport').onclick=async()=>{if(!S.isAdmin)return msg('আগে লগইন করুন');try{const lines=$('pasteRows').value.trim().split(/\r?\n/);const headers=lines.shift().split('\t').map(x=>x.trim());if(!headers.includes('Question')||!headers.includes('Subject'))throw Error('Question ও Subject header প্রয়োজন');const rows=lines.filter(Boolean).map(line=>{const cells=line.split('\t');if(cells.length!==headers.length)throw Error('কলাম সংখ্যা মিলছে না');return Object.fromEntries(headers.map((h,i)=>[h,cells[i]]));});const r=await api('bulkImport',{rows,meta:{defaultType:'MCQ',fileName:'Paste TSV'}});msg(`Imported ${r.imported}; duplicate ${r.duplicates}; failed ${r.failed}`);await refresh();}catch(e){msg(e.message);}};

function fillTopics(id,chapter,chapters){const el=$(id);if(!el)return;const old=el.value;el.innerHTML='<option value="">সব টপিক</option>'+S.topics.filter(t=>chapter?t.chapterId===chapter:chapters.some(c=>c.id===t.chapterId)).map(t=>`<option value="${esc(t.id)}">${esc(t.name)} (${S.questions.filter(q=>q.active!==false && String(q.topicId)===String(t.id)).length})</option>`).join('');el.value=old;if(el.selectedIndex<0)el.value='';}
function normalizeBoardRecord(q){const aliases={db:'Dhaka',dhaka:'Dhaka',ctgb:'Chattogram',ctg:'Chattogram',chattogram:'Chattogram',chittagong:'Chattogram',rb:'Rajshahi',cb:'Cumilla',jb:'Jashore',sb:'Sylhet',bb:'Barishal',dinb:'Dinajpur',mb:'Mymensingh',mat:'Medical Admission',dat:'Dental Admission'};const years=[];const boards=[];for(const part of String(q.board||'').split(/[,;|]+/)){const m=part.match(/(?:[:’'‘]|\s)\s*(\d{2}|\d{4})\s*$/);if(m)years.push(m[1].length===2?'20'+m[1]:m[1]);const name=(m?part.slice(0,m.index):part).trim();const key=name.toLowerCase().replace(/[^a-z]/g,'');if(name)boards.push(aliases[key]||name);}q.board=[...new Set(boards)].join(', ');if(years.length)q.year=[...new Set(years)].join(', ');if(boards.some(b=>/admission/i.test(b)))q.sourceType='Admission Questions';}
function boardMatch(q,b){return String(q.board||'').split(/[,;|]+/).some(v=>normKey(v)===normKey(b));}
$('fChapter').addEventListener('change',()=>{renderFilters();renderBank();});
for(const id of ['pClass','pSubject','pChapter']) $(id)?.addEventListener('change',renderPaperSelectors);
if ($('pickFromSetup')) $('pickFromSetup').onclick=()=>{for(const [a,b] of [['pClass','mClass'],['pSubject','mSubject'],['pChapter','mChapter'],['pTopic','mTopic']]){renderManualFilters();$(b).value=$(a).value;}switchPaperSubTab('manual');};
$('pTopic')?.addEventListener('change',()=>{$('pickFromSetup')?.click();});

/* v4.4 editor layout and in-app set preview */
(()=>{
const qsetup=$('pop-qsetup'), settings=$('pop-settings');
const section=(title)=>{const e=document.createElement('section');e.className='setup-step';const h=document.createElement('h3');h.textContent=title;e.append(h);return e;};
const grid=qsetup.querySelector('.formgrid4');const counts=section('২. প্রশ্ন সংখ্যা ও মানবণ্টন');const cg=document.createElement('div');cg.className='formgrid4';counts.append(cg);for(const id of ['pMcqTarget','pCqTarget','polyMcqCount','polyMcqPct','knowledgePct','comprehensionPct','applicationPct'])cg.append($(id).closest('.formgroup'));grid.after(counts);
const rules=section('৩. অধ্যায়ভিত্তিক বণ্টন ও উৎস');const ruleBox=$('chapterRules');rules.append($('pSource').closest('.formgroup'),$('pBoard').closest('.formgroup'),$('addChapterRule').parentElement,ruleBox);counts.after(rules);
const sets=section('৪. MCQ সেট ও উত্তরমালা');sets.append($('mcqSetCount'),$('printSets'));rules.after(sets);
const sizes={A4:['210mm','297mm'],Legal:['8.5in','14in'],Letter:['8.5in','11in'],A3:['297mm','420mm'],A5:['148mm','210mm'],B5:['176mm','250mm']};
const font=$('paperFont');for(const name of ['SolaimanLipi','Siyam Rupali','Bornomala','Noto Serif Bengali','Arial','Georgia','Cambria'])font.add(new Option(name,name));const upload=document.createElement('input');upload.type='file';upload.accept='.ttf,.otf,.woff,.woff2';upload.title='নিজস্ব ফন্ট';font.after(upload);upload.onchange=async()=>{try{const f=upload.files[0];if(!f)return;const name='CustomFont'+Date.now();const face=new FontFace(name,await f.arrayBuffer());await face.load();document.fonts.add(face);font.add(new Option(f.name,name));font.value=name;renderPaper();}catch(e){msg(e.message);}};
const wrapper=$('printPagesWrapper');const extra=document.createElement('div');extra.id='setPreviewPages';wrapper.append(extra);let generated=[];let signature='';
const sig=()=>JSON.stringify([S.paperQuestions.map(q=>[q.id,q.type,q.options?.length]),$('mcqSetCount').value]);
// Keep shuffle order stable when editing text; options are mapped by original index.
function syncGenerated(){for(const set of generated) for(const q of set.questions){const source=S.paperQuestions[q._sourceIndex];if(!source)continue;const order=q._optionOrder;Object.assign(q,source);q.options=order.map(i=>source.options[i]);q._optionOrder=order;}}
function createSets(){return makeMcqSets(S.paperQuestions,Number($('mcqSetCount').value)).map(set=>({...set,questions:set.questions.map(q=>({...q,_sourceIndex:S.paperQuestions.findIndex(x=>x.options?.includes(q.options[0])&&String(x.id)===String(q.id)),_optionOrder:q.options.map(o=>S.paperQuestions.find(x=>x.options?.includes(o)&&String(x.id)===String(q.id)).options.indexOf(o))}))}));}

window.paperSetOrder = {save:()=>generated.map(s=>({label:s.label,order:s.questions.map(q=>[q._sourceIndex,q._optionOrder])})),restore:sets=>{generated=sets.map(s=>({label:s.label,questions:s.order.map(([i,order])=>({...S.paperQuestions[i],_sourceIndex:i,_optionOrder:order,options:order.map(j=>S.paperQuestions[i].options[j])}))}));signature=sig();}};
function buildSets(){if(!S.paperQuestions.some(q=>q.type==='MCQ'))return msg('আগে MCQ নির্বাচন করুন।');try{generated=createSets();signature=sig();draw();extra.scrollIntoView({behavior:'smooth'});}catch(e){msg(e.message);}}
function draw(){extra.innerHTML='';const base=$('paperPreview');if(signature!==sig()){generated=[];if(Number($('mcqSetCount').value)>1&&S.paperQuestions.some(q=>q.type==='MCQ')){try{generated=createSets();signature=sig();}catch(e){base.classList.remove('set-base-hidden');return;}}}if(!generated.length){base.classList.remove('set-base-hidden');return;}syncGenerated();base.classList.add('set-base-hidden');const serial=$('optSerialStyle').value;const layout=$('optLayoutMode').value;const header=base.querySelector('.paperhead');const body=base.querySelector('.paperbody');const page=(title,html,setLabel)=>{const el=document.createElement('div');el.className=base.className.replace('set-base-hidden','')+' set-page';el.style.cssText=base.style.cssText;el.innerHTML=(header?.outerHTML||'')+`<h3 class="set-title">${title}</h3>`+html;el.querySelectorAll('[id]').forEach(n=>n.removeAttribute('id'));el.querySelectorAll('.paperhead [contenteditable]').forEach(n=>n.dataset.headerRole=n.tagName==='H2'?'institution':n.tagName==='H3'?'exam':n.classList.contains('paper-meta-row')?'meta':n===el.querySelector('.paper-inst')?'instructions':'extra');if(setLabel){const tag=document.createElement("div");tag.className="paper-set-number";tag.textContent="Set: "+setLabel;el.querySelector(".paperhead")?.prepend(tag);}extra.append(el);};const block=qs=>`<div class="paperbody" style="${esc(body?.style.cssText||'')}">${qs.map((q,i)=>{const idx=q._sourceIndex??S.paperQuestions.indexOf(q);let html=buildQuestionBlockHtml(q,i,serial,layout);return html.replace(/(toggleQuestionLock|toggleManualBreak|translateSinglePaperQ|replacePaperQ|removePaperQ|syncEditedQText|syncEditedSubQText)\(\d+/g,(_,fn)=>fn+'('+idx).replace(/syncEditedOptText\(\d+, (\d+)/g,(_,j)=>'syncEditedOptText('+idx+', '+(q._optionOrder?.[Number(j)]??j)).replace('draggable="true"','draggable="false"');}).join('')}</div>`;generated.forEach(s=>page('MCQ Set '+s.label,block(s.questions),s.label));const cq=S.paperQuestions.filter(q=>q.type!=='MCQ');if(cq.length)page('CQ — Common',block(cq));if(S.showAnswerSheet)page('Answer Keys',generated.map(s=>`<section class="key-group"><h4>Set ${s.label}</h4><table class="set-key">${Array.from({length:Math.ceil(s.questions.length/10)},(_,r)=>'<tr>'+Array.from({length:10},(_,i)=>{const q=s.questions[r*10+i];return q?`<td>${formatSerialNum(r*10+i+1,serial)}. ${getOptLabel(q.options.findIndex(o=>o.correct),serial)}</td>`:'<td></td>';}).join('')+'</tr>').join('')}</table></section>`).join(''));$('horizontalAnswerSheet').classList.add('hidden');renderMath(extra);}
$('printSets').onclick=buildSets;const original=renderPaper;renderPaper=function(){original();draw();const dim=sizes[$('paperSize').value]||sizes.A4;const landscape=$('paperOrientation').value==='landscape';document.documentElement.style.setProperty('--qbp-width',dim[landscape?1:0]);document.documentElement.style.setProperty('--qbp-height',dim[landscape?0:1]);};
$('mcqSetCount').onchange=()=>{generated=[];signature='';renderPaper();};
// Export a clean question paper and always include a separate consolidated key.
function exportPages(explain=false){
  const old=S.showAnswerSheet;const headerEdits=[...$('paperPreview').querySelectorAll('.paperhead [id]')].map(n=>[n.id,n.innerHTML]);try{S.showAnswerSheet=true;renderPaper();for(const [id,html] of headerEdits){const n=$(id);if(n)n.innerHTML=html;}for(const page of extra.children){const head=page.querySelector('.paperhead');if(head){const tag=head.querySelector('.paper-set-number');head.innerHTML=$('paperPreview').querySelector('.paperhead').innerHTML;if(tag)head.prepend(tag);head.querySelectorAll('[id]').forEach(n=>n.removeAttribute('id'));}}
  let pages=generated.length?[...extra.children]:[$('paperPreview'),...(S.paperQuestions.some(q=>q.type==='MCQ')?[$('horizontalAnswerSheet')]:[])];
  const choice=window.paperExportChoice;
  if(choice){
    pages=pages.filter(p=>{
      const label=p.querySelector(".paper-set-number")?.textContent;
      if(choice.set && label && label!=="Set: "+choice.set)return false;
      if(!choice.key && (p.id==="horizontalAnswerSheet" || p.querySelector(".key-group")))return false;
      return true;
    });
    explain=choice.explain;
  }
  return pages.map((p,i)=>{const c=p.cloneNode(true);
    if(choice?.set)c.querySelectorAll(".key-group").forEach(g=>{if(g.querySelector("h4")?.textContent!=="Set "+choice.set)g.remove();});
c.classList.remove('show-answer-sheet','hidden','set-base-hidden');c.querySelectorAll('.qtools,.katex-mathml'+(explain?'':',.paper-explanation')).forEach(x=>x.remove());c.querySelectorAll('[contenteditable]').forEach(x=>x.removeAttribute('contenteditable'));c.querySelectorAll('.is-correct-opt').forEach(x=>{if(explain)x.append(' ✓');x.classList.remove('is-correct-opt');});c.style.setProperty('font-family',$('paperFont').value);return c;});
  }finally{S.showAnswerSheet=old;renderPaper();for(const [id,html] of headerEdits){const n=$(id);if(n)n.innerHTML=html;}}}
function exportCss(){const d=sizes[$('paperSize').value]||sizes.A4;const dim=$('paperOrientation').value==='landscape'?d.slice().reverse():d;return `@page Section1{size:${dim.join(' ')};margin:12mm} @page{size:${dim.join(' ')};margin:12mm} body{font-family:${$('paperFont').value};font-size:${Number($('paperFontSize').value)||12}pt;color:#111} .export-page{page-break-before:always;break-before:page}.export-page:first-child{page-break-before:auto;break-before:auto}.paperhead,.set-title{text-align:center}.paperhead{border-bottom:1px solid #000;padding-bottom:8px;margin-bottom:10px}.paperhead h2{font-size:16pt;margin:0}.paperhead h3{font-size:12.5pt;margin:2px}.paper-meta-row{display:flex;justify-content:space-between;gap:8px;font-size:10.5pt}.paper-inst{font-style:italic;font-size:10pt}.paper-set-number{text-align:right;font-weight:bold}.qblock{page-break-inside:avoid;break-inside:avoid;margin-bottom:8px}.opts{display:grid;grid-template-columns:1fr 1fr;margin-left:12px;gap:2px 10px}.opts.stacked{grid-template-columns:1fr}.subqs{margin-left:12px}.sectionhead{text-align:center;font-weight:bold;border-block:1px solid #000;column-span:all}.set-key,.answer-key-table{width:100%;border-collapse:collapse;table-layout:fixed}.set-key td,.answer-key-table td{border:1px solid #555;text-align:center;padding:3px 1px;font-size:10pt;width:10%}.key-group{break-inside:avoid;page-break-inside:avoid;margin:8px 0}.key-group h4{margin:4px 0}.hide-mcq-marks .mcq-mark-tag,.hide-cq-marks .cq-mark-tag{display:none}.page-break-marker{font-size:0;break-before:page}.qtitle{color:${document.documentElement.style.getPropertyValue('--question-ink')||'#111111'}}.opts{color:${document.documentElement.style.getPropertyValue('--option-ink')||'#111111'}}.qtitle>span:not(.q-serial-num){font-weight:${$('toggleQuestionBold').checked?700:400}}.q-serial-num{font-weight:${$('toggleSerialBold').checked?700:400}}`}
function exportHtml(word=false,explain=false){const pages=exportPages(explain);return pages.map(c=>{if(word){c.querySelectorAll('.opts').forEach(o=>{const cells=[...o.children];const t=document.createElement('table');t.style.cssText='width:100%;border-collapse:collapse;color:'+(document.documentElement.style.getPropertyValue('--option-ink')||'#111111');const n=o.classList.contains('stacked')?1:2;for(let i=0;i<cells.length;i+=n){const r=t.insertRow();for(let j=0;j<n&&i+j<cells.length;j++){const td=r.insertCell();td.style.width=100/n+'%';td.innerHTML=cells[i+j].innerHTML;}}o.replaceWith(t);});c.querySelectorAll('.paperbody').forEach(b=>{const n=Number(b.style.columnCount)||1;if(n>1){const children=[...b.children];if(children.some(x=>!x.classList.contains('qblock')))return;const t=document.createElement('table');t.style.cssText='width:100%;table-layout:fixed;border-collapse:collapse';const r=t.insertRow();const per=Math.ceil(children.length/n);for(let i=0;i<n;i++){const td=r.insertCell();td.style.cssText='vertical-align:top;width:'+100/n+'%;padding:0 5pt;'+(i?'border-left:'+b.style.columnRule:'');children.slice(i*per,(i+1)*per).forEach(x=>td.append(x));}b.style.columnCount='1';b.append(t);}});}return `<div class="export-page ${c.className}" style="font-family:${esc($('paperFont').value)}">${c.innerHTML}</div>`;}).join('');}
const print=(explain=false)=>{if(!S.paperQuestions.length)return msg('আগে প্রশ্নপত্র তৈরি করুন।');document.getElementById('qbpPrintFrame')?.remove();const frame=document.createElement('iframe');frame.id='qbpPrintFrame';frame.style.cssText='position:fixed;width:0;height:0;border:0;right:0;bottom:0';document.body.append(frame);const w=frame.contentWindow;w.document.open();w.document.write(`<html><head><meta charset="utf-8"><link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/katex@0.16.11/dist/katex.min.css"><style>${exportCss()} .paper-explanation{border:1px solid #aaa;padding:4px;font-size:.85em;white-space:pre-wrap}.paper-logo{max-height:65px;max-width:100%}img{max-width:100%}.paperbody{column-gap:18px}.paperhead{break-after:avoid}.page-break-marker{break-before:page}</style></head><body>${exportHtml(false,explain)}</body></html>`);w.document.close();const ready=async()=>{await w.document.fonts.ready;await Promise.all([...w.document.images].map(i=>i.decode?.().catch(()=>{})||Promise.resolve()));w.focus();w.addEventListener('afterprint',()=>frame.remove(),{once:true});w.print();};if(w.document.readyState==='complete')ready();else w.addEventListener('load',ready,{once:true});};$('printPaper').onclick=()=>print(false);$('downloadPdfBtn').onclick=()=>print(false);$('printExplanation').onclick=()=>print(true);
$('downloadDocxBtn').onclick=async()=>{if(!S.paperQuestions.length)return msg('আগে প্রশ্নপত্র তৈরি করুন।');try{const pages=exportPages(S.showAnswerSheet);await QbpDocx.save(pages,{font:$('paperFont').value,size:Number($('paperFontSize').value)||12,dimensions:(()=>{const d=sizes[$('paperSize').value]||sizes.A4;return $('paperOrientation').value==='landscape'?d.slice().reverse():d;})(),questionColor:document.documentElement.style.getPropertyValue('--question-ink'),optionColor:document.documentElement.style.getPropertyValue('--option-ink'),questionBold:$('toggleQuestionBold').checked,serialBold:$('toggleSerialBold').checked});}catch(e){msg('Word export: '+e.message);}};


})();



// v5.1 preview appearance controls
(()=>{const bar=document.querySelector('.paper-format-bar');if(!bar)return;const label=document.createElement('label');label.textContent='প্রশ্নের রং ';const color=document.createElement('input');color.type='color';color.value='#111111';label.append(color);bar.append(label);color.oninput=()=>document.documentElement.style.setProperty('--question-ink',color.value);})();

// v5.1.1: edit the shared paper, not the database; refresh other sets after focus leaves.
(()=>{const root=$('printPagesWrapper');let dirty=false;root.addEventListener('focusin',e=>{if(e.target.matches('.qblock [data-raw]')&&e.target.querySelector('.katex'))e.target.textContent=e.target.dataset.raw;});root.addEventListener('input',e=>{if(e.target.closest('.qblock [contenteditable]'))dirty=true;});root.addEventListener('focusout',e=>{if(!dirty||!e.target.closest('.qblock [contenteditable]'))return;dirty=false;const target=e.target;target.dataset.raw=target.innerText.trim();const handler=target.getAttribute('onblur');if(!handler)return; // existing blur handler commits the edit
queueMicrotask(()=>{for(const page of root.querySelectorAll('.set-page'))for(const field of page.querySelectorAll('[onblur]')){if(field===target||field.getAttribute('onblur')!==handler)continue;field.textContent=target.innerText.trim();field.dataset.raw=field.textContent;renderMath(field);}renderMath(target);});});
const rules=$('chapterRules')?.closest('.setup-step');if(rules){const filters=document.createElement('div');filters.className='setup-filter-pair';filters.append($('pSource').closest('.formgroup'),$('pBoard').closest('.formgroup'));rules.querySelector('h3').after(filters);}const sets=$('mcqSetCount')?.closest('.setup-step');if(sets)sets.classList.add('setup-set-pair');

})();

// v5.1.2 appearance preferences
(()=>{const bar=document.querySelector('.paper-format-bar');const l=document.createElement('label');l.textContent='অপশনের রং ';const c=document.createElement('input');c.type='color';c.value='#111111';l.append(c);bar.append(l);c.oninput=()=>document.documentElement.style.setProperty('--option-ink',c.value);$('toggleQuestionBold').onchange=()=>document.documentElement.classList.toggle('question-bold',$('toggleQuestionBold').checked);const apply=mode=>{document.documentElement.classList.toggle('dashboard-modern',mode==='modern');storage.setItem('qbp_dashboard_mode',mode);$('modernDashboard').classList.toggle('primary',mode==='modern');$('classicDashboard').classList.toggle('primary',mode==='classic');};$('modernDashboard').onclick=()=>apply('modern');$('classicDashboard').onclick=()=>apply('classic');apply(storage.getItem('qbp_dashboard_mode')||'modern');})();

// v5.1.3 dashboard instant search, using already loaded data.
(()=>{const input=$('homeSearch'), results=$('homeSearchResults');let limit=30,token=0,indexed=null,worker=null;
try { const url=URL.createObjectURL(new Blob(["let index=[];\nfunction words(value){return String(value??'').normalize('NFC').toLowerCase();}\nself.onmessage=({data})=>{\n  if(data.rows){\n    const maps=data.academics.map(rows=>new Map(rows.map(r=>[String(r.id),r.name])));\n    index=[];\n    data.rows.forEach((q,i)=>{\n      if(q.active===false)return;\n      const fields=[q.text,q.board,q.year,...[q.classId,q.subjectId,q.chapterId,q.topicId].map((id,j)=>maps[j].get(String(id))),...(q.options||[]).map(o=>o.text),...(q.subQuestions||[]).map(o=>o.text)];\n      index.push([i,words(fields.join(' '))]);\n    });\n  } else {\n    const term=words(data.term),indices=[];let total=0;\n    for(const [i,text] of index)if(text.includes(term)){total++;if(indices.length<data.limit)indices.push(i);}\n    self.postMessage({indices,total,token:data.token});\n  }\n};\n"], {type:"text/javascript"})); try { worker=new Worker(url); } finally { URL.revokeObjectURL(url); } } catch {}
function drawSearch(){
  const term=input.value.trim().normalize('NFC').toLowerCase();
  token++;results.replaceChildren();if(!term)return;
  if(worker){
    if(indexed!==S.questions){worker.postMessage({rows:S.questions,academics:[S.classes,S.subjects,S.chapters,S.topics]});indexed=S.questions;}
    worker.postMessage({term,limit,token});return;
  }
  const rows=S.questions.filter(q=>q.active!==false&&[q.text,q.board,q.year,clsName(q.classId),subjName(q.subjectId),chapName(q.chapterId),S.topics.find(t=>String(t.id)===String(q.topicId))?.name,...(q.options||[]).map(o=>o.text),...(q.subQuestions||[]).map(o=>o.text)].join(' ').normalize('NFC').toLowerCase().includes(term));show(rows,rows.length);
}
if(worker){worker.onmessage=({data})=>{if(data.token===token)show(data.indices.map(i=>S.questions[i]),data.total);};
worker.onerror=()=>{worker.terminate();worker=null;drawSearch();};}
function show(rows,total){results.replaceChildren();const count=document.createElement('p');count.textContent=total+' টি প্রশ্ন পাওয়া গেছে';results.append(count);for(const q of rows.slice(0,limit)){const card=document.createElement('article');card.className='q-card';card.innerHTML=`<div class="qc-meta">${qbpTags(q)}</div><div class="q-stem-text">${esc(q.text).replace(/\n/g,'<br>')}</div>${renderOptionsBlockHtml(q)}`;const actions=document.createElement('div');actions.className='qc-actions';for(const [label,fn] of [['প্রশ্ন দেখুন',()=>openViewQ(q.id)],['+ প্রশ্নপত্র',()=>addSingleToPaper(q.id)]]){const b=document.createElement('button');b.type='button';b.textContent=label;b.onclick=fn;actions.append(b);}card.append(actions);results.append(card);}if(total>limit){const b=document.createElement('button');b.textContent='আরও দেখুন';b.onclick=()=>{limit+=30;drawSearch();};results.append(b);}renderMath(results);}let searchTimer;input.oninput=()=>{limit=30;clearTimeout(searchTimer);searchTimer=setTimeout(drawSearch,150);};const old=renderAll;renderAll=function(){old();drawSearch();};})();

function qbpTags(q,sourceOnly=false){const tags=sourceOnly?[q.sourceType,q.board,q.year]:[q.type,clsName(q.classId),subjName(q.subjectId),chapName(q.chapterId),S.topics.find(t=>String(t.id)===String(q.topicId))?.name,q.sourceType,q.board,q.year,q.difficulty];return `<div class="qbp-tags">${tags.filter(Boolean).map((v,i)=>`<span class="tag-${i%4}">${esc(v)}</span>`).join('')}</div>`;}
// v5.1.4 public developer portfolio; writes require the existing server admin token.
(()=>{const fields={name:'Name',role:'Professional title',photo:'Photo HTTPS URL',address:'Public address',about:'About me',education:'Education (one entry per line)',experience:'Experience (one entry per line)',skills:'Skills (one per line)',projects:'Projects (one per line)',achievements:'Achievements',certifications:'Certifications',email:'Public email',phone:'Public phone',facebook:'Facebook URL',github:'GitHub URL',linkedin:'LinkedIn URL',website:'Website URL',youtube:'YouTube URL'};let profile={};const form=$('devForm'),root=$('devProfile');$('devFields').innerHTML=Object.entries(fields).map(([k,v])=>`<label>${v}${['about','education','experience','skills','projects','achievements','certifications'].includes(k)?`<textarea name="${k}" rows="3"></textarea>`:`<input name="${k}">`}</label>`).join('')+'<label><input type="checkbox" name="animation" checked> Animation</label><label><input type="checkbox" name="contact"> Publish phone, email and address</label>';const safe=v=>{try{const u=new URL(v);return u.protocol==='https:'?u.href:'';}catch{return '';}};const fill=()=>{for(const k of Object.keys(fields))form.elements[k].value=profile[k]||'';form.elements.animation.checked=profile.animation!==false;form.elements.contact.checked=!!profile.contact;};const read=()=>({...Object.fromEntries(Object.keys(fields).map(k=>[k,form.elements[k].value.trim()])),animation:form.elements.animation.checked,contact:form.elements.contact.checked});function draw(v){root.classList.toggle('dev-motion',v.animation!==false);root.innerHTML=`<button type="button" id="devBack">← Dashboard</button><div class="dev-hero">${safe(v.photo)?`<img class="dev-avatar" src="${esc(safe(v.photo))}" alt="Developer">`:''}<div><small>DEVELOPER / PORTFOLIO</small><h1>${esc(v.name||'Developer profile')}</h1><p>${esc(v.role||'')}</p></div></div><div class="dev-circuit"></div><div class="dev-grid">${['about','education','experience','skills','projects','achievements','certifications'].filter(k=>v[k]).map(k=>`<section><h3>${esc(fields[k].split(' (')[0])}</h3>${v[k].split('\n').filter(Boolean).map(t=>`<p>${esc(t)}</p>`).join('')}</section>`).join('')}</div><div class="dev-contact">${v.contact?['address','email','phone'].filter(k=>v[k]).map(k=>`<p>${esc(v[k])}</p>`).join(''):''}${['facebook','github','linkedin','website','youtube'].filter(k=>safe(v[k])).map(k=>`<a href="${esc(safe(v[k]))}" target="_blank" rel="noopener noreferrer">${k}</a>`).join(' ')}</div>`;$('devBack').onclick=()=>nav('dashboard');}async function load(){try{const r=await api('getDeveloperCV');profile=r.profile||{};fill();draw(profile);}catch(e){$('devStatus').textContent='CV load failed — check deployed backend: '+e.message;draw(profile);}}form.onsubmit=async e=>{e.preventDefault();if(!S.isAdmin)return msg('Admin login required');const v=read();if(!v.contact){v.email='';v.phone='';v.address='';}try{await api('saveDeveloperCV',{profile:v});profile=v;fill();draw(v);$('devStatus').textContent='Saved for all users';}catch(e){$('devStatus').textContent=e.message;}};$('devPreview').onclick=()=>{if(S.isAdmin){draw(read());nav('developer');}};$('devReset').onclick=()=>{if(S.isAdmin)fill();};draw(profile);load();})();

(()=>{const paths=['M4 5h5v14H4z M10 5h5v14h-5z M16 7l4-1 3 13-4 1z','M5 3h10l4 4v14H5z M9 12h6 M9 16h6','M12 6v6l4 2 M12 3a9 9 0 1 0 0 18 9 9 0 0 0 0-18','M8 3h8v7a4 4 0 0 1-8 0z M8 5H4v3a4 4 0 0 0 4 4 M16 5h4v3a4 4 0 0 1-4 4 M12 14v6 M8 21h8'];document.querySelectorAll('#view-dashboard .feat-icon').forEach((el,i)=>{el.innerHTML='<span class="classic-icon">'+el.innerHTML+'</span><svg class="modern-icon" viewBox="0 0 24 24" width="26" height="26" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="'+paths[i%4]+'"/></svg>';});})();

/* v5.1.5 — presentation layer, existing API and permission checks retained. */
function proCard(x){const id=esc(JSON.stringify(String(x.id))), action=(label,fn)=>`<button type="button" class="actionbtn" title="${label}" aria-label="${label}" onclick="${fn}(${id})">${label}</button>`;const topic=S.topics.find(t=>String(t.id)===String(x.topicId))?.name||'';return `<article class="q-card pro-card ${S.selectedIds.has(String(x.id))?'picked-card':''} ${x.type==='CQ'?'pro-cq':''}"><div class="qc-top"><label><input type="checkbox" class="row-chk" value="${esc(x.id)}" ${S.selectedIds.has(String(x.id))?'checked':''}> ${esc(x.type)}</label><span>${esc(x.marks||1)} Mark · ${esc(x.difficulty||'Medium')}</span>${S.isAdmin?action(x.favourite?'★':'☆','toggleFav'):''}</div><div class="qc-body"><div class="q-stem-text">${esc(x.text).replace(/\n/g,'<br>')}</div>${x.imageUrl&&x.type!=='CQ'?`<img class="pro-image" src="${esc(x.imageUrl)}" alt="Question image">`:''}${renderOptionsBlockHtml(x)}</div><div class="qc-meta"><div>${esc(clsName(x.classId))} · ${esc(subjName(x.subjectId))}</div><details class="pro-source"><summary>${(x.occurrences||[x]).map(o=>esc(o.board||x.sourceType||'Source')+' · '+esc(o.year||'—')).join('<br>')}</summary><div>${esc(x.sourceType||'')}</div><div>${esc(chapName(x.chapterId))}</div><div>${esc(topic)}</div></details></div><div class="qc-actions">${action('+ Paper','addSingleToPaper')}${action('View','openViewQ')}${S.isAdmin?action('Edit','editQ')+`<details class="pro-more"><summary aria-label="More actions">⋮</summary>${action('Copy','dupQ')}${action('Delete','delQ')}</details>`:''}</div></article>`;}
(()=>{const bank=$('view-bank'), grid=bank.querySelector('.filters-grid'), make=(tag,text,cls)=>{const e=document.createElement(tag);e.textContent=text||'';if(cls)e.className=cls;return e;}, btn=(text,fn)=>{const e=make('button',text,'ghost');e.type='button';e.onclick=fn;return e;};const advanced=make('details','','pro-advanced');advanced.append(make('summary','Advanced filters'));const ag=make('div','','pro-filter-grid');advanced.append(ag);for(const id of ['fType','fSource','fBoard','fYear','fDifficulty','fLanguage','fFavOnly']){const e=$(id);ag.append(id==='fFavOnly'?e.closest('label'):e);}grid.after(advanced);const chips=make('div','','pro-chips');advanced.after(chips);const controls=make('div','','pro-bank-controls');chips.after(controls);const density=make('select');for(const v of ['Compact','Comfortable','Detailed'])density.add(new Option(v,v.toLowerCase()));density.value=storage.getItem('qbp_density')||'comfortable';const applyDensity=()=>{bank.dataset.density=density.value;storage.setItem('qbp_density',density.value);for(const d of bank.querySelectorAll('.pro-source'))d.open=density.value==='detailed';};density.onchange=applyDensity;applyDensity();const answer=make('label','Show answers');const ac=make('input');ac.type='checkbox';ac.checked=true;answer.prepend(ac);ac.onchange=()=>bank.classList.toggle('pro-hide-answers',!ac.checked);controls.append(density,answer,btn('Select all',()=>{$('selectAllRows').checked=true;$('selectAllRows').dispatchEvent(new Event('change'));}));$('bulkActionBar').append(btn('Clear selection',()=>{S.selectedIds.clear();$('selectAllRows').checked=false;renderBank();}));const ids=['search','fClass','fSubject','fChapter','fTopic','fType','fSource','fBoard','fYear','fDifficulty','fLanguage','fFavOnly'];const old=renderBank;renderBank=function(){old();for(const c of bank.querySelectorAll('.pro-card')){if([...c.querySelectorAll('.opt-txt')].some(n=>n.textContent.length>35))c.classList.add('pro-long-options');if(bank.dataset.density==='detailed')c.querySelector('.pro-source').open=true;}chips.replaceChildren();for(const id of ids){const e=$(id);if(id==='fFavOnly'?!e.checked:!e.value)continue;const label=id==='fFavOnly'?'Favourite':e.selectedOptions?.[0]?.text||e.value;chips.append(btn(label+' ×',()=>{if(id==='fFavOnly')e.checked=false;else e.value='';renderFilters();renderBank();}));}if(chips.children.length)chips.append(btn('Clear all',()=>$('resetFiltersBtn').click()));$('questionCount').textContent=filteredQuestions().length+' questions found';};$('search').placeholder='Search questions, options, topics…';$('resetFiltersBtn').textContent='Reset filters';$('viewCardBtn').textContent='▦ Card';$('viewTableBtn').textContent='☷ Table';$('exportBtn').textContent='Excel';$('goPaperFromBankBtn').textContent='Create Paper';const home=$('view-dashboard');const hero=home.querySelector('.landing-hero');hero.querySelector('h1').textContent='Question Bank Pro';hero.querySelector('p').textContent='Find questions. Create papers. Practice smarter.';hero.querySelector('.slogan-pill').textContent='FREE QUESTION BANK';const titles=['Question Bank','Paper Studio','Model Test','Leaderboard'], descriptions=['Browse and filter questions','Build your question paper','Practice and review answers','Track top scores'];home.querySelectorAll('.feat-card').forEach((c,i)=>{c.querySelector('h3').textContent=titles[i];c.querySelector('p').textContent=descriptions[i];});$('homeSearch').placeholder='Search questions, chapters, topics…';home.querySelector('.home-search-panel label').textContent='Search questions';const entry=$('view-entry');const labels=['MCQ','Multi-statement','Creative (CQ)','Short (SQ)','Broad Question','Image Question'];entry.querySelectorAll('[data-open-entry]').forEach((e,i)=>{e.textContent=['☷','≡','▤','≡','▧','▣'][i]+'  '+labels[i];});entry.querySelectorAll('.cardhead h2').forEach((e,i)=>{if(i<2)e.textContent=['Single Question Entry','Bulk Excel Upload'][i];});entry.querySelectorAll('.cardhead p').forEach(e=>e.classList.add('pro-entry-description'));entry.querySelectorAll('.tpl-card').forEach((c,i)=>{c.querySelector('h3').textContent=labels[i];const p=c.querySelector('p'),d=make('details','','pro-guide');d.append(make('summary','ⓘ Column guide'),p);c.querySelector('.tpl-btns').before(d);c.querySelector('[data-ul-tpl]').textContent='Upload';});})();

/* Paper Studio: move existing controls, retaining their handlers and IDs. */
(()=>{const bar=document.querySelector('.paper-format-bar'), legacy=document.querySelector('.toolbar-pro'), root=$('printPagesWrapper');const make=(tag,text,cls)=>{const e=document.createElement(tag);e.textContent=text||'';if(cls)e.className=cls;return e;};const button=(text,fn)=>{const b=make('button',text,'ghost');b.type='button';b.onclick=fn;return b;};const studio=make('div','','pro-studio'), tabs=make('div','','pro-tabs'), panels=make('div','','pro-panels'), quick=make('div','','pro-quick');studio.append(tabs,panels,quick);bar.before(studio);const names=['Home','Question','Layout','Insert','View','Export'], map={};for(const name of names){const panel=make('div','','pro-ribbon');panel.hidden=name!=='Home';map[name]=panel;panels.append(panel);const b=button(name,()=>{for(const n of names)map[n].hidden=n!==name;for(const t of tabs.children)t.classList.toggle('active',t===b);});b.classList.toggle('active',name==='Home');tabs.append(b);}const move=(name,ids)=>ids.forEach(id=>{const e=$(id);if(e)map[name].append(e.type==='checkbox'?e.closest('label'):e);});move('Home',['paperFont','paperFontSize','paperAlign']);for(const b of [...bar.querySelectorAll('button')].filter(b=>!b.id))map.Home.append(b);move('Question',['toggleQuestionBold','toggleSerialBold','toggleCqMarks','toggleMcqMarks','toggleAnswerSheetBtn','optLayoutMode','optSerialStyle']);for(const l of [...bar.querySelectorAll('label')])map.Question.append(l);move('Layout',['paperColumns','paperSize','paperOrientation','colLineStyle','colLineWidth']);move('Export',['downloadDocxBtn','downloadPdfBtn','printPaper','printExplanation']);bar.hidden=true;legacy.hidden=true;const rename={toggleQuestionBold:'Question Bold',toggleSerialBold:'Serial Bold',toggleCqMarks:'CQ Marks',toggleMcqMarks:'MCQ Marks'};for(const [id,label] of Object.entries(rename)){const e=$(id),l=e.closest('label');l.replaceChildren(e,document.createTextNode(' '+label));} $('toggleAnswerSheetBtn').textContent='Answer Mode';for(const [id,t] of Object.entries({downloadDocxBtn:'DOCX',downloadPdfBtn:'PDF',printPaper:'Print',printExplanation:'Print with Explanation'}))$(id).textContent=t;let range=null;document.addEventListener('selectionchange',()=>{const s=getSelection();if(s.rangeCount&&root.contains(s.anchorNode)&&root.contains(s.focusNode))range=s.getRangeAt(0).cloneRange();});studio.addEventListener('mousedown',e=>{if(e.target.closest('button'))e.preventDefault();});function command(cmd,val){if(!range||!root.contains(range.commonAncestorContainer))return msg('Select text in the paper first.');const s=getSelection();s.removeAllRanges();s.addRange(range);document.execCommand(cmd,false,val??null);}window.formatSelectionText=command;for(const [t,c] of [['U','underline'],['X²','superscript'],['X₂','subscript'],['Clear style','removeFormat']])map.Home.append(button(t,()=>command(c)));const oldFontUpload=legacy.querySelector('input[type=file]');if(oldFontUpload)oldFontUpload.hidden=true;const fontFile=make('input');fontFile.type='file';fontFile.accept='.ttf,.otf,.woff,.woff2';fontFile.hidden=true;studio.append(fontFile);map.Home.append(button('Upload font',()=>fontFile.click()));fontFile.onchange=async()=>{try{const f=fontFile.files[0];if(!f)return;const name='QBP Custom '+Date.now();const face=new FontFace(name,await f.arrayBuffer());await face.load();document.fonts.add(face);$('paperFont').add(new Option(f.name,`'${name}', serif`));$('paperFont').value=`'${name}', serif`;$('paperFont').dispatchEvent(new Event('change'));}catch(e){msg(e.message);}};const color=make('input');color.type='color';color.title='Selected text color';color.onchange=()=>command('foreColor',color.value);map.Home.append(color);map.Insert.append(button('Page Break',()=>$('insertPageBreakBtn')?.click()));for(const [label,cmd,val] of [['Text','insertText',''],['Equation','insertText','$x^2$'],['Formula','insertText','$H_2O$']])map.Insert.append(button(label,()=>{const v=prompt(label,val);if(v!==null)command(cmd,v);}));map.Insert.append(button('Image',()=>{const v=prompt('HTTPS image URL');if(v&&/^https:\/\//i.test(v))command('insertImage',v);}),button('Table',()=>command('insertHTML','<table border="1"><tr><td>Cell</td><td>Cell</td></tr><tr><td>Cell</td><td>Cell</td></tr></table>')));const zoom=make('input');zoom.type='range';zoom.min=50;zoom.max=150;zoom.value=100;const status=make('span','100%');zoom.oninput=()=>{root.style.zoom=zoom.value/100;status.textContent=zoom.value+'%';};map.View.append(zoom,status,button('Fit / Reset zoom',()=>{zoom.value=100;zoom.oninput();}),button('Full screen',()=>{const e=studio.closest('.preview-full-card');if(document.fullscreenElement)document.exitFullscreen();else e.requestFullscreen?.();}));quick.append(button('Undo',()=>command('undo')),button('Redo',()=>command('redo')),button('Find & Replace',()=>{const from=prompt('Find text');if(!from)return;const to=prompt('Replace with','');if(to===null)return;S.paperQuestions=JSON.parse(JSON.stringify(S.paperQuestions));for(const q of S.paperQuestions){q.text=String(q.text||'').split(from).join(to);for(const o of q.options||[])o.text=String(o.text||'').split(from).join(to);for(const o of q.subQuestions||[])o.text=String(o.text||'').split(from).join(to);}renderPaper();}),button('Collapse',()=>{panels.hidden=!panels.hidden;}),button('Print',()=>$('printPaper').click()),button('DOCX',()=>$('downloadDocxBtn').click()));quick.append($('clearPaperBtn'));$('clearPaperBtn').textContent='Clear paper';const ids=['paperFont','paperFontSize','paperAlign','paperColumns','paperSize','paperOrientation','optLayoutMode','optSerialStyle','colLineStyle','colLineWidth'];const save=()=>storage.setItem('qbp_studio_preset',JSON.stringify(Object.fromEntries(ids.map(id=>[id,$(id).value]))));map.Home.append(button('Save preset',save),button('Load preset',()=>{try{const v=JSON.parse(storage.getItem('qbp_studio_preset')||'{}');for(const id of ids)if(v[id]!=null&&($(id).tagName!=='SELECT'||[...$(id).options].some(o=>o.value===v[id])))$(id).value=v[id];renderPaper();}catch(e){msg(e.message);}}));})();

/* v5.1.6: responsive UI; move existing nodes rather than clone handlers. */
(()=>{
 const make=(tag,cls='',text='')=>{const e=document.createElement(tag);e.className=cls;e.textContent=text;return e;};
 const button=(text,fn)=>{const b=make('button','ghost',text);b.type='button';b.onclick=fn;return b;};
 const translations=[];const tr=(e,bn,en,prop='textContent')=>{if(e)translations.push([e,bn,en,prop]);};
 const apply=()=>{document.documentElement.lang=S.lang;for(const [e,bn,en,p] of translations)e[p]=S.lang==='bn'?bn:en;document.querySelectorAll('[data-en][data-bn]').forEach(e=>e.textContent=e.dataset[S.lang]);$('lang').textContent=S.lang==='bn'?'English':'বাংলা';};
 const bank=$('view-bank'), grid=bank.querySelector('.filters-grid'), advanced=bank.querySelector('.pro-advanced'), controls=bank.querySelector('.pro-bank-controls'), chips=bank.querySelector('.pro-chips');
 const filterActions=make('div','v516-filter-actions');grid.after(filterActions);filterActions.append(advanced,$('resetFiltersBtn'),$('fSort'));tr(advanced.querySelector('summary'),'Advanced Filters','Advanced Filters');tr($('resetFiltersBtn'),'Reset','Reset');tr($('search'),'প্রশ্ন, Option, টপিক খুঁজুন…','Search questions, options, topics…','placeholder');tr($('goPaperFromBankBtn'),'প্রশ্নপত্র তৈরি','Create Paper');tr(bank.querySelector('h2'),'স্মার্ট প্রশ্ন ব্যাংক','Smart Question Bank');
 const answerLabel=controls.querySelector('label');const answerText=make('span');answerLabel.replaceChildren(answerLabel.querySelector('input'),answerText);tr(answerText,'উত্তর দেখুন','Show Answers');tr(controls.querySelector('button'),'সব নির্বাচন','Select all');
 const oldRender=renderBank;renderBank=function(){oldRender();$('questionCount').textContent=filteredQuestions().length+(S.lang==='bn'?'টি প্রশ্ন পাওয়া গেছে':' questions found');chips.hidden=!chips.children.length;for(const row of $('questionRows').rows){const c=row.querySelector('.row-chk');if(c)row.classList.toggle('v516-selected',c.checked);}const term=$('search').value.trim();if(term.length>1){for(const el of bank.querySelectorAll('.q-stem-text,.opt-txt')){const walker=document.createTreeWalker(el,NodeFilter.SHOW_TEXT);const nodes=[];while(walker.nextNode())nodes.push(walker.currentNode);for(const n of nodes){if(n.parentElement.closest('mjx-container,.katex,mark'))continue;const at=n.data.toLocaleLowerCase().indexOf(term.toLocaleLowerCase());if(at<0)continue;const f=document.createDocumentFragment();f.append(n.data.slice(0,at));const m=make('mark','v516-match',n.data.slice(at,at+term.length));f.append(m,n.data.slice(at+term.length));n.replaceWith(f);}}}};
 bank.addEventListener('change',e=>{if(e.target.matches('.row-chk'))e.target.closest('tr')?.classList.toggle('v516-selected',e.target.checked);});
 const home=$('view-dashboard'),hero=home.querySelector('.landing-hero');tr(hero.querySelector('h1'),'প্রশ্ন তৈরি হোক আরও সহজ','Create question papers effortlessly');tr(hero.querySelector('p'),'প্রশ্ন বাছুন, সেট সাজান এবং প্রিন্টের জন্য প্রশ্নপত্র তৈরি করুন।','Choose questions, arrange sets and prepare your paper for print.');tr(hero.querySelector('.slogan-pill'),'Turbo Paper Studio','Turbo Paper Studio');tr(hero.querySelector('[data-goto=developer]'),'ডেভেলপার পরিচিতি','Developer Info');tr(hero.querySelector('[data-goto=paper]'),'প্রশ্নপত্র তৈরি করুন','Create Paper');
 const art=make('div','v516-hero-art');art.setAttribute('aria-hidden','true');art.innerHTML='<svg viewBox="0 0 160 130"><circle cx="80" cy="65" r="61" fill="#cce8d9"/><rect x="44" y="9" width="78" height="111" rx="9" fill="white" stroke="#8dbba5"/><path d="M58 27h49" stroke="#12634b" stroke-width="7" stroke-linecap="round"/><g fill="none" stroke="#21815d" stroke-width="3"><path d="M57 48l5 5 9-11M57 69l5 5 9-11M57 90l5 5 9-11"/></g><path d="M80 48h27M80 69h27M80 90h27" stroke="#a9cbb9" stroke-width="5" stroke-linecap="round"/></svg>';hero.append(art);
 const titles=['প্রশ্ন ব্যাংক','প্রশ্নপত্র তৈরি','মডেল টেস্ট','Leaderboard'],en=['Question Bank','Paper Studio','Model Test','Leaderboard'];home.querySelectorAll('.feat-card').forEach((c,i)=>{tr(c.querySelector('h3'),titles[i],en[i]);c.querySelector('p').hidden=true;c.tabIndex=0;c.setAttribute('role','button');c.addEventListener('keydown',e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();c.click();}});});tr(home.querySelector('.home-search-panel label'),'প্রশ্ন খুঁজুন','Search questions');tr($('homeSearch'),'প্রশ্ন, অধ্যায়, টপিক খুঁজুন…','Search questions, chapters, topics…','placeholder');
 const entry=$('view-entry'),types=['বহুনির্বাচনি (MCQ)','বহুপদী MCQ','সৃজনশীল (CQ)','সংক্ষিপ্ত (SQ)','রচনামূলক','চিত্রভিত্তিক'],typesEn=['MCQ','Multi-statement MCQ','Creative (CQ)','Short (SQ)','Broad Question','Image Question'];entry.querySelectorAll('[data-open-entry]').forEach((e,i)=>{tr(e,['☷','≡','▤','≡','▧','▣'][i]+' '+types[i],typesEn[i]);e.dataset.typeColor=i;});entry.querySelectorAll('.tpl-card').forEach((c,i)=>{tr(c.querySelector('h3'),types[i],typesEn[i]);c.dataset.typeColor=i;});entry.querySelectorAll('.cardhead h2').forEach((e,i)=>{if(i<2)tr(e,['একক প্রশ্ন যুক্ত করুন','Excel দিয়ে প্রশ্ন যুক্ত করুন'][i],['Single Question Entry','Bulk Excel Upload'][i]);});
 const studio=document.querySelector('.pro-studio'),quick=studio.querySelector('.pro-quick'),tabs=studio.querySelector('.pro-tabs'),panels=studio.querySelector('.pro-panels');const exports=make('div','v516-exports');for(const id of ['printPaper','printExplanation','downloadPdfBtn','downloadDocxBtn'])exports.append($(id));for(const b of [...quick.children])if(['Print','DOCX'].includes(b.textContent))b.remove();const exportTab=[...tabs.children].find(b=>b.textContent==='Export');exportTab?.remove();quick.append(exports);tr($('printExplanation'),'ব্যাখ্যাসহ Print','Explanation Print');tr($('downloadDocxBtn'),'Word','Word');for(const [id,bn,en] of [['toggleQuestionBold','প্রশ্ন Bold','Question Bold'],['toggleSerialBold','ক্রমিক Bold','Serial Bold']]){const l=$(id).closest('label'),t=make('span');l.replaceChildren($(id),t);tr(t,bn,en);}
 const auto=$('paperTab-auto'),config=auto.querySelector('.compact-config-bar'),preview=auto.querySelector('.preview-full-card');auto.classList.add('v516-generator');const top=make('div','v516-generator-top');
 auto.prepend(top);top.append(config.querySelector('.rowbetween'));const toggle=button('Paper Settings',()=>auto.classList.toggle('v516-settings-closed'));top.append(toggle);config.classList.add('v516-settings');const qsetup=$('pop-qsetup'),steps=[...qsetup.querySelectorAll('.setup-step')];const first=make('section','v516-step');const firstGrid=qsetup.querySelector('.formgrid4');first.append($('paperModeSelector'),$('paperModeHint'),firstGrid);qsetup.insertBefore(first,steps[0]);const stepTabs=make('div','v516-step-tabs');first.before(stepTabs);const all=[first,...steps];const choose=i=>{all.forEach((s,j)=>s.hidden=i!==j);[...stepTabs.children].forEach((b,j)=>b.classList.toggle('active',i===j));};['প্রশ্ন নির্বাচন','সংখ্যা ও বণ্টন','অধ্যায় ও উৎস','Set ও Shuffle'].forEach((t,i)=>stepTabs.append(button(t,()=>choose(i))));choose(0);$('generateBottomBtn').parentElement.hidden=false;const originalGenerate=$('generate').onclick;$('generate').onclick=function(e){const r=originalGenerate.call(this,e);if(S.paperQuestions.length&&$('selectionWarnings').classList.contains('hidden'))auto.classList.add('v516-settings-closed');return r;};for(const b of top.querySelectorAll('.config-pop-btn'))b.addEventListener('click',()=>auto.classList.remove('v516-settings-closed'));qsetup.classList.remove('hidden');
 const form=$('devForm'),cvCard=form.parentElement,cvHeader=make('div','v516-cv-header');cvCard.prepend(cvHeader);cvHeader.append(cvCard.querySelector('h2'));const edit=button('Edit CV',()=>{form.hidden=!form.hidden;edit.textContent=form.hidden?'Edit CV':'Close';});cvHeader.append(edit);form.hidden=true;const fields=$('devFields'),groups=[['name','role','photo','about'],['education','experience','achievements','certifications'],['skills','projects'],['email','phone','address','facebook','github','linkedin','website','youtube'],['animation','contact']];const cvTabs=make('div','v516-step-tabs');fields.before(cvTabs);const cvChoose=i=>{groups.forEach((g,j)=>g.forEach(k=>form.elements[k].closest('label').hidden=i!==j));[...cvTabs.children].forEach((b,j)=>b.classList.toggle('active',i===j));};['Profile','Education','Skills & Projects','Contact & Social','Display'].forEach((t,i)=>cvTabs.append(button(t,()=>cvChoose(i))));cvChoose(0);
 const headers=bank.querySelectorAll('thead th');['Question / Options','Type & Marks','Class • Subject • Chapter','Source & Year','Difficulty','Actions'].forEach((v,i)=>tr(headers[i+1],headers[i+1].textContent,v));const oldLang=$('lang').onclick;$('lang').onclick=function(e){oldLang.call(this,e);apply();renderBank();};apply();renderBank();
})();

/* v5.1.7: scoped management UI */
(()=>{
 const eq=(a,b)=>String(a)===String(b), bn=()=>S.lang==='bn', t=(a,b)=>bn()?a:b;
 const el=(tag,cls,txt)=>{const n=document.createElement(tag);n.className=cls||'';if(txt!=null)n.textContent=txt;return n;};
 const btn=(txt,fn,cls='ghost')=>{const b=el('button',cls,txt);b.type='button';b.onclick=fn;return b;};
 const run=async(fn)=>{if(!S.isAdmin)return msg('Admin login required');try{await fn();}catch(e){msg(e.message);}};
 const top=$('paperTab-auto').querySelector('.v516-generator-top');
 $('generate').textContent='প্রশ্নপত্র তৈরি করুন';$('generateBottomBtn').textContent='প্রশ্নপত্র তৈরি করুন';
 const sets=$('mcqSetCount').closest('.setup-step');if(sets){$('printSets').textContent='সেট প্রিভিউ';sets.append(btn('প্রশ্নপত্র তৈরি করুন',()=>$('generate').click(),'primary v517-generate'));}
 const keep=new Map();let scanned=false,busy=false;
 function groups(){const m=new Map();for(const q of S.questions){const k=normalizeDupKey(q);if(k){if(!m.has(k))m.set(k,[]);m.get(k).push(q);}}return [...m].filter(([k,v])=>v.length>1);}
 function chosen(k,g){return g.find(q=>eq(q.id,keep.get(k)))||g[0];}
 function safe(g,k){const q=chosen(k,g);return g.every(x=>['board','year','sourceType','explanation','difficulty','language','marks','tags','rightAnswer','imageCaption','favourite','active'].every(f=>JSON.stringify(x[f]??'')===JSON.stringify(q[f]??'')));}
 async function remove(ids,allMatches=false){
 if(busy||!S.isAdmin)return;
 ids=[...new Set(ids.map(String))]; if(!ids.length)return;
 if(!confirm(allMatches ? t(`প্রতিটি গ্রুপে ১টি রেখে ${ids.length}টি অতিরিক্ত প্রশ্ন মুছবেন? বোর্ড, বছর, উৎস, ব্যাখ্যা বা অন্যান্য তথ্য ভিন্ন হলেও মুছে যাবে। নির্বাচিত Keep কপির তথ্যই থাকবে।`,`Keep one per group and delete ${ids.length} extra copies? Different board, year, source, explanation or other metadata will be lost. Only the selected Keep copy remains.`) : `Delete ${ids.length} duplicate question(s)?`))return;
 busy=true;setLoading(true);
 try{
  const result=await api('bulkDeleteQuestions',{ids},{timeoutMs:120000});
  const deleted=Number(result.deleted);
  if(deleted===ids.length){const removed=new Set(ids);S.questions=S.questions.filter(q=>!removed.has(String(q.id)));ids.forEach(id=>S.selectedIds.delete(id));drawDup();}
  const synced=await refresh();
  drawDup();
  if(!synced)msg(`Deleted ${deleted} question(s) in Google Sheets; refresh failed. Please sync again.`);
  else if(ids.some(id=>S.questions.some(q=>String(q.id)===id)))msg(`Deleted ${deleted} question(s); some requested IDs remain. Please review.`);
  else msg(`${deleted} duplicate question(s) deleted. Supabase updates on the next successful sync.`);
 }finally{busy=false;setLoading(false);}
}
 function drawDup(){if(!scanned)return;const list=$('duplicateGroupsList');list.replaceChildren();if(!S.isAdmin)return;const gs=groups();$('duplicateScanSummary').textContent=`${gs.length} duplicate groups · ${gs.reduce((n,[k,g])=>n+g.length-1,0)} extra copies`;const bulk=$('removeAllDuplicatesBtn');bulk.classList.toggle('hidden',!gs.length);const total=gs.reduce((n,[k,g])=>n+g.length-1,0);bulk.textContent=t('১টি রেখে সব মিল থাকা ডুপ্লিকেট মুছুন','Keep one & delete all matching duplicates')+` (${total})`;bulk.onclick=()=>run(async()=>{if(busy||!S.isAdmin)return;const fresh=groups();const ids=fresh.flatMap(([k,g])=>g.filter(q=>q!==chosen(k,g)).map(q=>String(q.id)));if(!ids.length)return;const allIds=S.questions.map(q=>String(q.id??'').trim());if(allIds.some(id=>!id)||new Set(allIds).size!==allIds.length)throw new Error('Invalid or duplicate question IDs. Refresh before deleting.');await remove(ids,true);});
 gs.forEach(([k,g],i)=>{const card=el('article','v517-dup');card.append(el('header','v517-dup-head',`গ্রুপ #${i+1} · ${g.length} copies · ${g[0].type}`),el('h3','v517-question',g[0].text));const grid=el('div','v517-dup-grid');card.append(grid);for(const q of g){const selected=q===chosen(k,g),c=el('section','v517-copy'+(selected?' kept':''));c.append(btn(selected?'✓ Keep':'Select to keep',()=>{keep.set(k,q.id);drawDup();},'v517-keep'));const opts=el('div','v517-options');opts.innerHTML=renderOptionsBlockHtml(q);c.append(opts);const tags=el('div','v517-tags');[clsName(q.classId),subjName(q.subjectId),q.difficulty].filter(Boolean).forEach(v=>tags.append(el('span','',v)));c.append(tags,el('div','v517-path',chapName(q.chapterId)+' / '+(S.topics.find(x=>eq(x.id,q.topicId))?.name||'—')),el('div','v517-source',[q.sourceType,q.board,q.year].filter(Boolean).join(' · ')));const actions=el('div','v517-actions');actions.append(btn('View',()=>openViewQ(q.id)),btn('Edit',()=>editQ(q.id)),btn('Delete',()=>run(()=>remove([String(q.id)])),'v517-danger'));c.append(actions);grid.append(c);}const foot=el('footer','v517-actions');foot.append(el('small','',safe(g,k)?'Metadata matches':'Metadata differs — review before deleting'),btn('বাকি কপি মুছুন',()=>run(()=>remove(g.filter(q=>q!==chosen(k,g)).map(q=>String(q.id)))),'v517-danger'));card.append(foot);list.append(card);});renderMath(list);}
 $('scanDuplicatesBtn').onclick=()=>{if(!S.isAdmin)return msg('Admin login required');scanned=true;drawDup();};
 const setup=$('view-setup'),card=$('setupRows').closest('.card'),tools=el('div','v517-ac-tools'),stats=el('div','v517-stats'),detail=el('section','v517-detail card');detail.hidden=true;setup.prepend(stats);card.querySelector('.cardhead').after(tools);card.after(detail);
 const search=el('input');search.placeholder='Search academic data';const grouped=el('input');grouped.type='checkbox';grouped.checked=true;const label=el('label');label.append(grouped,' Grouped view');tools.append(search,label);const filters=['classes','subjects','chapters'].map(key=>{const s=el('select');s.dataset.entity=key;tools.append(s);s.onchange=()=>renderSetup();return s;});search.oninput=()=>renderSetup();grouped.onchange=()=>renderSetup();
 const fields={classes:'classId',subjects:'subjectId',chapters:'chapterId',topics:'topicId'};
 const qs=(tab,x)=>S.questions.filter(q=>q.active!==false&&(tab==='boards'?eq(q.board,x.name):eq(q[fields[tab]],x.id)));
 const names={classes:'শ্রেণি',subjects:'বিষয়',chapters:'অধ্যায়',topics:'টপিক',boards:'বোর্ড'};
 let current=null;
 function show(tab,x){current=[tab,x.id];detail.hidden=false;detail.replaceChildren();const rows=qs(tab,x);detail.append(el('h2','',x.name+' · '+rows.length+' questions'),btn('Close',()=>{detail.hidden=true;current=null;}));const counts=el('div','v517-stats');for(const type of ['MCQ','CQ','Short Question','Broad Question','Image-based Question'])counts.append(el('span','',type+' · '+rows.filter(q=>q.type===type).length));detail.append(counts);const query=el('input');query.placeholder='Search questions';detail.append(query);const list=el('div','v517-question-list');detail.append(list);const draw=()=>{list.replaceChildren();for(const q of rows.filter(q=>String(q.text ?? "").toLowerCase().includes(query.value.toLowerCase()))){const r=el('article','v517-ac-question');r.append(el('strong','',q.text));const o=el('div');o.innerHTML=renderOptionsBlockHtml(q);r.append(o,el('small','', [q.type,q.difficulty,q.sourceType,q.board,q.year].filter(Boolean).join(' · ')));const a=el('div','v517-actions');a.append(btn('View',()=>openViewQ(q.id)),btn('Edit',()=>editQ(q.id)),btn('Delete',()=>run(async()=>{await delQ(q.id);}), 'v517-danger'),btn('+ Paper',()=>addSingleToPaper(q.id)));r.append(a);list.append(r);}renderMath(list);};query.oninput=draw;draw();}
 const old=renderSetup;renderSetup=function(){old();if(!S.isAdmin){detail.hidden=true;return;}stats.replaceChildren();for(const key of Object.keys(names))stats.append(el('span','',names[key]+' · '+S[key].length));stats.append(el('span','', 'Questions · '+S.questions.filter(q=>q.active!==false).length));const tab=S.tab; $('setupTitle').textContent=names[tab]||tab;filters.forEach((s,i)=>{const key=s.dataset.entity,prev=s.value;s.replaceChildren(new Option('All '+key,''));let items=S[key];if(i===1&&filters[0].value)items=items.filter(x=>eq(x.classId,filters[0].value));if(i===2&&filters[1].value)items=items.filter(x=>eq(x.subjectId,filters[1].value));items.forEach(x=>s.add(new Option(x.name,x.id)));s.value=prev;if(s.selectedIndex<0)s.value='';s.hidden=tab==='boards'||Object.keys(fields).indexOf(tab)<=i;});const parent=x=>tab==='topics'?S.chapters.find(c=>eq(c.id,x.chapterId)):tab==='chapters'?S.subjects.find(c=>eq(c.id,x.subjectId)):null;const rows=S[tab].filter(x=>{const p=parent(x),ch=tab==='topics'?p:tab==='chapters'?x:null,sub=tab==='subjects'?x:S.subjects.find(s=>eq(s.id,ch?.subjectId));return String(x.name ?? "").toLowerCase().includes(search.value.toLowerCase())&&(!filters[0].value||filters[0].hidden||eq(x.classId||ch?.classId||sub?.classId,filters[0].value))&&(!filters[1].value||filters[1].hidden||eq(ch?.subjectId,filters[1].value))&&(!filters[2].value||filters[2].hidden||eq(x.chapterId,filters[2].value));});$('setupHead').innerHTML='<tr><th>Name</th><th>Parent</th><th>Questions</th><th>Actions</th></tr>';$('setupRows').replaceChildren();let last=null;for(const x of rows.slice().sort((a,b)=>grouped.checked?String(parent(a)?.name||'').localeCompare(String(parent(b)?.name||'')):0)){const p=parent(x);if(grouped.checked&&p&&last!==p.id){const r=el('tr','v517-group');const td=el('td','',p.name);td.colSpan=4;r.append(td);$('setupRows').append(r);last=p.id;}const r=el('tr');r.append(el('td','',x.name),el('td','',grouped.checked&&p?'—':p?.name||clsName(x.classId)||'—'));const n=el('td');n.append(btn(String(qs(tab,x).length),()=>show(tab,x),'v517-count'));const a=el('td');a.append(btn('Edit',()=>openAcademic(tab,x.id)),btn('Delete',()=>delAcademic(tab,x.id),'v517-danger'));r.append(n,a);$('setupRows').append(r);}$('setupEmpty').classList.toggle('hidden',rows.length>0);if(current){const [k,id]=current,x=S[k].find(y=>eq(y.id,id));if(x)show(k,x);else{current=null;detail.hidden=true;}}};
 const oldAll=renderAll;renderAll=function(){oldAll();drawDup();};renderSetup();
})();

;
function mountPaperWorkspace({view,tools,heading,modes,guide,actions,editor,context,dialog,open,button,hybrid}) {
  const bn=()=>S.lang==='bn', t=(b,e)=>bn()?b:e;
  const make=(tag,cls,txt='')=>{const el=document.createElement(tag);el.className=cls;el.textContent=txt;return el;};
  const paths={paper:'M6 3h9l4 4v14H6z M14 3v5h5 M9 12h6 M9 16h5',pen:'m5 15 10-10 4 4L9 19l-5 1z M13 7l4 4',list:'M8 6h12 M8 12h12 M8 18h12 M4 6h.1 M4 12h.1 M4 18h.1',export:'M12 16V3m-4 4 4-4 4 4 M5 15v5h14v-5'};
  function icon(name){const span=make('span','ps-icon');span.setAttribute('aria-hidden','true');span.innerHTML='<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="'+paths[name]+'"/></svg>';return span;}
  const auto=$('paperTab-auto'),preview=$('previewFitViewport'),canvas=view.querySelector('.preview-full-card');
  const toolbar=make('div','ps-commandbar'), rail=make('aside','ps-rail'), inspector=make('aside','ps-inspector');
  editor.before(toolbar); toolbar.after(rail);
  let currentSet='',step=0;
  view.classList.add('ps-workspace');
  heading.prepend(icon('paper')); guide.remove();
  toolbar.append(actions);
  function showTools(){if(view.dataset.studioMode==='Detailed')view.classList.toggle('ps-ribbon-closed');else view.classList.toggle('ps-edit-open');editor.querySelector('.pro-panels').hidden=false;}
  button(toolbar,t('সেটআপ','Setup'),()=>wizard(1));
  button(toolbar,t('নিজে বাছুন','Pick questions'),()=>switchPaperSubTab('manual'));
  button(toolbar,'Exam Info',examInfo);
  button(toolbar,'+ Text',()=>{const v=prompt(t('অতিরিক্ত লেখা','Additional text'),$('pExtraText').value);if(v!==null){$('pExtraText').value=v;renderPaper();}});
  toolbar.append(actions);
  const allTools=button(toolbar,t('সব টুল','All tools'),showTools);allTools.prepend(icon('pen'));
  for(const label of ['Undo','Redo']){const original=[...editor.querySelectorAll('button')].find(b=>b.textContent===label);if(original){original.title=label;original.onmousedown=e=>e.preventDefault();toolbar.append(original);}}
  const browse=button(toolbar,t('পৃষ্ঠা ও সেট','Pages & sets'),()=>view.classList.toggle('ps-rail-closed'));
  browse.className='ps-detailed-only';
  button(toolbar,t('বৈশিষ্ট্য','Properties'),()=>view.classList.toggle('ps-inspector-closed')).className='ps-detailed-only';
  const exp=button(tools,'Export',exportDialog);exp.className='ps-primary';exp.prepend(icon('export'));
  const empty=make('section','ps-welcome');
  const emblem=make('div','ps-emblem');emblem.append(icon('paper'));
  const welcomeTitle=make('h2','',t('নতুন প্রশ্নপত্র তৈরি করুন','Create a question paper'));
  const intro=make('p','',t('বিষয় ও প্রশ্নসংখ্যা ঠিক করুন, অথবা ব্যাংক থেকে নিজেই প্রশ্ন বেছে নিন।','Set a subject and question count, or pick questions from the bank.'));
  const start=make('div','ps-start');empty.append(emblem,welcomeTitle,intro,start);
  button(start,t('অটো প্রশ্ন তৈরি','Generate automatically'),()=>wizard(1)).className='ps-primary';
  button(start,t('নিজে প্রশ্ন বাছুন','Choose manually'),()=>switchPaperSubTab('manual'));
  preview.before(empty);
  const returnBtn=button($('paperTab-manual'),t('পেপারে ফিরুন','Back to paper'),()=>switchPaperSubTab('auto'));$('paperTab-manual').prepend(returnBtn);
  hybrid.textContent=t('বাকি প্রশ্ন অটো পূরণ','Auto-fill remaining questions');
  function selectField(parent,id,title,onChange) {
    const original=$(id),label=make('label','ps-field',title),copy=original.cloneNode(true);
    copy.removeAttribute('id');copy.removeAttribute('onchange');copy.value=original.value;
    copy.onchange=()=>{original.value=copy.value;original.dispatchEvent(new Event('change',{bubbles:true}));onChange?.();};
    label.append(copy);parent.append(label);return copy;
  }
  const infoFields=[['pInstitution','প্রতিষ্ঠান','Institution'],['pExam','পরীক্ষা','Exam'],['pExamYear','সাল','Year'],['pTime','সময়','Time'],['pInstructions','নির্দেশনা','Instructions'],['pExtraText','অতিরিক্ত লেখা','Additional text']];
  function infoForm(parent){for(const [id,b,e] of infoFields){const l=make('label','ps-field',t(b,e)),f=make('input','');f.value=$(id).value;f.oninput=()=>{$(id).value=f.value;};l.append(f);parent.append(l);}}
  function examInfo(){open('Exam Info');const g=make('div','ps-fields');dialog.append(g);infoForm(g);button(dialog,t('প্রয়োগ করুন','Apply'),()=>{renderPaper();dialog.close();}).className='ps-primary';}
  function wizard(n){
    step=n;open(t('প্রশ্নপত্র সেটআপ','Paper setup'));dialog.classList.add('ps-dialog');
    const steps=make('div','ps-steps');dialog.append(steps);
    [t('বিষয় বাছুন','Subject'),t('প্রশ্ন সাজান','Questions'),t('প্রিভিউ','Preview')].forEach((name,i)=>{const item=make('span',i+1===step?'current':'',(i+1)+' · '+name);steps.append(item);});
    const grid=make('div','ps-fields');dialog.append(grid);
    if(n===1){
      renderPaperSelectors();
      for(const [id,title] of [['pClass',t('শ্রেণি','Class')],['pSubject',t('বিষয়','Subject')],['pChapter',t('অধ্যায়','Chapter')],['pTopic',t('টপিক','Topic')]])selectField(grid,id,title,()=>wizard(1));
      const details=make('details','ps-optional'),sum=make('summary','',t('প্রতিষ্ঠান ও পরীক্ষার তথ্য (ঐচ্ছিক)','Institution & exam info (optional)'));details.append(sum);const info=make('div','ps-fields');details.append(info);infoForm(info);dialog.append(details);
      button(dialog,t('প্রশ্ন সাজান','Choose questions'),()=>wizard(2)).className='ps-primary';
    }else{
      const label=make('label','ps-field',t('প্রশ্নের ধরন','Question type')),type=make('select','');
      for(const [value,name] of [['MCQ','MCQ'],['CQ','CQ'],['CQ_MCQ','CQ + MCQ']])type.add(new Option(name,value));
      type.value=S.paperMode;label.append(type);grid.append(label);
      type.onchange=()=>{view.querySelector('[data-pmode="'+type.value+'"]').click();wizard(2);};
      if(S.paperMode!=='CQ')selectField(grid,'pMcqTarget',t('MCQ সংখ্যা','MCQ count'));
      if(S.paperMode!=='MCQ')selectField(grid,'pCqTarget',t('CQ সংখ্যা','CQ count'));
      selectField(grid,'mcqSetCount',t('সেট সংখ্যা','Sets'));
      button(dialog,t('পিছনে','Back'),()=>wizard(1));
      button(dialog,t('প্রশ্নপত্র তৈরি করুন','Generate paper'),()=>{
        const old=S.paperQuestions;$('generate').click();
        if(S.paperQuestions!==old&&S.paperQuestions.length){dialog.close();view.classList.remove('ps-edit-open','ps-config-open');switchPaperSubTab('auto');preview.scrollIntoView({block:'start'});}
        else {if(!S.paperQuestions.length&&old.length){S.paperQuestions=old;renderPaper();}let note=dialog.querySelector('.ps-feedback');if(!note){note=make('p','ps-feedback');dialog.append(note);}note.textContent=t('নির্বাচিত বিষয়, প্রশ্নসংখ্যা ও ব্যাংকের উপলব্ধ প্রশ্ন যাচাই করুন।','Check the subject, target counts and available questions.');}
      }).className='ps-primary';
    }
  }
  function exportDialog(){
    open(t('প্রশ্নপত্র এক্সপোর্ট','Export paper'));dialog.classList.add('ps-dialog');
    if(!S.paperQuestions.length){dialog.append(make('p','',t('আগে প্রশ্নপত্রে প্রশ্ন যুক্ত করুন।','Add questions to your paper first.')));return;}
    const scope=make('select',''),format=make('select','');
    scope.add(new Option(t('সব সেট','All sets'),''));
    for(const set of window.paperSetOrder.save())scope.add(new Option('Set '+set.label,set.label));
    scope.value=currentSet;
    for(const [value,name] of [['print','Print'],['pdf','PDF'],['docx','Word (.docx)']])format.add(new Option(name,value));
    const field=(name,input)=>{const l=make('label','ps-field',name);l.append(input);dialog.append(l);};
    field(t('সেট নির্বাচন','Choose sets'),scope);field(t('ফরম্যাট','Format'),format);
    function check(text,checked){const l=make('label','ps-check',text),el=make('input','');el.type='checkbox';el.checked=checked;l.prepend(el);dialog.append(l);return el;}
    const key=check(t('উত্তরমালা যুক্ত করুন','Include answer key'),true),explain=check(t('ব্যাখ্যাসহ','Include explanations'),false);
    button(dialog,'Export',()=>{dialog.close();window.paperExportChoice={set:scope.value,key:key.checked,explain:explain.checked};try{$({print:'printPaper',pdf:'downloadPdfBtn',docx:'downloadDocxBtn'}[format.value]).click();}finally{delete window.paperExportChoice;}}).className='ps-primary';
  }
  function config(id){
    switchPaperSubTab('auto');view.classList.add('ps-config-open');auto.classList.remove('v516-settings-closed');
    const p=$(id);if(p.classList.contains('hidden'))view.querySelector('[data-pop="'+id+'"]')?.click();
    p.scrollIntoView({block:'nearest'});
  }
  const settingsToggle=button(toolbar,t('বিস্তারিত সেটআপ','More settings'),()=>{if(view.classList.contains('ps-config-open'))view.classList.remove('ps-config-open');else config('pop-qsetup');});
  settingsToggle.className='ps-settings-link';
  function properties(header=false){
    inspector.replaceChildren(make('h3','',t('বৈশিষ্ট্য','Properties')));
    button(inspector,t('বন্ধ করুন','Close'),()=>view.classList.add('ps-inspector-closed'));
    if(header){button(inspector,t('প্রতিষ্ঠান ও হেডার','Institution & header'),()=>config('pop-pagesetup'));}
    else if(!context.hidden){inspector.append(make('p','',context.querySelector('strong').textContent));}
    button(inspector,t('পৃষ্ঠা ও মার্জিন','Page settings'),()=>config('pop-pagesetup'));
    button(inspector,t('প্রশ্ন ও বণ্টন','Question settings'),()=>config('pop-qsetup'));
    button(inspector,t('অধ্যায় ও উৎস','Chapters & sources'),()=>config('pop-settings'));
  }
  function refreshLayout(){
    const has=Boolean(S.paperQuestions.length);
    view.classList.toggle('ps-empty',!has);empty.hidden=has;
    const pages=[...$('setPreviewPages').children];rail.replaceChildren();
    const labels=window.paperSetOrder.save().map(s=>s.label);
    if(!labels.includes(currentSet))currentSet='';
    for(const page of pages.length?pages:[$('paperPreview')]){
      const label=page.querySelector('.paper-set-number')?.textContent.replace('Set: ','')||'';
      const b=button(rail,page.querySelector('.set-title')?.textContent||t('মূল প্রশ্নপত্র','Question paper'),()=>{currentSet=label;page.scrollIntoView({block:'start',behavior:'smooth'});for(const item of rail.querySelectorAll('button'))item.classList.toggle('selected',item===b);});
      if(label&&label===currentSet)b.classList.add('selected');
    }
    if(pages.length)button(rail,'All Sets',()=>{currentSet='';preview.scrollIntoView({block:'start'});});
    rail.hidden=!has;context.hidden=true;
  }
  const render=renderPaper;renderPaper=function(){render();refreshLayout();};
  for(const [name,fn] of [[t('বদলান','Replace'),replacePaperQ],[t('লক / আনলক','Lock / unlock'),toggleQuestionLock],[t('সরান','Remove'),removePaperQ]]){
    button(context,name,()=>{const i=Number(context.dataset.index);if(S.paperQuestions[i])fn(i);});
  }
  const power=button(context,'x²',()=>window.formatSelectionText('superscript'));power.onmousedown=e=>e.preventDefault();
  const color=make('input','');color.type='color';color.title=t('লেখার রং','Text color');color.onchange=()=>window.formatSelectionText('foreColor',color.value);context.append(color);
  $('printPagesWrapper').addEventListener('focusin',e=>{
    const block=e.target.closest('.qblock'),paper=e.target.closest('.set-page');
    if(paper?.querySelector('.paper-set-number'))currentSet=paper.querySelector('.paper-set-number').textContent.replace('Set: ','');
    if(block){context.dataset.index=block.querySelector('.qtitle [onblur]')?.getAttribute('onblur').match(/\d+/)?.[0]||block.dataset.pidx;
      for(const el of view.querySelectorAll('.ps-selected'))el.classList.remove('ps-selected');block.classList.add('ps-selected');}
    else context.hidden=true;
    // No persistent inspector in the simplified workspace.
  });
  const floating=make('div','ps-floating');floating.hidden=true;view.append(floating);
  for(const [label,cmd] of [['B','bold'],['I','italic'],['U','underline'],['x²','superscript']]){
    const b=button(floating,label,()=>window.formatSelectionText(cmd));b.title=cmd;b.setAttribute('aria-label',cmd);b.onmousedown=e=>e.preventDefault();
  }
  const ink=make('input','');ink.type='color';ink.title=t('লেখার রং','Text color');ink.setAttribute('aria-label',ink.title);
  ink.onchange=()=>window.formatSelectionText('foreColor',ink.value);floating.append(ink);
  function positionSelection(){
    const sel=window.getSelection();
    if(!sel.rangeCount||sel.isCollapsed||!preview.contains(sel.anchorNode)||!preview.contains(sel.focusNode)){floating.hidden=true;return;}
    const rect=sel.getRangeAt(0).getBoundingClientRect?.();
    if(!rect||rect.bottom<0||rect.top>window.innerHeight){floating.hidden=true;return;}
    floating.hidden=false;
    floating.style.left=Math.max(8,Math.min(rect.left,window.innerWidth-floating.offsetWidth-8))+'px';
    floating.style.top=Math.max(8,rect.top-floating.offsetHeight-6)+'px';
  }
  document.addEventListener('selectionchange',positionSelection);
  document.addEventListener('scroll',()=>{floating.hidden=true;},true);
  const oldSetMode=()=>{view.classList.remove('ps-edit-open','ps-config-open','ps-ribbon-closed');if(window.innerWidth<=800)view.classList.add('ps-inspector-closed');};
  oldSetMode();
  modes.addEventListener('click',oldSetMode);
  // Keep the original setup controls and handlers reachable from every mode.
  const tabs=editor.querySelector('.pro-tabs'), panels=editor.querySelector('.pro-panels'), ts=[...tabs.children], ps=[...panels.children];
  ts[0].textContent='Editing';ts[1].textContent='Question';ts[2].textContent='Page & Insert';
  ps[2].append(...ps[3].children);ts[3].remove();ts[4].remove();
  const bottom=make('div','ps-viewbar');bottom.append(...ps[4].children);canvas.append(bottom);
  for(const b of [...editor.querySelectorAll('button')])if(['Save preset','Load preset','Upload font','Clear paper'].includes(b.textContent)){let d=editor.querySelector('.ps-extra-tools');if(!d){d=make('details','ps-extra-tools');d.append(make('summary','','More tools'));editor.append(d);}d.append(b);}
  const oldMode=storage.getItem('qbp.studio.mode');if(oldMode==='Detailed')setMode('Easy');
  view.classList.add('ps-edit-open');
  modes.addEventListener('click',()=>view.classList.add('ps-edit-open'));

  refreshLayout();
  if(location.hash==='#paper')nav('paper');
}

;
(() => {
  const view = $('view-paper'), editor = view.querySelector('.pro-studio');
  const tools = document.createElement('section');
  tools.className = 'turbo-tools';
  view.prepend(tools);
  const heading = document.createElement('h2');
  heading.textContent = 'Turbo Paper Studio';
  const modes = document.createElement('div');
  modes.className = 'turbo-modes';
  modes.setAttribute('aria-label','Studio mode');
  const guide=document.createElement('div');guide.className='turbo-guide';
  const actions = document.createElement('div');
  actions.className = 'turbo-actions';
  const status = document.createElement('small');
  status.setAttribute('role','status');
  tools.append(heading,modes,actions,status,guide);
  const dialog = document.createElement('dialog');
  dialog.className = 'turbo-dialog';
  document.body.append(dialog);
  function button(parent,label,action) {
    const b=document.createElement('button');
    b.type='button'; b.textContent=label; b.onclick=action; parent.append(b);
    return b;
  }
  function open(title) {
    dialog.replaceChildren();
    const head=document.createElement('header'), h=document.createElement('h2');
    h.textContent=title; head.append(h); button(head,'Close',()=>dialog.close());
    dialog.append(head); if (!dialog.open) dialog.showModal();
  }
  function note(text) {
    const p=document.createElement('p'); p.textContent=text; dialog.append(p);
  }
  const modeNames=['Easy','Compact'];
  function setMode(name) {
    view.dataset.studioMode=name;
    for (const b of modes.children) b.setAttribute('aria-pressed',String(b.textContent===name));
    storage.setItem('qbp.studio.mode',name);
  }
  for (const name of modeNames) button(modes,name,()=>setMode(name));
  const previous=storage.getItem('qbp.studio.mode');
  setMode(modeNames.includes(previous)?previous:'Easy');
  function showSetup(){
    switchPaperSubTab('auto');
    const auto=$('paperTab-auto');
    auto.classList.remove('v516-settings-closed');
    const panel=$('pop-qsetup');
    if(panel.classList.contains('hidden'))auto.querySelector('[data-pop="pop-qsetup"]')?.click();
    panel.scrollIntoView({block:'center'});
  }
  for(const [name,fn] of [
    ['1 · Select questions',()=>{showSetup();$('pop-qsetup').querySelector('.v516-step-tabs button')?.click();}],
    ['2 · Set distribution',()=>{showSetup();$('pop-qsetup').querySelectorAll('.v516-step-tabs button')[1]?.click();}],
    ['3 · Generate paper',()=>$('generate').click()]
  ])button(guide,name,fn);
  const fields=['pExtraText','pInstitution','pExam','pExamYear','pTime','pMarks','pInstructions','pMcqTarget','pCqTarget','paperFont','paperFontSize','paperAlign','paperColumns','paperOrientation','paperSize','optLayoutMode','optSerialStyle','mcqSetCount','colLineStyle','colLineWidth','autoPageBreakAfter','mixedSplitMode','toggleQuestionBold','toggleSerialBold','toggleCqMarks','toggleMcqMarks'];
  function snapshot() {
    const settings={};
    for(const id of fields){const f=$(id); if(f) settings[id]=f.type==='checkbox'?f.checked:f.value;}
    return {questions:S.paperQuestions,mode:S.paperMode,logo:S.paperLogo,breaks:[...S.manualBreaks],answers:S.showAnswerSheet,sets:window.paperSetOrder.save(),settings};
  }
  function restore(data) {
    S.paperQuestions=structuredClone(data.questions);
    S.paperMode=data.mode; S.paperLogo=data.logo; S.manualBreaks=new Set(data.breaks); S.showAnswerSheet=data.answers;
    for(const [id,value] of Object.entries(data.settings)){
      const f=$(id); if(!f) continue;
      if(f.type==='checkbox') f.checked=value; else f.value=value;
    }
    document.querySelectorAll('[data-pmode]').forEach(b=>b.classList.toggle('active',b.dataset.pmode===S.paperMode));
    syncModeInputs(); window.paperSetOrder.restore(data.sets); renderPaper(); switchPaperSubTab('auto');
    status.textContent='Draft restored';
  }
  const draftKey='qbp.studio.autosave', historyKey='qbp.studio.versions';
  let timer;
  function autosave() {
    clearTimeout(timer);
    try { if(S.paperQuestions.length) storage.setItem(draftKey,JSON.stringify(snapshot())); else storage.removeItem(draftKey);
      status.textContent=S.paperQuestions.length?'Draft saved on this device':'';
    } catch {status.textContent='Device storage full. Draft could not be saved.';}
  }
  function queueSave(){ clearTimeout(timer);timer=setTimeout(autosave,350); }
  const draw=renderPaper;
  renderPaper=function(){draw();queueSave();};
  view.addEventListener('change',queueSave); view.addEventListener('focusout',queueSave);
  function versions(){return JSON.parse(storage.getItem(historyKey)||'[]');}
  function drafts() {
    open('Drafts & version history');
    button(dialog,'Save named version',()=>{
      if(!S.paperQuestions.length)return note('Add questions before saving a version.');
      const name=prompt('Version name',$('pExam').value); if(!name?.trim())return;
      try {const list=versions();list.unshift({id:crypto.randomUUID(),name:name.trim(),at:Date.now(),data:snapshot()});storage.setItem(historyKey,JSON.stringify(list)); drafts();}
      catch{note('Unable to save. Device storage may be full.');}
    });
    const list=versions(); if(!list.length)note('Saved versions will appear here.');
    for(const item of list){
      const row=document.createElement('section'), label=document.createElement('strong');
      label.textContent=item.name+' · '+new Date(item.at).toLocaleString();row.append(label);
      button(row,'Restore',()=>{restore(item.data);dialog.close();});
      button(row,'Delete',()=>{if(confirm('Delete this saved version?')){storage.setItem(historyKey,JSON.stringify(versions().filter(v=>v.id!==item.id)));drafts();}});
      dialog.append(row);
    }
  }
  function quality(){
    open('Paper quality check');
    if(!S.paperQuestions.length)return note('Add a question to check this paper.');
    const seen=new Set();let issues=0;
    S.paperQuestions.forEach((q,i)=>{
      const problems=[],text=normKey(q.text);
      if(!text)problems.push('Missing question text');
      if(seen.has(text))problems.push('Duplicate question');seen.add(text);
      if(q.type==='MCQ'){
        if(q.options?.filter(o=>o.correct).length!==1)problems.push('Select one correct answer');
        if((q.options||[]).filter(o=>o.text?.trim()).length<2)problems.push('Incomplete options');
      }
      if(q.type==='CQ'&&!q.subQuestions?.length)problems.push('Missing subquestions');
      if(problems.length){issues++;button(dialog,'Q'+(i+1)+' · '+problems.join(', '),()=>{dialog.close();const field=$('paperPreview').querySelector('[data-pidx="'+i+'"] [contenteditable]');field?.scrollIntoView({block:'center'});field?.focus();});}
    });
    const total=S.paperQuestions.reduce((a,q)=>a+(Number(q.marks)||1),0);
    if(Number($('pMarks').value)!==total){issues++;note('Question marks total '+total+' · paper header '+$('pMarks').value);}
    if(!issues) note('No issues found in question text, options, subquestions or total marks.');
  }
  function templates(){
    open('Exam templates');
    for(const [name,type,mcq,cq,minutes] of [['Class Test','MCQ',10,0,15],['Model Test','CQ_MCQ',20,3,90],['Practice Sheet','CQ_MCQ',8,2,45],['Admission Test','MCQ',50,0,60],['SSC Exam','CQ_MCQ',30,7,180],['HSC Exam','CQ_MCQ',25,5,150],['Coaching Exam','CQ_MCQ',15,2,60]]){
      button(dialog,name,()=>{view.querySelector('[data-pmode="'+type+'"]').click();$('pExam').value=name;$('pMcqTarget').value=mcq;$('pCqTarget').value=cq;$('pTime').value=minutes+' min';$('pMarks').value=mcq+cq*10;renderPaper();dialog.close();});
    }
  }
  const commands=[['Templates',templates],['Quality check',quality],['Drafts',drafts],['Editing ribbon',()=>{setMode('Detailed');editor.scrollIntoView({block:'center'});}],['Generate paper',()=>$('generate').click()],['Manual selection',()=>switchPaperSubTab('manual')],['Print paper',()=>$('printPaper').click()],['Export Word',()=>$('downloadDocxBtn').click()]];
  function palette(){
    open('Studio commands');const input=document.createElement('input');input.type='search';input.placeholder='Find a command';input.setAttribute('aria-label',input.placeholder);dialog.append(input);
    const results=document.createElement('div');dialog.append(results);
    function filter(){results.replaceChildren();for(const [label,fn] of commands.filter(([text])=>normKey(text).includes(normKey(input.value))))button(results,label,()=>{dialog.close();fn();});}
    input.oninput=filter;filter();input.focus();
  }
  for(const [label,fn] of commands.slice(0,3))button(actions,label,fn);
  button(actions,'Commands',palette);
  document.addEventListener('keydown',e=>{if(view.classList.contains('active')&&(e.ctrlKey||e.metaKey)&&e.key.toLowerCase()==='k'){e.preventDefault();palette();}});
  const hybrid=button($('applyManualToPaperBtn').parentElement,'Keep picks & auto-fill',()=>{
    const selected=groupedQuestions(S.questions).filter(q=>S.manualSelectedIds.has(String(q.id)));
    if(!selected.length)return msg('Select questions for the basket first.');
    if(selected.some(q=>!['MCQ','CQ'].includes(q.type)))return msg('Auto-fill supports MCQ and CQ. Use manual selection for other types.');
    const before=S.paperQuestions;
    S.paperQuestions=selected.map(q=>({...structuredClone(q),section:q.type,studioLocked:true}));
    const reserved=S.paperQuestions;
    $('generate').click();
    if(S.paperQuestions===reserved){S.paperQuestions=before;renderPaper();}
  });
  const context=document.createElement('div');context.className='turbo-context';context.hidden=true;
  $('printPagesWrapper').before(context);
  const selection=document.createElement('strong'), mark=document.createElement('input');
  mark.type='number';mark.min=0;mark.step='any';mark.setAttribute('aria-label','Question marks');
  context.append(selection,document.createTextNode('Marks'),mark);
  let chosen=null;
  $('printPagesWrapper').addEventListener('focusin',e=>{
    const block=e.target.closest('.qblock');if(!block)return;
    const handler=block.querySelector('.qtitle [onblur]')?.getAttribute('onblur')||'';
    chosen=Number(handler.match(/syncEditedQText\((\d+)/)?.[1]??block.dataset.pidx);
    const q=S.paperQuestions[chosen];if(!q)return;
    selection.textContent='Q'+(chosen+1);mark.value=q.marks??1;context.hidden=false;
  });
  mark.onchange=()=>{const q=S.paperQuestions[chosen];if(q&&mark.value&&Number(mark.value)>0){q.marks=Number(mark.value);renderPaper();}};
  for(const [label,cmd] of [['Bold','bold'],['Italic','italic'],['Underline','underline']]){
    const b=button(context,label,()=>window.formatSelectionText(cmd));b.onmousedown=e=>e.preventDefault();
  }
  button(context,'Close',()=>context.hidden=true);
  for(const [area,id] of [['view-bank','bankPager'],['paperTab-manual','manualPager']]){
    $(area).addEventListener('input',()=>{if($(id))$(id).dataset.page='0';},true);
  }
  mountPaperWorkspace({view,tools,heading,modes,guide,actions,editor,context,dialog,open,button,hybrid,setMode});
  try {const saved=JSON.parse(storage.getItem(draftKey)||'null');if(saved) restore(saved);}catch {status.textContent='Saved draft could not be restored.';}
  window.addEventListener('pagehide',()=>{if(view.contains(document.activeElement))document.activeElement.blur();autosave();});
})();

/* v5.2.2: synchronize direct header edits with canonical fields. */
(()=>{const root=$('printPagesWrapper');root.addEventListener('focusout',e=>{const n=e.target;if(!n.closest('.paperhead'))return;const role=n.dataset.headerRole||({editableInst:'institution',editableExam:'exam',editableMeta:'meta',editableInstNote:'instructions',editableExtra:'extra'})[n.id];if(!role)return;const text=n.innerText.trim();const id={institution:'pInstitution',exam:'pExam',instructions:'pInstructions',extra:'pExtraText'}[role];if(id){if(role==='exam'){const parts=text.split(' — ');$('pExamYear').value=parts.length>1?parts.pop():'';$(id).value=parts.join(' — ');}else $(id).value=text;}else if(role==='meta'){const time=n.querySelector('[data-header-field=pTime]');if(time)$('pTime').value=time.innerText.replace(/^.*?:\s*/,'');}for(const head of root.querySelectorAll('.paperhead')){if(head===n.closest('.paperhead'))continue;const target=head.querySelector(({institution:'h2',exam:'h3',instructions:'.paper-inst',extra:'.paper-inst:last-child',meta:'.paper-meta-row'})[role]);if(target)target.innerHTML=n.innerHTML;}$(id||'pTime').dispatchEvent(new Event('input',{bubbles:true}));});})();

/* v5.3.0: accessible navigation and localized dashboard copy; existing handlers retained. */
(()=>{
 const home=document.getElementById('view-dashboard');
 const lang=document.getElementById('lang');
 const menu=document.getElementById('menu');
 const side=document.getElementById('sidebar');
 const update=()=>{
  const en=document.documentElement.lang==='en'||lang?.textContent.trim()==='বাংলা';
  const copy=(selector,bn,english)=>{const e=home?.querySelector(selector);if(e)e.textContent=en?english:bn;};
  copy('.landing-hero h1','প্রশ্ন তৈরি হোক আরও সহজ','Create question papers with ease');
  copy('.landing-hero p','প্রশ্ন খুঁজুন, প্রশ্নপত্র তৈরি করুন এবং মডেল টেস্ট দিন — সব এক জায়গায়।','Find questions, create papers and practice — all in one place.');
  copy('.slogan-pill','সবার জন্য ফ্রি প্রশ্ন ব্যাংক','Free question bank for everyone');
  document.querySelectorAll('.nav[data-view]').forEach(e=>{if(e.classList.contains('active'))e.setAttribute('aria-current','page');else e.removeAttribute('aria-current');});
  menu?.setAttribute('aria-expanded',String(side?.classList.contains('open')));
 };
 menu?.setAttribute('aria-label','Navigation menu');menu?.setAttribute('aria-controls','sidebar');
 document.querySelectorAll('.feat-card[data-goto]').forEach(e=>{e.tabIndex=0;e.setAttribute('role','button');e.addEventListener('keydown',ev=>{if(ev.key==='Enter'||ev.key===' '){ev.preventDefault();e.click();}});});
 document.addEventListener('click',()=>queueMicrotask(update));
 document.addEventListener('keydown',e=>{if(e.key==='Escape'&&side?.classList.contains('open')){side.classList.remove('open');menu?.focus();update();}});
 update();
})();
