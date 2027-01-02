
    const host = "www." + "gstatic.com";
    const base = "https://" + host + "/firebasejs/10.8.0/";
    const { initializeApp } = await import(base + "firebase-app.js");
    const { getAuth, createUserWithEmailAndPassword, signInWithEmailAndPassword, onAuthStateChanged, signOut, sendPasswordResetEmail } = await import(base + "firebase-auth.js");
    const { getFirestore, doc, setDoc, getDoc, deleteDoc, collection, addDoc, getDocs, query, where, writeBatch } = await import(base + "firebase-firestore.js");

    // PDF.js is loaded only when an administrator starts a PDF import.
    let pdfJsPromise = null;
    async function getPdfJs() {
      if (!pdfJsPromise) pdfJsPromise = import('https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.10.38/pdf.min.mjs');
      const pdfjs = await pdfJsPromise;
      pdfjs.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.10.38/pdf.worker.min.mjs';
      return pdfjs;
    }
    let tesseractPromise = null;
    async function getTesseract() {
      if (!tesseractPromise) tesseractPromise = import('https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/tesseract.esm.min.js');
      return tesseractPromise;
    }
    let mammothPromise = null;
    async function getMammoth() {
      if (!mammothPromise) mammothPromise = import('https://cdn.jsdelivr.net/npm/mammoth@1.8.0/+esm');
      return mammothPromise;
    }
    function driveDownloadUrl(input) {
      const url = new URL(String(input || '').trim());
      if (!['drive.google.com', 'docs.google.com'].includes(url.hostname)) throw new Error('Please paste a Google Drive or Google Docs sharing link.');
      let id = url.searchParams.get('id');
      const match = url.pathname.match(/\/d\/([a-zA-Z0-9_-]+)/);
      if (!id && match) id = match[1];
      if (!id) throw new Error('Could not find a file ID in that Google Drive link.');
      if (url.hostname === 'docs.google.com' && url.pathname.includes('/document/')) return `https://docs.google.com/document/d/${id}/export?format=docx`;
      return `https://drive.google.com/uc?export=download&id=${encodeURIComponent(id)}`;
    }
    async function fileFromDriveLink(link) {
      let response;
      try { response = await fetch(driveDownloadUrl(link), { mode: 'cors', credentials: 'omit' }); }
      catch (_) { throw new Error('Google Drive linkটি ব্রাউজার থেকে পড়া যাচ্ছে না (CORS/permission বাধা)। ফাইলটি Anyone with the link → Viewer করে Download করে এখানে Choose File দিয়ে আপলোড করো।'); }
      if (!response.ok) throw new Error(`Google Drive download failed (${response.status}). Check that sharing is set to Anyone with the link → Viewer.`);
      const blob = await response.blob();
      const type = (response.headers.get('content-type') || blob.type || '').toLowerCase();
      if (type.includes('text/html')) throw new Error('Drive একটি preview/permission page দিয়েছে, আসল ফাইল নয়। ফাইলটি public Viewer করে Download করে Choose File দিয়ে আপলোড করো।');
      const head = new Uint8Array(await blob.slice(0, 8).arrayBuffer());
      const headText = String.fromCharCode(...head);
      const isPdf = type.includes('pdf') || headText.startsWith('%PDF-');
      const isZip = head[0] === 0x50 && head[1] === 0x4b;
      const isDocx = type.includes('wordprocessingml') || (isZip && !isPdf);
      if (!isPdf && !isDocx) throw new Error('এই Drive link থেকে PDF বা DOCX ফাইল শনাক্ত করা যায়নি। PDF/DOCX ফাইলটি Download করে Choose File দিয়ে আপলোড করো।');
      return new File([blob], isPdf ? 'drive-import.pdf' : 'drive-import.docx', { type: isPdf ? 'application/pdf' : 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
    }
    async function extractImportFileText(file, status, forceOcr = false, markAnswers = false) {
      const name = (file.name || '').toLowerCase();
      if (file.type === 'application/pdf' || name.endsWith('.pdf')) return extractPdfText(file, status, forceOcr, markAnswers);
      if (name.endsWith('.docx') || file.type.includes('wordprocessingml')) {
        if (status) status.textContent = 'Reading Word document…';
        const mammothModule = await getMammoth();
        const mammoth = mammothModule.default || mammothModule;
        const result = await mammoth.extractRawText({ arrayBuffer: await file.arrayBuffer() });
        return result.value || '';
      }
      throw new Error('শুধু PDF অথবা Word .docx ফাইল ব্যবহার করো। পুরোনো .doc ফাইল আগে .docx বা PDF হিসেবে Save করো।');
    }
    // Marks options that are highlighted / coloured / bold so the parser can pick the correct answer.
    function markLine(parts, ctx) {
      let line = '';
      const spans = parts.map(p => { if (line) line += ' '; const s = line.length; line += p.text; return { ...p, s, e: line.length }; });
      if (!ctx) return line;
      const marks = [...line.matchAll(/(^|\s)(?:[✓✔√☑*]\s*)?(?:\([A-Da-dকখগঘ]\)|[A-Da-dকখগঘ]\s*[)\]}.।])/g)].map(m => m.index + m[1].length);
      for (let i = marks.length - 1; i >= 0; i--) {
        const from = marks[i], to = marks[i + 1] ?? line.length;
        let coloured = 0, total = 0, bold = true, any = false;
        spans.filter(p => p.s < to && p.e > from).forEach(p => {
          const len = Math.max(1, p.e - p.s), w = p.box.x1 - p.box.x0, h = p.box.y1 - p.box.y0;
          let x0 = p.box.x0 + w * Math.max(0, from - p.s) / len;
          const x1 = p.box.x0 + w * Math.min(len, to - p.s) / len;
          if (p.s <= from) x0 -= h * 0.6; // room for a circle or tick around the letter
          x0 = Math.max(0, Math.floor(x0));
          const width = Math.min(ctx.canvas.width, Math.ceil(x1)) - x0;
          if (width < 1 || h < 1) return;
          const px = ctx.getImageData(x0, Math.max(0, Math.floor(p.box.y0)), width, Math.ceil(h)).data;
          for (let k = 0; k < px.length; k += 4) {
            const max = Math.max(px[k], px[k + 1], px[k + 2]);
            if (max > 60 && max - Math.min(px[k], px[k + 1], px[k + 2]) > 50) coloured++;
            total++;
          }
          any = true; if (!p.bold) bold = false;
        });
        const flags = (total && coloured / total > 0.05 ? '\uE001' : '') + (any && bold ? '\uE002' : '');
        if (flags) line = line.slice(0, to).trimEnd() + flags + ' ' + line.slice(to);
      }
      return line.trim();
    }
    async function extractPdfText(file, status, forceOcr = false, markAnswers = false) {
      const pdfjs = await getPdfJs();
      const pdf = await pdfjs.getDocument({ data: new Uint8Array(await file.arrayBuffer()) }).promise;
      const pages = []; let worker = null;
      try {
        for (let pageNo = 1; pageNo <= pdf.numPages; pageNo++) {
          if (status) status.textContent = `Reading page ${pageNo}/${pdf.numPages}…`;
          const page = await pdf.getPage(pageNo);
          const items = (await page.getTextContent()).items.filter(i => i.str && i.str.trim());
          const ocr = forceOcr || items.map(i => i.str).join('').replace(/scanned (with|by) camscanner|camscanner|\s/gi, '').length < 60;
          let canvas = null, ctx = null, viewport = null;
          if (ocr || markAnswers) {
            const base = page.getViewport({ scale: 1 });
            viewport = page.getViewport({ scale: Math.min(3, 2400 / Math.max(base.width, base.height)) });
            canvas = document.createElement('canvas');
            canvas.width = Math.ceil(viewport.width); canvas.height = Math.ceil(viewport.height);
            ctx = canvas.getContext('2d', { willReadFrequently: true });
            await page.render({ canvasContext: ctx, viewport }).promise;
          }
          let lines = [];
          if (ocr) {
            if (!worker) {
              if (status) status.textContent = 'OCR load hocche (prothom bar ektu shomoy lage)…';
              const mod = await getTesseract();
              worker = await (mod.default || mod).createWorker(['eng', 'ben']);
            }
            if (status) status.textContent = `OCR reading page ${pageNo}/${pdf.numPages}…`;
            const { data } = await worker.recognize(canvas);
            lines = data.lines?.length
              ? data.lines.map(l => markLine(l.words.map(w => ({ text: w.text, box: w.bbox, bold: false })), markAnswers ? ctx : null))
              : String(data.text || '').split('\n');
          } else {
            let row = [], lastY = null;
            const flush = () => { if (row.length) lines.push(markLine(row, markAnswers ? ctx : null)); row = []; };
            for (const item of items) {
              const x = item.transform[4], y = item.transform[5], h = item.height || Math.abs(item.transform[3]) || 10;
              if (lastY !== null && Math.abs(y - lastY) > 3) flush();
              lastY = y;
              let box = null, bold = false;
              if (ctx) {
                const [ax, ay] = viewport.convertToViewportPoint(x, y - h * 0.2);
                const [bx, by] = viewport.convertToViewportPoint(x + item.width, y + h);
                box = { x0: Math.min(ax, bx), x1: Math.max(ax, bx), y0: Math.min(ay, by), y1: Math.max(ay, by) };
                try { bold = /bold|black|heavy/i.test(page.commonObjs.get(item.fontName)?.name || ''); } catch (_) {}
              }
              row.push({ text: item.str, box, bold });
            }
            flush();
          }
          if (canvas) canvas.width = canvas.height = 1;
          pages.push(lines.join('\n'));
        }
      } finally { if (worker) await worker.terminate(); }
      return pages.join('\n');
    }
    // ===== PDF TEXT PARSER =====
    const BN_DIGITS = '০১২৩৪৫৬৭৮৯';
    const toNumber = s => Number(String(s).replace(/[০-৯]/g, d => BN_DIGITS.indexOf(d)));
    const toLetter = s => ({ 'ক': 'A', 'খ': 'B', 'গ': 'C', 'ঘ': 'D' })[s] || String(s).toUpperCase();
    const Q_RE = /^(?:(?:question|ques|q|প্রশ্ন)\s*[.:\-]?\s*)?([0-9০-৯]{1,4})\s*[.):।\-](?![0-9০-৯])\s*(.+)$/i;
    const ANS_LINE = /^(?:(?:correct|right)\s*(?:answer|option|ans)|correct(?=\s*[:：=\-])|answer|ans|সঠিক\s*উত্তর|উত্তর|উঃ)(?![\p{L}])\s*[:：.\-=>ঃ]*\s*(.*)$/iu;
    const KEY_HEAD = /^(?:correct\s+)?answers?\s*(?:key|sheet)\b|^উত্তর\s*(?:মালা|পত্র)/i;

    function cleanPdfLine(line) { return String(line || '').normalize('NFC').replace(/[\u200B-\u200D\uFEFF]/g, '').replace(/\s+/g, ' ').trim(); }
    function toLines(raw) {
      return String(raw || '').split(/\r?\n/).map(cleanPdfLine).filter(l => l
        && !/^(?:scanned\s+(?:with|by)\s+)?cam\s*scanner$/i.test(l) && !/^scanned\s+(?:with|by)\b/i.test(l)
        && !/^page\s*\d+(?:\s*of\s*\d+)?$/i.test(l) && !/^[0-9০-৯]{1,3}$/.test(l)
        && !/^(?:mcq|written)\s+question\s+bank$/i.test(l) && !/^total\s+\d+/i.test(l));
    }
    function normalizeQuestionForDedup(value) {
      return String(value || '').normalize('NFC').toLowerCase().replace(/[^\p{L}\p{M}\p{N}+#]+/gu, ' ').trim();
    }
    // MCQ = question + options (option order does not matter). Written = question only.
    function dedupKey(kind, r) {
      const q = normalizeQuestionForDedup(r.question);
      if (!q || kind !== 'mcq') return q;
      return q + '|' + [r.optA, r.optB, r.optC, r.optD].map(normalizeQuestionForDedup).sort().join('|');
    }
    function normalizeChapterLabel(value) {
      return normalizeQuestionForDedup(String(value || '').replace(/^\s*(?:chapter\s*)?\d{1,3}\s*[.)\-:]\s*/i, '').replace(/&/g, 'and'));
    }
    function detectChapterHeading(line, names) {
      const bare = line.replace(/^(?:chapter|অধ্যা\S*)\s*[0-9০-৯]*\s*[:.)\-–]?\s*/i, '');
      const found = [line, bare].map(normalizeChapterLabel).filter(Boolean);
      const saved = names.find(n => { const k = normalizeChapterLabel(n); return k && found.includes(k); });
      if (saved) return saved;
      if (/^(?:chapter\s*[0-9]+|অধ্যা\S*\s*[0-9০-৯]+)(?:\s*[:.\-–]|\s*$)/i.test(line)) return bare || line;
      return '';
    }
    // Splits "A) x  B) y  C) z" into question text before it and the options.
    function splitOptions(line) {
      const re = /(^|\s)([✓✔√☑*]\s*)?(?:\(([A-Da-dকখগঘ])\)|([A-Da-dকখগঘ])\s*[)\]}.।](?![A-Za-z]\.))\s*/g;
      const marks = [...line.matchAll(re)].map(m => ({ start: m.index, end: m.index + m[0].length, key: toLetter(m[3] || m[4]), tick: !!m[2] }));
      const first = marks.findIndex((m, i) => m.start === 0 || (m.key === 'A' && marks[i + 1]?.key === 'B'));
      if (first < 0) return null;
      const run = [marks[first]];
      for (const m of marks.slice(first + 1)) if (m.key.charCodeAt(0) === run.at(-1).key.charCodeAt(0) + 1) run.push(m);
      return { before: line.slice(0, run[0].start).trim(), options: run.map((m, i) => ({ key: m.key, tick: m.tick, text: line.slice(m.end, run[i + 1]?.start ?? line.length).trim() })) };
    }
    function answerLetter(text, row) {
      text = String(text).replace(/^\s*(?:is\b|option\b|অপশন)\s*[:\-]?\s*/i, '').replace(/^(?:option\b|অপশন)\s*/i, '');
      const m = text.match(/^[(\[]?\s*([A-Da-dকখগঘ])(?![\p{L}\p{M}])/u);
      if (m) return toLetter(m[1]);
      const t = normalizeQuestionForDedup(text);
      return (t && ['A', 'B', 'C', 'D'].find(k => normalizeQuestionForDedup(row['opt' + k]) === t)) || '';
    }
    function parseMcqPdfText(raw, chapterNames = [], defaultChapter = '') {
      const rows = []; let cur = null, chapter = defaultChapter, last = '', inKey = false, keyStart = 0;
      const clean = s => String(s).replace(/[\uE001\uE002]/g, '').trim();
      const flush = () => {
        if (cur && cur.question && (cur.optA || cur.optB)) {
          // Priority: written "Answer:" line, then tick, colour/highlight, bold (only if exactly one option has it).
          for (const kind of ['tick', 'colour', 'bold']) {
            const hit = ['A', 'B', 'C', 'D'].filter(k => cur.marks[k]?.[kind]);
            if (!cur.correct && hit.length === 1) cur.correct = hit[0];
          }
          ['question', 'optA', 'optB', 'optC', 'optD'].forEach(f => { cur[f] = clean(cur[f]); });
          delete cur.marks; rows.push(cur);
        }
        cur = null; last = '';
      };
      for (let line of toLines(raw)) {
        if (KEY_HEAD.test(line)) { flush(); inKey = true; continue; }
        // A line holding only "1. B  2. C" is an answer table even without a heading.
        if (!inKey && /^(?:[0-9০-৯]{1,4}\s*[.):\-=]?\s*[(\[]?[A-Da-dকখগঘ][)\]]?[\s,;|]*)+$/.test(line)) { flush(); inKey = true; }
        if (inKey) {
          const pairs = [...line.matchAll(/([0-9০-৯]{1,4})\s*[.):।\-=]*\s*[(\[]?([A-Da-dকখগঘ])[)\]]?(?![\p{L}\p{M}\p{N}])/gu)];
          if (pairs.length) { pairs.forEach(p => { const r = rows.slice(keyStart).find(x => x.no === toNumber(p[1]) && !x.correct); if (r) r.correct = toLetter(p[2]); }); continue; }
          inKey = false; keyStart = rows.length;
        }
        const isOption = /^[✓✔√☑*\s]*(?:\([A-Da-dকখগঘ]\)|[A-Da-dকখগঘ]\s*[)\]}.।])/.test(line);
        const heading = !isOption && detectChapterHeading(line, chapterNames);
        if (heading) { flush(); chapter = heading; continue; }
        let inlineAns = '';
        line = line.replace(/[(\[]\s*((?:correct\s*answer|answer|ans|উত্তর)(?![\p{L}])[^)\]]*[)]?)[\])]/iu, ' $1').trim();
        const tail = !ANS_LINE.test(line) && line.match(/^(.+?)\s+(?:correct\s*answer|answer|ans|উত্তর)\s*[:：\-=ঃ.]\s*(.+)$/i);
        if (tail) { line = tail[1]; inlineAns = tail[2]; }
        const ans = line.match(ANS_LINE);
        if (!ans && cur) { const bare = line.match(/^(.+?)\s+(?:answer|ans|উত্তর)\s*[(\[]?([A-Da-dকখগঘ])[)\]]?$/i); if (bare) { line = bare[1]; inlineAns = bare[2]; } }
        if (ans && cur) { cur.correct = answerLetter(ans[1], cur) || cur.correct; last = 'ans'; continue; }
        const q = line.match(Q_RE);
        if (q) { flush(); cur = { no: toNumber(q[1]), question: '', optA: '', optB: '', optC: '', optD: '', correct: '', chapter, marks: {} }; line = q[2]; last = 'question'; }
        if (cur) {
          const split = splitOptions(line);
          if (split) {
            if (split.before) cur.question = (cur.question + ' ' + split.before).trim();
            split.options.forEach(o => {
              let text = o.text;
              const mark = { colour: text.includes('\uE001'), bold: text.includes('\uE002') };
              text = text.replace(/[\uE001\uE002]/g, '').trim();
              mark.tick = o.tick || /[✓✔√☑*]\s*$/.test(text);
              cur.marks[o.key] = mark;
              text = text.replace(/\s*[✓✔√☑*]+$/, '');
              cur['opt' + o.key] = text; last = o.key;
            });
          } else if (last === 'question') cur.question = (cur.question + ' ' + line).trim();
          else if (last && last !== 'ans') cur['opt' + last] += ' ' + line;
          if (inlineAns) { cur.correct = answerLetter(inlineAns, cur) || cur.correct; last = 'ans'; }
        }
      }
      flush(); return rows;
    }
    function parseWrittenPdfText(raw, chapterNames = [], defaultChapter = '') {
      const rows = []; let cur = null, inAnswer = false, chapter = defaultChapter;
      const flush = () => { if (cur && cur.question) rows.push(cur); cur = null; inAnswer = false; };
      for (let line of toLines(raw)) {
        const heading = detectChapterHeading(line, chapterNames);
        if (heading) { flush(); chapter = heading; continue; }
        const q = line.match(Q_RE);
        const asks = q && (/[?？]$/.test(line) || /^(?:what|why|how|define|describe|explain|write|list|state)\b/i.test(q[2]));
        // Numbered points inside an answer (1. 2. 3.) stay part of that answer.
        const isNext = q && (!cur || !inAnswer || asks || (toNumber(q[1]) === cur.no + 1 && toNumber(q[1]) !== cur.sub + 1));
        if (q && !isNext) cur.sub = toNumber(q[1]);
        if (isNext) { flush(); cur = { no: toNumber(q[1]), question: '', answer: '', chapter }; line = q[2]; }
        if (!cur) continue;
        const ans = line.match(ANS_LINE);
        if (ans) { inAnswer = true; line = ans[1]; }
        else if (!inAnswer) {
          const tail = line.match(/^(.+?)\s+(?:answer|ans|উত্তর)\s*[:：\-=ঃ]\s*(.*)$/i);
          if (tail) { cur.question = (cur.question + ' ' + tail[1]).trim(); inAnswer = true; line = tail[2]; }
        }
        if (inAnswer) cur.answer = (cur.answer + ' ' + line).trim();
        else {
          cur.question = (cur.question + ' ' + line).trim();
          if (/[?？]$/.test(line)) inAnswer = true;
        }
      }
      flush(); return rows;
    }
    // ===== END PARSER =====

    const app = initializeApp({
      apiKey: "AIzaSyBFqcV_3i47Nb5tOgjLtqQ2KO0EciKWtvk",
      authDomain: "ttc-practice-exam.firebaseapp.com",
      projectId: "ttc-practice-exam",
      storageBucket: "ttc-practice-exam.firebasestorage.app",
      messagingSenderId: "240075413827",
      appId: "1:240075413827:web:df4b2934323b187628b7f6"
    });
    const auth = getAuth(app);
    const db = getFirestore(app);

    function esc(str) {
      return String(str || '').replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&#39;");
    }

    function showStatus(msg, isError = true, boxId = 'statusMessage') {
      const box = document.getElementById(boxId);
      if (!box) { console.error('Status element not found:', boxId, msg); return; }
      box.style.display = 'block';
      box.style.backgroundColor = isError ? '#fee2e2' : '#dcfce7';
      box.style.color = isError ? '#991b1b' : '#166534';
      box.innerText = msg;
    }

    window.getPracticeExamMode = () => practiceExamMode;
    window.loadChapterOrders = async (course) => {
      const od = await getDoc(doc(db, 'chapter_orders', course.replace(/[^a-zA-Z0-9]/g, '_')));
      window._chapterOrders = od.exists() && od.data().orders ? od.data().orders : {};
    };

    window.verifyAdminAccess = async () => {
      const user = auth.currentUser || currentAuthUser;
      if (!user) return false;
      const snap = await getDoc(doc(db, "admins", user.uid));
      return snap.exists();
    };

    window.sendResetPassword = async () => {
      const email = document.getElementById('loginEmail').value.trim();
      if (!email) return showStatus("Enter your Gmail first, then click Forgot Password.", true);
      try {
        await sendPasswordResetEmail(auth, email);
        showStatus("Password reset link sent to " + email, false);
      } catch (err) {
        showStatus(err.message, true);
      }
    };

    function getSubsForSection(course, sectionName) {
      const c = (course || '').trim().toLowerCase();
      const s = (sectionName || '').trim().toLowerCase();
      const list = [];
      courseSections.forEach(sec => {
        const sameCourse = !c || (sec.course || '').trim().toLowerCase() === c;
        const sameSec = !s || (sec.name || '').trim().toLowerCase() === s;
        if (sameCourse && sameSec && Array.isArray(sec.subCategories)) {
          sec.subCategories.forEach(sub => { if (sub && !list.includes(sub)) list.push(sub); });
        }
      });
      return list;
    }

    function fillSelectOptions(selectId, items, placeholder) {
      const sel = document.getElementById(selectId);
      if (!sel) return;
      const cur = sel.value;
      sel.innerHTML = `<option value="">${esc(placeholder)}</option>` + items.map(x => `<option value="${esc(x)}">${esc(x)}</option>`).join('');
      if (items.includes(cur)) sel.value = cur;
    }

    window.refreshAdminDropdowns = () => {
      const qCourse = document.getElementById('qCourse')?.value || currentStudentProfile?.tradeCourse || '';
      const qSubs = [
        ...getSubsForSection(qCourse, 'MCQ Question Bank'),
        ...getSubsForSection(qCourse, 'Practice Exam'),
        ...allCourseQuestions.map(q => (q.chapter || '').trim()).filter(Boolean),
        ...(window._chapterCatalog || []).filter(c => ['mcq','practice-mcq'].includes(c.type)).map(c => c.name)
      ];
      fillSelectOptions('qChapterSelect', [...new Set(qSubs)], '-- Select MCQ Bank Chapter --');

      const wCourse = document.getElementById('wCourse')?.value || currentStudentProfile?.tradeCourse || '';
      const wSection = document.getElementById('wSection')?.value || 'Written Question Bank';
      const wSubs = [
        ...getSubsForSection(wCourse, wSection),
        ...getSubsForSection(wCourse, 'Written Question Bank'),
        ...allCourseWritten.map(w => (w.chapter || '').trim()).filter(Boolean),
        ...(window._chapterCatalog || []).filter(c => ['written','practice-written'].includes(c.type)).map(c => c.name)
      ];
      fillSelectOptions('wChapterSelect', [...new Set(wSubs)], '-- Select Written Chapter --');

      const matCourse = document.getElementById('matCourse')?.value || currentStudentProfile?.tradeCourse || '';
      const matSection = document.getElementById('matSection')?.value || 'Modules';
      const matSubs = [...new Set([...getSubsForSection(matCourse, matSection), ...(window._chapterCatalog || []).filter(c => c.type === 'materials').map(c => c.name)])];
      fillSelectOptions('matSubSelect', matSubs, '-- Select Sub-section --');

      const chDl = document.getElementById('chapterOptions');
      if (chDl) {
        const allCh = [...new Set([...qSubs, ...wSubs, ...matSubs])];
        chDl.innerHTML = allCh.map(c => `<option value="${esc(c)}">`).join('');
      }
    };

    function renderCustomSectionsForPanels() {
      const map = [
        { target: "Practice Exam", el: "quizCustomSectionsGrid" },
        { target: "Revise Your Wrong Answers", el: "wrongCustomSectionsGrid" },
        { target: "My Score", el: "resultsCustomSectionsGrid" },
        { target: "Leaderboard", el: "leaderboardCustomSectionsGrid" }
      ];
      map.forEach(({ target, el }) => {
        const secs = courseSections.filter(s => (s.targetArea || "Study Materials") === target);
        const box = document.getElementById(el);
        if (!box) return;
        box.innerHTML = secs.map(s => `<span class="section-card">${esc(s.name)}</span>`).join('');
      });

      const dl = document.getElementById('sectionNameOptions');
      const defaults = ["Modules", "MCQ Question Bank", "Written Question Bank", "Practice Exam"];
      const allNames = [...new Set([...defaults, ...courseSections.map(s => s.name)])];
      dl.innerHTML = allNames.map(n => `<option value="${esc(n)}">`).join('');
      window.refreshAdminDropdowns();
    }

      function renderMaterialSections() {
     const defaults = [
       { name: "Modules", subCategories: [], targetArea: "Study Materials" },
       { name: "MCQ Question Bank", subCategories: [], targetArea: "Study Materials" },
       { name: "Written Question Bank", subCategories: [], targetArea: "Study Materials" }
      ];
    const merged = [...defaults];
    courseSections.forEach(s => {
    if ((s.targetArea || "Study Materials") === "Study Materials") {
      const idx = merged.findIndex(m => m.name.toLowerCase() === s.name.toLowerCase());
      if (idx >= 0) merged[idx] = s;
      else merged.push(s);
    }
  });

  const secGrid = document.getElementById('materialSectionsGrid');
  const bar = document.getElementById('subSectionFilterBar');
  const mainTitle = document.getElementById('notesMainTitle');
  const subHeader = document.getElementById('notesSubHeader');

  secGrid.innerHTML = merged.map(sec => {
    const active = activeSectionName === sec.name ? "active" : "";
    return `<button type="button" class="section-card ${active}" data-action="select-mat-section" data-section="${esc(sec.name)}">${esc(sec.name)}</button>`;
  }).join('');

  const cur = merged.find(s => s.name === activeSectionName) || defaults[0];
  const secLower = activeSectionName.toLowerCase();
  const isMcqBank = secLower.includes("mcq question bank");
  const isWrittenBank = secLower.includes("written question bank");
  const isBank = isMcqBank || isWrittenBank;

  if (isBank && activeBankChapterOpen) {
    secGrid.style.display = 'none';
    bar.style.display = 'none';
    mainTitle.textContent = activeSubFilter === 'ALL' ? 'Full Question Bank' : activeSubFilter;
    subHeader.style.display = 'none';
  } else {
    secGrid.style.display = 'flex';
    mainTitle.textContent = 'Study Materials & Resource Hub';
    subHeader.style.display = 'block';
  }

  if (isBank && !activeBankChapterOpen) {
    const sourceItems = isMcqBank ? allCourseQuestions : allCourseWritten;
    const bankType = isMcqBank ? 'mcq' : 'written';
    const practiceType = isMcqBank ? 'practice-mcq' : 'practice-written';
    const chaptersFromItems = sourceItems.map(item => String(item.chapter || '').trim()).filter(Boolean);
    const catalogNames = (window._chapterCatalog || [])
      .filter(item => item.type === bankType || item.type === practiceType)
      .map(item => String(item.name || '').trim()).filter(Boolean);
    const sectionNames = getSubsForSection(currentStudentProfile?.tradeCourse || document.getElementById('previewCourseSelect')?.value || '', isMcqBank ? 'MCQ Question Bank' : 'Written Question Bank');
    const order = (window._chapterOrders || {})[bankType] || (window._chapterOrders || {})[practiceType] || [];
    const allNames = [...new Set([...sectionNames, ...catalogNames, ...chaptersFromItems])];
    const chapterList = [...order.filter(name => allNames.includes(name)), ...allNames.filter(name => !order.includes(name))];

    bar.style.display = 'block';
    bar.className = 'chapter-list-vertical';
    bar.innerHTML =
      chapterList.map((ch, idx) =>
        `<button type="button" class="chapter-row-btn ${activeSubFilter === ch ? 'active' : ''}" data-action="set-sub-filter" data-filter="${esc(ch)}"><span>${idx + 1}. ${esc(ch)}</span><span>→</span></button>`
      ).join('') +
      `<button type="button" class="chapter-row-btn chapter-combined-btn" data-action="set-sub-filter" data-filter="ALL"><span>Full Question Bank</span><span>→</span></button>`;
  } else if (!isBank && cur.subCategories && cur.subCategories.length) {
    bar.style.display = 'block';
    bar.className = 'chapter-list-vertical';
    bar.innerHTML =
      cur.subCategories.map(s =>
        `<button type="button" class="chapter-row-btn ${activeSubFilter === s ? 'active' : ''}" data-action="set-sub-filter" data-filter="${esc(s)}"><span>${esc(s)}</span><span>→</span></button>`
      ).join('') +
      `<button type="button" class="chapter-row-btn chapter-combined-btn ${activeSubFilter === 'ALL' ? 'active' : ''}" data-action="set-sub-filter" data-filter="ALL"><span>Full Question Bank</span><span>→</span></button>`;
    } else if (!isBank) {
      bar.style.display = 'none';
    }

    renderMaterialsList();
   }
 

    function renderMaterialsList() {
     const box = document.getElementById('materialsContainer');
     const secLower = activeSectionName.toLowerCase();
     const isMcqBank = secLower.includes("mcq question bank");
     const isWrittenBank = secLower.includes("written question bank");

     if (isMcqBank) {
       if (!activeBankChapterOpen) { box.innerHTML = ""; return; }
       let bankQs = allCourseQuestions.filter(q => (q.target || "Both (Practice Exam & MCQ Bank)") !== "Practice Exam Only");
       if (activeSubFilter !== "ALL") {
        bankQs = bankQs.filter(q => (q.chapter || "General Chapter").trim() === activeSubFilter);
     }
     const qHtml = bankQs.map((q, i) => `
        <div class="list-card" style="display:block;">
          <h4>${i + 1}. ${esc(q.question)}</h4>
          <div class="mcq-opts-grid">
          <div>A) ${esc(q.optA)}</div>
          <div>B) ${esc(q.optB)}</div>
          <div>C) ${esc(q.optC)}</div>
          <div>D) ${esc(q.optD)}</div>
        </div>
        <div class="mcq-ans-bottom">Answer: ${esc(q.correct)}</div>
      </div>
    `).join('');
    const matItems = courseMaterials.filter(m => (m.section || "Modules") === activeSectionName);
    box.innerHTML = renderPdfItemsHtml(matItems) + (qHtml || `<p style="color:#64748b; font-size:13px;">No MCQs in this chapter yet.</p>`);
    return;
  }

   if (isWrittenBank) {
     if (!activeBankChapterOpen) { box.innerHTML = ""; return; }
     let wList = allCourseWritten;
     if (activeSubFilter !== "ALL") {
       wList = wList.filter(w => (w.chapter || "General Chapter").trim() === activeSubFilter);
     }
     const wHtml = wList.map((w, i) => `
       <div class="list-card" style="display:block;">
         <h4>${i + 1}. ${esc(w.question)}</h4>
         <p style="font-size:12.5px; color:#14532d; margin-top:6px;"><strong>Answer:</strong> ${esc(w.answer)}</p>
       </div>`).join('');
      const matItems = courseMaterials.filter(m => (m.section || "Modules") === activeSectionName);
      box.innerHTML = renderPdfItemsHtml(matItems) + (wHtml || `<p style="color:#64748b; font-size:13px;">No written questions in this chapter yet.</p>`);
      return;
    }

      const items = courseMaterials.filter(m => (m.section || "Modules") === activeSectionName && (activeSubFilter === "ALL" || (m.subCategory || "") === activeSubFilter));
      if (!items.length) { box.innerHTML = `<p style="color:#64748b; font-size:13px;">No items in ${esc(activeSectionName)}.</p>`; return; }
      box.innerHTML = renderPdfItemsHtml(items);
   }

    function renderPdfItemsHtml(items) {
      return items.map((m, idx) => {
        const pdfId = m.id || `pdf_${idx}_${Date.now()}`;
        pdfRegistry.set(pdfId, { title: m.title || "PDF", link: m.link || "" });
        const srcHtml = m.source ? `<span class="source-note">Source / Collected from: ${esc(m.source)}</span>` : "";
        const btns = `<div class="btn-group"><button type="button" class="action-btn" data-action="open-pdf" data-pdf-id="${esc(pdfId)}">Open File</button><a href="${esc(getDriveDownload(m.link))}" target="_blank" rel="noopener noreferrer" class="secondary-btn">Download File</a></div>`;
        return `<div class="list-card"><div><h4>${esc(m.title)}</h4><span>${esc(m.section || "Modules")}${m.subCategory ? " • " + esc(m.subCategory) : ""}</span>${srcHtml}</div>${btns}</div>`;
      }).join('');
    }

  window.selectMaterialSection = (s) => {
  activeSectionName = s;
  activeSubFilter = "ALL";
  activeBankChapterOpen = false;
  closePdfViewer();
  renderMaterialSections();
};
window.setSubFilter = (s) => {
  activeSubFilter = s;
  const secLower = activeSectionName.toLowerCase();
  if (secLower.includes("mcq question bank") || secLower.includes("written question bank")) {
    activeBankChapterOpen = true;
  }
  renderMaterialSections();
};
window.closeBankChapterView = () => {
  activeBankChapterOpen = false;
  renderMaterialSections();
};

   let practiceExamMode = null; // null | 'mcq_chapters' | 'written_chapters' | 'combined_mcq' | 'combined_written' | 'custom' | 'wrong_review'
let practiceExamChapterOpen = false;
let practiceSelectedChapter = "";
let practiceSelectedType = "mcq";

function shuffleArray(arr) {
  const copy = [...arr];
  for (let i = copy.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [copy[i], copy[j]] = [copy[j], copy[i]];
  }
  return copy;
}

window.openPracticeExamMode = (mode) => {
  practiceExamMode = mode;
  practiceExamChapterOpen = false;
  practiceSelectedChapter = "";
  window.renderPracticeExamArea();
};

window.openPracticeChapterExam = (type, chapterName) => {
  try { chapterName = decodeURIComponent(chapterName); } catch (_) {}
  const qs = chapterQuestions(type, chapterName);
  if (!qs.length) return alert(`"${chapterName}" chapter e kono proshno nei.`);
  practiceExamMode = 'setup';
  practiceSelectedType = type;
  practiceSelectedChapter = chapterName;
  window.renderPracticeExamArea();
};
function chapterQuestions(type, chapter) {
  const pool = type === 'written' ? allCourseWritten : allCourseQuestions.filter(q => (q.target || 'Both (Practice Exam & MCQ Bank)') !== 'MCQ Question Bank Only');
  return pool.filter(q => (q.chapter || 'General Chapter').trim() === chapter.trim());
}
window.startChapterExam = () => {
  if (isGuest) return window.exitGuestPreviewToSignup();
  const qs = chapterQuestions(practiceSelectedType, practiceSelectedChapter);
  const count = Math.min(qs.length, Math.max(1, parseInt(document.getElementById('setupCount').value, 10) || qs.length));
  const minutes = Math.min(600, Math.max(1, parseInt(document.getElementById('setupMinutes').value, 10) || count));
  const picked = count < qs.length ? shuffleArray(qs).slice(0, count) : qs;
  const written = practiceSelectedType === 'written';
  launchExamUI(written ? `Written: ${practiceSelectedChapter}` : practiceSelectedChapter, picked, minutes, written ? 'written_chapter' : 'chapter');
};

window.syncCustomTime = () => {
  const n = id => Math.max(0, parseInt(document.getElementById(id)?.value, 10) || 0);
  document.getElementById('customExamTimer2').value = Math.min(600, Math.max(1, n('customMcqCount2') + n('customWrittenCount2')));
};
window.renderPracticeExamArea = () => {
  const box = document.getElementById('chaptersContainer'); if (!box) return;
  const mcqPool = (allCourseQuestions || []).filter(q => (q.target || 'Both (Practice Exam & MCQ Bank)') !== 'MCQ Question Bank Only');
  const writtenPool = allCourseWritten || [];
  const getChapters = (items, type) => {
    const bankType = type === 'practice-mcq' ? 'mcq' : 'written';
    const namesFromData = items.map(x => String(x.chapter || '').trim()).filter(x => x && !/^uncategorized$/i.test(x));
    const catalogNames = (window._chapterCatalog || [])
      .filter(x => x.type === type || x.type === bankType)
      .map(x => String(x.name || '').trim()).filter(Boolean);
    const course = currentStudentProfile?.tradeCourse || document.getElementById('previewCourseSelect')?.value || '';
    const sectionNames = getSubsForSection(course, type === 'practice-mcq' ? 'MCQ Question Bank' : 'Written Question Bank');
    const names = [...new Set([...sectionNames, ...catalogNames, ...namesFromData])];
    const orders = window._chapterOrders || {};
    const order = orders[type] || orders[bankType] || (type === 'practice-mcq' ? orderedChapters : []);
    return [...order.filter(x => names.includes(x)), ...names.filter(x => !order.includes(x))];
  };
  const mcqChapters = getChapters(mcqPool, 'practice-mcq');
  const writtenChapters = getChapters(writtenPool, 'practice-written');
  if (!practiceExamMode) {
    box.innerHTML = `<div class="exam-hub-vertical">
      ${[
        ['mcq_chapters','MCQ Exam','Full MCQ Question Bank + chapter-wise MCQ exams'],
        ['written_chapters','Written Exam','Full Written Question Bank + chapter-wise written exams'],
        ['combined_exam','Combined Exam','20 MCQs + 10 written questions in one exam'],
        ['custom','Custom Exam','Choose MCQ/Written chapters and question counts'],
        ['wrong_review','Review Incorrect Answers','Retry questions answered incorrectly']
      ].map(([mode,title,sub])=>`<button type="button" class="exam-hub-card" onclick="window.openPracticeExamMode('${mode}')"><div><div class="exam-hub-title">${title}</div><div class="exam-hub-sub">${sub}</div></div><span>→</span></button>`).join('')}
    </div>`; return;
  }
  const back = '';
  if (practiceExamMode === 'setup') {
    const total = chapterQuestions(practiceSelectedType, practiceSelectedChapter).length;
    box.innerHTML = `<h3>${esc(practiceSelectedChapter)}</h3><div class="list-card" style="display:block">
      <p>${practiceSelectedType === 'written' ? 'Written' : 'MCQ'} exam. Total proshno: <strong>${total}</strong></p>
      <div class="form-row"><div class="form-group"><label>Proshner songkha</label><input id="setupCount" type="number" min="1" max="${total}" value="${total}" oninput="document.getElementById('setupMinutes').value = Math.max(1, Math.min(${total}, Number(this.value) || 1))"></div>
      <div class="form-group"><label>Time (minute)</label><input id="setupMinutes" type="number" min="1" max="600" value="${total}"></div></div>
      <button type="button" class="submit-btn" onclick="window.startChapterExam()">Start Exam</button></div>${isGuest ? `<p style="margin:12px 0">Preview. Create an account to answer these questions.</p>${window.guestCards(chapterQuestions(practiceSelectedType, practiceSelectedChapter), practiceSelectedType === 'written')}` : ''}`;
    return;
  }
  if (practiceExamMode === 'mcq_chapters' || practiceExamMode === 'written_chapters') {
    const isWritten = practiceExamMode === 'written_chapters'; const pool = isWritten ? writtenPool : mcqPool; const chapters = isWritten ? writtenChapters : mcqChapters;
    const fullCount = pool.length;
    const chapterButtons = chapters.map((ch,i) => {
      const safeType = isWritten ? 'written' : 'mcq';
      const encodedChapter = encodeURIComponent(ch).replace(/'/g, '%27');
      return `<button class="exam-hub-card" onclick="window.openPracticeChapterExam('${safeType}', '${encodedChapter}')"><div class="exam-hub-title">${i+1}. ${esc(ch)}</div><span>Start →</span></button>`;
    }).join('');
    const fullButton = `<button class="exam-hub-card" onclick="${isWritten?'window.startFullWrittenBank()':'window.startCustomMcqBank()'}"><div><div class="exam-hub-title">Full ${isWritten?'Written':'MCQ'} Question Bank Exam</div><div class="exam-hub-sub">${fullCount} questions • all chapters</div></div><span>Start →</span></button>`;
    box.innerHTML = back + `<h3>${isWritten?'Written Exam':'MCQ Exam'}</h3><div class="exam-hub-vertical">${fullButton}${chapterButtons}</div>`;
    return;
  }
  if (practiceExamMode === 'combined_exam') {
    box.innerHTML = back + `<h3>Combined Exam</h3><div class="list-card" style="display:block"><p>20 MCQ questions + 10 Written questions (30 total).</p><button class="primary-btn" onclick="window.startCombinedExam()">Start Combined Exam</button></div>`; return;
  }
  if (practiceExamMode === 'custom') {
    box.innerHTML = back + `<h3>Custom Exam</h3><div class="list-card" style="display:block">
      <div class="form-row"><div class="form-group"><label>MCQ count</label><input id="customMcqCount2" oninput="window.syncCustomTime()" type="number" min="0" max="200" value="20"></div><div class="form-group"><label>Written count</label><input id="customWrittenCount2" oninput="window.syncCustomTime()" type="number" min="0" max="200" value="10"></div><div class="form-group"><label>Timer (minutes)</label><input id="customExamTimer2" type="number" min="1" max="600" value="30"></div></div>
      <strong>MCQ Chapters</strong>${mcqChapters.map(ch=>`<label style="display:block"><input type="checkbox" class="custom-mcq-ch" value="${esc(ch)}" checked> ${esc(ch)}</label>`).join('')}
      <strong style="display:block;margin-top:12px">Written Chapters</strong>${writtenChapters.map(ch=>`<label style="display:block"><input type="checkbox" class="custom-written-ch" value="${esc(ch)}" checked> ${esc(ch)}</label>`).join('')}
      <button class="primary-btn" style="margin-top:12px" onclick="window.launchCustomPracticeExam()">Start Custom Exam</button></div>`; return;
  }
  const wrongList = wrongQuestions();
  box.innerHTML = back + `<div class="list-card" style="display:block"><p>Saved Incorrect Questions: <strong>${wrongList.length}</strong></p><button class="primary-btn" ${wrongList.length?'':'disabled'} onclick="window.startWrongAnswersExam()">Start Review Exam</button></div>`;
};

    window.loadCourseContent = async (courseName) => {
      if (!courseName) return;
      const chapContainer = document.getElementById('chaptersContainer');
      document.getElementById('notesSubHeader').innerText = "Modules, Question Banks & PDF Notes for " + courseName;

      try {
        const secSnap = await getDocs(query(collection(db, "study_sections"), where("course", "==", courseName)));
        courseSections = []; secSnap.forEach(d => courseSections.push({ id: d.id, ...d.data() }));
        renderCustomSectionsForPanels();

        const matSnap = await getDocs(query(collection(db, "study_materials"), where("course", "==", courseName)));
        courseMaterials = []; matSnap.forEach(d => courseMaterials.push({ id: d.id, ...d.data() }));

        const qSnap = await getDocs(query(collection(db, "questions"), where("course", "==", courseName)));
        allCourseQuestions = []; const chapterMap = {};
        qSnap.forEach(d => {
          const data = { id: d.id, ...d.data() }; allCourseQuestions.push(data);
          if ((data.target || "Both (Practice Exam & MCQ Bank)") !== "MCQ Question Bank Only") {
            const ch = (data.chapter || "General Chapter").trim();
            (chapterMap[ch] = chapterMap[ch] || []).push(data);
          }
        });

        const wSnap = await getDocs(query(collection(db, "written_questions"), where("course", "==", courseName)));
        allCourseWritten = [];
        wSnap.forEach(d => allCourseWritten.push({ id: d.id, ...d.data() }));

        const stableCreatedSort = (a, b) => (Number(a.createdAt) || 0) - (Number(b.createdAt) || 0);
        allCourseQuestions.sort(stableCreatedSort);
        allCourseWritten.sort(stableCreatedSort);
        courseMaterials.sort(stableCreatedSort);
        const chapterCatalogSnap = await getDocs(query(collection(db, "chapter_catalog"), where("course", "==", courseName)));
        window._chapterCatalog = [];
        chapterCatalogSnap.forEach(d => window._chapterCatalog.push({ id: d.id, ...d.data() }));
        renderMaterialSections();
        window.refreshAdminDropdowns();

        const orderDoc = await getDoc(doc(db, "chapter_orders", courseName.replace(/[^a-zA-Z0-9]/g, "_")));
        const saved = orderDoc.exists() && orderDoc.data().orders ? orderDoc.data().orders : {};
        window._chapterOrders = saved;
        orderedChapters = Array.isArray(saved['practice-mcq']) ? saved['practice-mcq'] : (Array.isArray(saved.mcq) ? saved.mcq : []);

        if (currentStudentProfile) {
          const progDoc = await getDoc(doc(db, "students", currentStudentProfile.uid, "mixed_progress", `${currentStudentProfile.uid}_${courseName.replace(/[^a-zA-Z0-9]/g, "_")}`));
          seenMixedQuestionIds = new Set(progDoc.exists() && Array.isArray(progDoc.data().seenIds) ? progDoc.data().seenIds : []);
        }

        window.renderPracticeExamArea();
        if (!isGuest) await loadLeaderboard(courseName);
      } catch (err) {
        chapContainer.innerHTML = `<p style="color:#dc2626; font-size:13px;">Could not load course content: ${esc(err.message || err)}</p>`;
      }
    };

    function enableDragReorder(container, itemSelector, onChange) {
      let dragged = null;
      container.querySelectorAll(itemSelector).forEach(el => {
        el.addEventListener('dragstart', (e) => {
          e.stopPropagation();
          dragged = el;
          el.classList.add('dragging');
        });
        el.addEventListener('dragend', (e) => {
          e.stopPropagation();
          el.classList.remove('dragging');
          dragged = null;
          if (onChange) onChange();
        });
        el.addEventListener('dragover', (e) => {
          e.preventDefault();
          e.stopPropagation();
          if (!dragged || dragged === el || dragged.parentElement !== el.parentElement) return;
          const rect = el.getBoundingClientRect();
          const after = (e.clientY - rect.top) / rect.height > 0.5;
          el.parentElement.insertBefore(dragged, after ? el.nextSibling : el);
        });
      });
    }

    function chapterTypeConfig() {
      const type = document.getElementById('chapterManageType')?.value || 'materials';
      const configs = {
        materials: { collection: 'study_materials', field: 'subCategory', bank: 'materials' },
        mcq: { collection: 'questions', field: 'chapter', bank: 'mcq' },
        written: { collection: 'written_questions', field: 'chapter', bank: 'written' },
        'practice-mcq': { collection: 'questions', field: 'chapter', bank: 'practice-mcq' },
        'practice-written': { collection: 'written_questions', field: 'chapter', bank: 'practice-written' }
      };
      return { type, ...configs[type] };
    }
    function chapterItemsForType(type) {
      const cfg = chapterTypeConfig();
      const isPractice = type.startsWith('practice-');
      let source = type === 'materials' ? courseMaterials : (type.includes('written') ? allCourseWritten : allCourseQuestions);
      if (type === 'practice-mcq') source = allCourseQuestions.filter(q => (q.target || 'Both (Practice Exam & MCQ Bank)') !== 'MCQ Question Bank Only');
      if (type === 'mcq') source = allCourseQuestions.filter(q => (q.target || 'Both (Practice Exam & MCQ Bank)') !== 'Practice Exam Only');
      const field = type === 'materials' ? 'subCategory' : 'chapter';
      const fromData = source.map(x => String(x[field] || '').trim()).filter(Boolean);
      const fromCatalog = (window._chapterCatalog || []).filter(x => x.type === type || (type === 'mcq' && x.type === 'practice-mcq') || (type === 'written' && x.type === 'practice-written')).map(x => String(x.name || '').trim()).filter(Boolean);
      const orderDoc = window._chapterOrders || {};
      const ordered = Array.isArray(orderDoc[type]) ? orderDoc[type] : [];
      const unique = [...new Set([...fromCatalog, ...fromData])];
      return [...ordered.filter(x => unique.includes(x)), ...unique.filter(x => !ordered.includes(x))];
    }
    window.renderAdminChapterOrder = () => {
      const listEl = document.getElementById('adminChapterOrderList');
      if (!listEl) return;
      const { type } = chapterTypeConfig();
      const items = chapterItemsForType(type);
      listEl.innerHTML = items.length ? items.map((ch, i) => `
        <div class="draggable-item" draggable="true" data-ch="${esc(ch)}">
          <span class="chapter-order-label">#${i + 1} ${esc(ch)}</span>
          <span class="btn-group"><button type="button" class="ghost-btn" onclick="window.renameManagedChapter(this.closest('[data-ch]').dataset.ch)">Edit</button><button type="button" class="danger-btn" onclick="window.deleteManagedChapter(this.closest('[data-ch]').dataset.ch)">Delete</button>${type === 'materials' ? '' : `<button type="button" class="danger-btn" onclick="window.deleteChapterWithQuestions(this.closest('[data-ch]').dataset.ch)">Delete + Questions</button>`}<span class="drag-handle">☰</span></span>
        </div>`).join('') : '<p style="color:#64748b;">No chapters found for this category yet. Add a chapter above.</p>';
      enableDragReorder(listEl, '.draggable-item', () => {
        listEl.querySelectorAll('.draggable-item').forEach((el, idx) => { const label = el.querySelector('.chapter-order-label'); if (label) label.textContent = `#${idx + 1} ${el.dataset.ch}`; });
      });
    };
    window.saveChapterOrder = async () => {
      const course = currentStudentProfile?.tradeCourse || document.getElementById('secCourse')?.value || document.getElementById('previewCourseSelect')?.value;
      if (!course) return alert('Select or load a course first.');
      const { type } = chapterTypeConfig();
      const order = [...document.querySelectorAll('#adminChapterOrderList .draggable-item')].map(el => el.dataset.ch);
      const ref = doc(db, 'chapter_orders', course.replace(/[^a-zA-Z0-9]/g, '_'));
      const existing = await getDoc(ref);
      const orders = existing.exists() && existing.data().orders ? existing.data().orders : {};
      orders[type] = order;
      // Bank chapter order and its matching Practice Exam order always stay in sync.
      if (type === 'mcq' || type === 'practice-mcq') {
        orders.mcq = [...order];
        orders['practice-mcq'] = [...order];
      } else if (type === 'written' || type === 'practice-written') {
        orders.written = [...order];
        orders['practice-written'] = [...order];
      }
      await setDoc(ref, { course, orders }, { merge: true });
      window._chapterOrders = orders;
      if (type === 'mcq' || type === 'practice-mcq') orderedChapters = order;
      showStatus('Chapter order saved!', false, 'adminStatusMsg');
      window.renderPracticeExamArea();
      renderMaterialSections();
    };
    window.renameManagedChapter = async (oldName) => {
      const newName = prompt('New chapter name:', oldName);
      if (newName === null) return;
      const name = newName.trim(); if (!name) return alert('Chapter name cannot be empty.');
      if (name === oldName) return;
      const course = currentStudentProfile?.tradeCourse || document.getElementById('secCourse')?.value || document.getElementById('previewCourseSelect')?.value;
      if (!course) return alert('Select or load a course first.');
      const { type, collection: coll, field } = chapterTypeConfig();
      const snap = await getDocs(query(collection(db, coll), where('course', '==', course)));
      const batchUpdates = [];
      snap.forEach(d => { const data = d.data(); if (String(data[field] || '').trim() === oldName) batchUpdates.push(setDoc(doc(db, coll, d.id), { [field]: name }, { merge: true })); });
      await Promise.all(batchUpdates);
      const catSnap = await getDocs(query(collection(db, 'chapter_catalog'), where('course', '==', course)));
      const pairedType = type === 'mcq' ? 'practice-mcq' : type === 'practice-mcq' ? 'mcq' : type === 'written' ? 'practice-written' : type === 'practice-written' ? 'written' : null;
      const matches = []; catSnap.forEach(d => { const x=d.data(); if ((x.type===type || (pairedType && x.type===pairedType)) && x.name===oldName) matches.push(d.id); });
      await Promise.all(matches.map(id => setDoc(doc(db, 'chapter_catalog', id), { name }, { merge: true })));
      const orderRef = doc(db, 'chapter_orders', course.replace(/[^a-zA-Z0-9]/g, '_'));
      const od = await getDoc(orderRef); const orders = od.exists() && od.data().orders ? od.data().orders : {};
      for (const k of Object.keys(orders)) orders[k] = (orders[k] || []).map(x => x === oldName ? name : x);
      await setDoc(orderRef, { course, orders }, { merge: true }); window._chapterOrders = orders;
      await window.loadCourseContent(course); window.renderAdminChapterOrder();
      showStatus('Chapter renamed. Existing questions/materials were kept.', false, 'adminStatusMsg');
    };
    window.deleteChapterWithQuestions = async (name) => {
      const { type, collection: coll } = chapterTypeConfig();
      const course = currentStudentProfile?.tradeCourse || document.getElementById('secCourse')?.value || document.getElementById('previewCourseSelect')?.value;
      if (!course) return alert('Select or load a course first.');
      if (!confirm(`"${name}" chapter ar er SOB proshno sthayi vabe delete hobe. Nischit?`)) return;
      try {
        const kind = type.includes('written') ? 'written' : 'mcq';
        const same = v => String(v || '').trim() === name;
        const [qSnap, catSnap, secSnap] = await Promise.all([coll, 'chapter_catalog', 'study_sections'].map(n => getDocs(query(collection(db, n), where('course', '==', course)))));
        const refs = [];
        qSnap.forEach(d => { if (same(d.data().chapter)) refs.push(doc(db, coll, d.id)); });
        catSnap.forEach(d => { const x = d.data(); if (same(x.name) && [kind, 'practice-' + kind].includes(x.type)) refs.push(doc(db, 'chapter_catalog', d.id)); });
        for (let i = 0; i < refs.length; i += 450) { const batch = writeBatch(db); refs.slice(i, i + 450).forEach(r => batch.delete(r)); await batch.commit(); }
        for (const d of secSnap.docs) {
          const x = d.data(), subs = x.subCategories || [];
          if (String(x.name || '').toLowerCase().includes(kind) && subs.some(same)) await setDoc(doc(db, 'study_sections', d.id), { subCategories: subs.filter(s => !same(s)) }, { merge: true });
        }
        await window.loadCourseContent(course); window.renderAdminChapterOrder();
        showStatus('Chapter ar er proshno delete hoyeche.', false, 'adminStatusMsg');
      } catch (err) { showStatus('Delete failed: ' + (err.message || err), true, 'adminStatusMsg'); }
    };
    window.deleteManagedChapter = async (name) => {
      const { type } = chapterTypeConfig();
      if (!confirm(`Delete chapter label "${name}"? Questions and materials inside it will NOT be deleted; they will be moved to an uncategorized chapter. Continue?`)) return;
      const course = currentStudentProfile?.tradeCourse || document.getElementById('secCourse')?.value || document.getElementById('previewCourseSelect')?.value;
      if (!course) return alert('Select or load a course first.');
      const cfg = chapterTypeConfig();
      const snap = await getDocs(query(collection(db, cfg.collection), where('course', '==', course)));
      const updates = [];
      snap.forEach(d => { if (String(d.data()[cfg.field] || '').trim() === name) updates.push(setDoc(doc(db, cfg.collection, d.id), { [cfg.field]: 'Uncategorized' }, { merge: true })); });
      await Promise.all(updates);
      const catSnap = await getDocs(query(collection(db, 'chapter_catalog'), where('course', '==', course)));
      const pairedType = type === 'mcq' ? 'practice-mcq' : type === 'practice-mcq' ? 'mcq' : type === 'written' ? 'practice-written' : type === 'practice-written' ? 'written' : null;
      const ids=[]; catSnap.forEach(d=>{const x=d.data(); if((x.type===type || (pairedType && x.type===pairedType)) && x.name===name) ids.push(d.id);});
      await Promise.all(ids.map(id=>deleteDoc(doc(db,'chapter_catalog',id))));
      const orderRef=doc(db,'chapter_orders',course.replace(/[^a-zA-Z0-9]/g,'_')); const od=await getDoc(orderRef); const orders=od.exists()&&od.data().orders?od.data().orders:{};
      for(const k of Object.keys(orders)) orders[k]=(orders[k]||[]).filter(x=>x!==name);
      await setDoc(orderRef,{course,orders},{merge:true}); window._chapterOrders=orders;
      await window.loadCourseContent(course); window.renderAdminChapterOrder();
      showStatus('Chapter label removed. Its content was preserved under Uncategorized.', false, 'adminStatusMsg');
    };
    document.getElementById('chapterManagerForm')?.addEventListener('submit', async e => {
      e.preventDefault();
      const name = document.getElementById('chapterManagerName').value.trim();
      const course = currentStudentProfile?.tradeCourse || document.getElementById('secCourse')?.value || document.getElementById('previewCourseSelect')?.value;
      if (!course) return alert('Select or load a course first.');
      if (!name) return;
      const { type } = chapterTypeConfig();
      const exists = chapterItemsForType(type).some(x => x.toLowerCase() === name.toLowerCase());
      if (exists) return alert('This chapter already exists.');
      const pairedType = type === 'mcq' ? 'practice-mcq' : type === 'practice-mcq' ? 'mcq' : type === 'written' ? 'practice-written' : type === 'practice-written' ? 'written' : null;
      await addDoc(collection(db, 'chapter_catalog'), { course, type, name, createdAt: Date.now() });
      if (pairedType) {
        const pairedExists = (window._chapterCatalog || []).some(x => x.type === pairedType && String(x.name || '').trim().toLowerCase() === name.toLowerCase());
        if (!pairedExists) await addDoc(collection(db, 'chapter_catalog'), { course, type: pairedType, name, createdAt: Date.now() });
      }
      document.getElementById('chapterManagerName').value = '';
      const snap = await getDocs(query(collection(db, 'chapter_catalog'), where('course', '==', course)));
      window._chapterCatalog=[]; snap.forEach(d=>window._chapterCatalog.push({id:d.id,...d.data()}));
      window.renderAdminChapterOrder(); window.refreshAdminDropdowns(); window.renderPracticeExamArea(); renderMaterialSections(); showStatus('Chapter added!', false, 'adminStatusMsg');
    });

    function launchExamUI(title, qs, mins, mode, mixedIds = []) {
      examSubmitted = false; activeChapterName = title; activeExamQuestions = qs; activeExamMode = mode; activeMixedIds = mixedIds;
      document.getElementById('adminOuter').style.display = 'none';
      document.getElementById('dashboardLayout').style.display = 'none';
      document.getElementById('examFullscreenPage').style.display = 'block';
      document.getElementById('liveExamTimer').style.display = '';
      document.getElementById('customMinutesInput').parentElement.style.display = '';
      document.getElementById('examHeaderTitle').innerText = title;
      document.getElementById('examHeaderSub').innerText = `${qs.length} Questions`;
      document.getElementById('examSummaryDivider').style.display = 'none';
      document.getElementById('submitFullExamBtn').style.display = 'block';
      document.getElementById('customMinutesInput').value = mins;
      pushAppHistory({ view: 'exam', title });

      const isWritten = mode.startsWith('written');
      document.getElementById('fullQuestionsList').innerHTML = qs.map((q, idx) => (isWritten || (mode === 'combined' && q._kind === 'written'))
        ? `<div class="mcq-card"><p class="q-title">${idx + 1}. ${esc(q.question)}</p><textarea rows="3" placeholder="Type your answer here..."></textarea><div class="model-answer" hidden style="margin-top:8px; font-size:13px; color:#14532d;"><strong>Model Answer:</strong> ${esc(q.answer || "")}</div></div>`
        : `<div class="mcq-card"><p class="q-title">${idx + 1}. ${esc(q.question)}</p>
            <label class="mcq-option" id="lbl_${idx}_A"><input type="radio" name="q_${idx}" value="A"> A) ${esc(q.optA)}</label>
            <label class="mcq-option" id="lbl_${idx}_B"><input type="radio" name="q_${idx}" value="B"> B) ${esc(q.optB)}</label>
            <label class="mcq-option" id="lbl_${idx}_C"><input type="radio" name="q_${idx}" value="C"> C) ${esc(q.optC)}</label>
            <label class="mcq-option" id="lbl_${idx}_D"><input type="radio" name="q_${idx}" value="D"> D) ${esc(q.optD)}</label>
            <div id="feedback_${idx}"></div></div>`
      ).join('');
      startCountdown(mins);
      window.scrollTo(0, 0);
    }

    window.guestCards = (qs, isWritten) => '<fieldset disabled class="guest-cards">' + qs.map((q, i) => `<div class="mcq-card"><p class="q-title">${i + 1}. ${esc(q.question)}</p>` +
      ((isWritten || q._kind === 'written')
        ? '<textarea rows="3" placeholder="Type your answer here..."></textarea>'
        : ['A', 'B', 'C', 'D'].map(k => `<label class="mcq-option"><input type="radio" name="guest_${i}"> ${k}) ${esc(q['opt' + k])}</label>`).join('')) + '</div>').join('') + '</fieldset>';
    function showGuestExamPreview(title, qs, isWritten) {
      document.getElementById('dashboardLayout').style.display = 'none';
      document.getElementById('examFullscreenPage').style.display = 'block';
      document.getElementById('examHeaderTitle').innerText = title;
      document.getElementById('examHeaderSub').innerText = `${qs.length} Questions • Preview`;
      ['liveExamTimer', 'submitFullExamBtn', 'examSummaryDivider'].forEach(id => { document.getElementById(id).style.display = 'none'; });
      document.getElementById('customMinutesInput').parentElement.style.display = 'none';
      const start = '<div class="mcq-card" style="text-align:center"><p style="margin-bottom:10px">Create an account or sign in to take this exam.</p><button type="button" class="submit-btn" onclick="window.exitGuestPreviewToSignup()">Start Exam</button></div>';
      document.getElementById('fullQuestionsList').innerHTML = start + window.guestCards(qs, isWritten) + start;
      document.getElementById('examFullscreenPage').scrollTop = 0;
    }
    window.exitGuestPreviewToSignup = () => {
      document.getElementById('examFullscreenPage').style.display = 'none';
      document.getElementById('dashboardLayout').style.display = 'none';
      isGuest = false;
      document.getElementById('authOuter').style.display = 'flex';
      switchTab('signup');
    };

    window.openFullScreenExam = ch => window.openPracticeChapterExam('mcq', ch);
    window.openWrittenChapterExam = ch => window.openPracticeChapterExam('written', ch);

    window.startFullWrittenBank = () => {
      const qs = shuffleArray(allCourseWritten || []);
      if (!qs.length) return alert('No written questions available.');
      if (isGuest) return showGuestExamPreview('Full Written Question Bank', qs, true);
      launchExamUI('Full Written Question Bank', qs, Math.max(1, qs.length), 'written_combined');
    };
    window.startCombinedExam = () => {
      const mcqs = shuffleArray(allCourseQuestions.filter(q => (q.target || 'Both (Practice Exam & MCQ Bank)') !== 'MCQ Question Bank Only')).slice(0,20);
      const written = shuffleArray(allCourseWritten || []).slice(0,10);
      if (!mcqs.length && !written.length) return alert('No questions available.');
      const qs = [...mcqs.map(q=>({...q,_kind:'mcq'})), ...written.map(q=>({...q,_kind:'written'}))];
      if (isGuest) return showGuestExamPreview('Combined Exam', qs, false);
      launchExamUI('Combined Exam — 20 MCQ + 10 Written', qs, 30, 'combined');
    };
    window.startCombinedPracticeExam = (type) => {
      const isWritten = type === 'written';
      const pool = isWritten ? allCourseWritten : allCourseQuestions.filter(q => (q.target || "Both (Practice Exam & MCQ Bank)") !== "MCQ Question Bank Only");
      if (!pool.length) return alert('No questions available for this exam.');
      const mixed = shuffleArray(pool);
      const title = isWritten ? 'Combined Full Written Question Bank' : 'Combined Full MCQ Question Bank';
      if (isGuest) return showGuestExamPreview(title, mixed, isWritten);
      launchExamUI(title, mixed, isWritten ? Math.max(1, mixed.length) : Math.max(1, mixed.length), isWritten ? 'written_combined' : 'mcq_combined');
    };

    window.launchCustomPracticeExam = () => {
      const mcqCount = Math.max(0, parseInt(document.getElementById('customMcqCount2')?.value || '0',10));
      const writtenCount = Math.max(0, parseInt(document.getElementById('customWrittenCount2')?.value || '0',10));
      const minutes = Math.max(1, parseInt(document.getElementById('customExamTimer2')?.value || '30',10));
      const mcqSelected = [...document.querySelectorAll('.custom-mcq-ch:checked')].map(x=>x.value);
      const writtenSelected = [...document.querySelectorAll('.custom-written-ch:checked')].map(x=>x.value);
      const mcqPool = shuffleArray(allCourseQuestions.filter(q=>(q.target||'Both (Practice Exam & MCQ Bank)')!=='MCQ Question Bank Only' && (!mcqSelected.length || mcqSelected.includes((q.chapter||'Uncategorized').trim())))).slice(0,mcqCount);
      const writtenPool = shuffleArray(allCourseWritten.filter(q=>!writtenSelected.length || writtenSelected.includes((q.chapter||'Uncategorized').trim()))).slice(0,writtenCount);
      const qs=[...mcqPool.map(q=>({...q,_kind:'mcq'})),...writtenPool.map(q=>({...q,_kind:'written'}))];
      if(!qs.length) return alert('Select at least one question/chapter.');
      if(isGuest) return showGuestExamPreview('Custom Exam Preview',qs,false);
      launchExamUI('Custom Exam',qs,minutes,'combined');
    };

    const sameQuestion = (w, q) => w.id === q.id || normalizeQuestionForDedup(w.question) === normalizeQuestionForDedup(q.question);
    function wrongQuestions() {
      return allCourseQuestions.filter(q => allWrongAnswers.some(w => sameQuestion(w, q)));
    }
    window.startWrongAnswersExam = () => {
      if (isGuest) return alert("Sign In required");
      if (!allWrongAnswers.length) return alert("Great job! You have no wrong answers to revise.");
      const qs = wrongQuestions();
      if (!qs.length) return alert("No matching MCQ questions found for your wrong answers list.");
      launchExamUI("Wrong Answers Revision Exam", shuffleArray(qs), Math.max(1, qs.length), "wrong_revision");
    };

    window.startCustomMcqBank = () => {
      const pool = allCourseQuestions.filter(q => (q.target || "Both (Practice Exam & MCQ Bank)") !== "MCQ Question Bank Only");
      if (!pool.length) return alert("No MCQ questions available.");
      const qs = shuffleArray(pool);
      if (isGuest) return showGuestExamPreview('Full MCQ Question Bank', qs, false);
      launchExamUI(`Full MCQ Question Bank (${qs.length})`, qs, Math.max(1, qs.length), "mcq_all");
    };

    window.openMixedExam = (mode, count) => {
      if (isGuest) return alert("Sign In required");
      if (mode === "mcq_set") {
        const pool = allCourseQuestions.filter(q => (q.target || "Both (Practice Exam & MCQ Bank)") !== "MCQ Question Bank Only");
        if (!pool.length) return alert("No MCQ questions available.");
        let unseen = pool.filter(q => !seenMixedQuestionIds.has(q.id));
        if (!unseen.length) { seenMixedQuestionIds.clear(); unseen = [...pool]; }
        const sel = shuffleArray(unseen).slice(0, count);
        launchExamUI("Combined MCQ Set Test", sel, 20, "mcq_set", sel.map(s => s.id));
      }
    };

    document.getElementById('fullExamForm').addEventListener('submit', async (e) => {
      e.preventDefault();
      if (examSubmitted) return;
      examSubmitted = true; clearInterval(timerInterval);
      const elapsed = Math.max(1, Math.round((Date.now() - examStartTime) / 1000));
      document.getElementById('submitFullExamBtn').style.display = 'none';

      document.querySelectorAll('#fullQuestionsList .model-answer').forEach(el => { el.hidden = false; });

      if (activeExamMode.startsWith('written')) {
        document.getElementById('examSummaryDivider').style.display = 'block';
        document.getElementById('examSummaryScoreText').innerText = `Written Test Submitted • Time: ${elapsed}s`;
        return;
      }

      let score = 0;
      const gradedQuestions = activeExamMode === 'combined' ? activeExamQuestions.map((q, i) => ({ q, i })).filter(x => x.q._kind !== 'written') : activeExamQuestions.map((q, i) => ({ q, i }));
      const writtenSubmitted = activeExamMode === 'combined' ? activeExamQuestions.filter(q => q._kind === 'written').length : 0;
      for (const entry of gradedQuestions) {
        const i = entry.i;
        const q = entry.q;
        const sel = document.querySelector(`input[name="q_${i}"]:checked`);
        const val = sel ? sel.value : "None";
        const map = { A: q.optA, B: q.optB, C: q.optC, D: q.optD };
        const okLbl = document.getElementById(`lbl_${i}_${q.correct}`);
        const fb = document.getElementById(`feedback_${i}`);
        if (val === q.correct) {
          score++;
          if (okLbl) okLbl.classList.add('opt-correct');
          fb.innerHTML = `<div class="answer-feedback feedback-correct">✔ Correct</div>`;
          if (currentStudentProfile) {
            for (const w of allWrongAnswers.filter(w => sameQuestion(w, q))) await deleteDoc(doc(db, "students", currentStudentProfile.uid, "wrong", w.id));
          }
        } else {
          if (val !== "None") document.getElementById(`lbl_${i}_${val}`)?.classList.add('opt-wrong');
          if (okLbl) okLbl.classList.add('opt-correct');
          fb.innerHTML = `<div class="answer-feedback feedback-wrong">✖ Correct: ${esc(q.correct)}) ${esc(map[q.correct])}</div>`;
          if (currentStudentProfile) {
            await setDoc(doc(db, "students", currentStudentProfile.uid, "wrong", q.id), {
              question: q.question, chapter: q.chapter || activeChapterName,
              yourAnswer: val === "None" ? "Not Answered" : `${val}) ${map[val]}`,
              correctAnswer: `${q.correct}) ${map[q.correct]}`
            });
          }
        }
      }

      const total = gradedQuestions.length, pct = total ? Math.round((score / total) * 100) : 0;
      document.getElementById('examSummaryDivider').style.display = 'block';
      document.getElementById('examSummaryScoreText').innerText = `MCQ Score: ${score}/${total} (${pct}%)${writtenSubmitted ? ` • Written responses submitted: ${writtenSubmitted}` : ''} • ${elapsed}s`;

      if (currentStudentProfile && activeExamMode === 'wrong_revision') {
        await loadWrongAnswers(currentStudentProfile.uid);
        window.renderPracticeExamArea();
      } else if (currentStudentProfile && total) {
        if (activeExamMode === "mcq_set" && activeMixedIds.length) {
          activeMixedIds.forEach(id => seenMixedQuestionIds.add(id));
          await setDoc(doc(db, "students", currentStudentProfile.uid, "mixed_progress", `${currentStudentProfile.uid}_${currentStudentProfile.tradeCourse.replace(/[^a-zA-Z0-9]/g, "_")}`), {
            course: currentStudentProfile.tradeCourse, seenIds: [...seenMixedQuestionIds]
          });
        }
        await addDoc(collection(db, "exam_results"), {
          uid: currentStudentProfile.uid, name: currentStudentProfile.name, rollNumber: currentStudentProfile.rollNumber,
          districtTTC: currentStudentProfile.districtTTC, course: currentStudentProfile.tradeCourse,
          chapter: activeChapterName, score, total, percentage: pct, seconds: elapsed, submittedAt: new Date().toLocaleString()
        });
        const boardId = currentStudentProfile.tradeCourse.replace(/[^a-zA-Z0-9]/g, "_");
        await setDoc(doc(db, "leaderboard", boardId, "scores", currentStudentProfile.uid), { name: currentStudentProfile.name, score, total, percentage: pct, seconds: elapsed });
        await loadStudentResults(currentStudentProfile.uid);
        await loadWrongAnswers(currentStudentProfile.uid);
        window.renderPracticeExamArea();
        await loadLeaderboard(currentStudentProfile.tradeCourse);
      }
    });

    async function loadLeaderboard(course) {
      const box = document.getElementById('leaderboardContainer');
      const snap = await getDocs(collection(db, "leaderboard", course.replace(/[^a-zA-Z0-9]/g, "_"), "scores"));
      const list = []; snap.forEach(d => list.push(d.data()));
      list.sort((a, b) => b.score - a.score || b.percentage - a.percentage || a.seconds - b.seconds);
      box.innerHTML = list.length ? `<table><thead><tr><th>Rank</th><th>Name</th><th>Score</th><th>Time</th></tr></thead><tbody>${list.map((x, i) => `<tr class="${i === 0 ? 'rank-1' : ''}"><td>#${i + 1}</td><td>${esc(x.name)}</td><td>${x.score}/${x.total} (${x.percentage}%)</td><td>${x.seconds}s</td></tr>`).join('')}</tbody></table>` : "<p>No scores yet.</p>";
    }

    async function loadWrongAnswers(uid) {
      const snap = await getDocs(collection(db, "students", uid, "wrong"));
      allWrongAnswers = []; snap.forEach(d => allWrongAnswers.push({ id: d.id, ...d.data() }));
      const chapters = [...new Set(allWrongAnswers.map(w => w.chapter || "General"))];
      document.getElementById('wrongChapterFilter').innerHTML = `<option value="ALL">All Chapters (${allWrongAnswers.length})</option>` + chapters.map(c => `<option value="${esc(c)}">${esc(c)}</option>`).join('');
      window.renderFilteredWrongAnswers();
    }

    window.renderFilteredWrongAnswers = () => {
      const sel = document.getElementById('wrongChapterFilter').value;
      const list = sel === "ALL" ? allWrongAnswers : allWrongAnswers.filter(w => (w.chapter || "General") === sel);
      document.getElementById('wrongAnswersContainer').innerHTML = list.length
        ? list.map(w => `<div class="wrong-card"><small>${esc(w.chapter || "General")}</small><br><strong>${esc(w.question)}</strong><br><span style="color:#dc2626;">Your: ${esc(w.yourAnswer)}</span> | <span style="color:#16a34a;">Correct: ${esc(w.correctAnswer)}</span></div>`).join('')
        : "<p style='color:#64748b;'>No wrong answers in this chapter.</p>";
    };

    async function loadStudentResults(uid) {
      const snap = await getDocs(query(collection(db, "exam_results"), where("uid", "==", uid)));
      const grouped = {};
      snap.forEach(d => {
        const r = d.data();
        const ch = (r.chapter || "General").trim();
        const groupKey = ch.toLowerCase().includes("combined") || ch.toLowerCase().includes("mixed") || ch.toLowerCase().includes("full mcq") ? "Combined & Mixed Model Tests" : ch;
        (grouped[groupKey] = grouped[groupKey] || []).push(r);
      });
      const keys = Object.keys(grouped);
      if (!keys.length) { document.getElementById('studentResultsContainer').innerHTML = "<p>No exams yet.</p>"; return; }
      document.getElementById('studentResultsContainer').innerHTML = keys.map(k => `
        <div class="score-group-card">
          <div class="score-group-head"><span>${esc(k)}</span><span>${grouped[k].length} attempt(s)</span></div>
          <table>
            <thead><tr><th>Exam</th><th>Score</th><th>Time</th><th>Date</th></tr></thead>
            <tbody>${grouped[k].map(r => `<tr><td>${esc(r.chapter)}</td><td>${r.score}/${r.total} (${r.percentage}%)</td><td>${r.seconds}s</td><td>${esc(r.submittedAt)}</td></tr>`).join('')}</tbody>
          </table>
        </div>
      `).join('');
    }

    async function loadDashboard(user) {
      isGuest = false;
      currentAuthUser = user;
      document.getElementById('guestCourseBox').style.display = 'none';
      isAdminUser = false;
      currentStudentProfile = null;

      // A denied admin-profile read must not prevent a valid Firebase user from opening the portal.
      try {
        const adminSnap = await getDoc(doc(db, "admins", user.uid));
        isAdminUser = adminSnap.exists();
      } catch (err) {
        console.error('Admin role lookup failed:', err);
        showAppToast('Admin role যাচাই করা যায়নি। Firestore admins read permission পরীক্ষা করুন।', true);
      }
      document.getElementById('openAdminBtn').style.display = isAdminUser ? 'block' : 'none';

      try {
        const snap = await getDoc(doc(db, "students", user.uid));
        if (snap.exists()) {
          const d = snap.data();
          currentStudentProfile = { uid: user.uid, ...d };
          ['Name', 'Roll', 'Batch', 'Course', 'Email', 'TTC'].forEach(k => {
            const el = document.getElementById('side' + k);
            if (el) el.innerText = d[k === 'Course' ? 'tradeCourse' : k === 'TTC' ? 'districtTTC' : k === 'Roll' ? 'rollNumber' : k.toLowerCase()] || '-';
          });
          try { await loadWrongAnswers(user.uid); } catch (err) { console.error('Wrong-answer load failed:', err); }
          try { await loadStudentResults(user.uid); } catch (err) { console.error('Student-results load failed:', err); }
          if (d.tradeCourse) await window.loadCourseContent(d.tradeCourse);
        } else {
          ['sideName','sideRoll','sideBatch','sideCourse','sideEmail','sideTTC'].forEach(id => {
            const el = document.getElementById(id); if (el) el.innerText = '-';
          });
          if (isAdminUser) {
            document.getElementById('guestCourseBox').style.display = 'block';
            await window.loadCourseContent(document.getElementById('previewCourseSelect').value);
          }
        }
      } catch (err) {
        console.error('Dashboard profile/content load failed:', err);
        showAppToast('Sign in হয়েছে, কিন্তু প্রোফাইল/কোর্স ডেটা লোড হয়নি। Firestore Security Rules ও internet connection পরীক্ষা করুন।', true);
      }

      document.getElementById('authOuter').style.display = 'none';
      document.getElementById('landingOuter').style.display = 'none';
      document.getElementById('dashboardLayout').style.display = 'flex';
      resetDashboardToWelcome(true);
    }

    let wasSignedIn = false;
    onAuthStateChanged(auth, u => {
      currentAuthUser = u || null;
      if (u) wasSignedIn = true;
      if (u) loadDashboard(u).catch(err => {
        console.error('Dashboard initialization failed:', err);
        showAppToast('Dashboard চালু করতে সমস্যা হয়েছে: ' + (err.message || err), true);
      });
      else if (!isGuest) {
        isAdminUser = false;
        // Signed out: go to the home page, unless the visitor already opened the sign-in form.
        if (!shown('authOuter')) showScreen('landingOuter');
        else if (wasSignedIn) showScreen('landingOuter');
        wasSignedIn = false;
        document.getElementById('studentLoginForm').reset();
        document.getElementById('studentSignupForm').reset();
        checkLogin();
      }
    });

    function friendlyAuthError(err) {
      const code = err && err.code ? err.code : '';
      const messages = {
        'auth/invalid-email': 'সঠিক Gmail address লিখুন।',
        'auth/user-not-found': 'এই Gmail দিয়ে কোনো অ্যাকাউন্ট পাওয়া যায়নি।',
        'auth/wrong-password': 'পাসওয়ার্ড সঠিক নয়।',
        'auth/invalid-credential': 'Gmail অথবা পাসওয়ার্ড সঠিক নয়।',
        'auth/email-already-in-use': 'এই Gmail দিয়ে আগে থেকেই অ্যাকাউন্ট তৈরি আছে। Sign In করুন।',
        'auth/weak-password': 'পাসওয়ার্ড কমপক্ষে ৬ অক্ষরের হতে হবে।',
        'auth/too-many-requests': 'অনেকবার চেষ্টা করা হয়েছে। কিছুক্ষণ পর আবার চেষ্টা করুন।',
        'auth/network-request-failed': 'ইন্টারনেট সংযোগ পরীক্ষা করে আবার চেষ্টা করুন।',
        'auth/unauthorized-domain': 'এই টেস্টিং সাইটের ডোমেইন Firebase Authentication → Settings → Authorized domains-এ যোগ করতে হবে।',
        'auth/operation-not-allowed': 'Firebase Console-এ Email/Password sign-in provider চালু করুন।'
      };
      return messages[code] || (err && err.message) || 'অনুরোধটি সম্পন্ন হয়নি।';
    }

    document.getElementById('studentSignupForm').addEventListener('submit', async e => {
      e.preventDefault();
      try {
        const cred = await createUserWithEmailAndPassword(auth, document.getElementById('studentEmail').value.trim(), document.getElementById('studentPassword').value);
        await setDoc(doc(db, "students", cred.user.uid), {
          name: document.getElementById('fullName').value.trim(),
          tradeCourse: document.getElementById('tradeCourse').value.trim(),
          rollNumber: document.getElementById('rollNumber').value.trim(),
          batch: document.getElementById('batchName').value.trim() || "N/A",
          districtTTC: document.getElementById('ttcDistrict').value.trim(),
          email: document.getElementById('studentEmail').value.trim()
        });
        document.getElementById('studentSignupForm').reset();
        await loadDashboard(cred.user);
      } catch (err) {
        console.error('Create account failed:', err);
        showStatus(friendlyAuthError(err), true);
      }
    });

    document.getElementById('studentLoginForm').addEventListener('submit', async e => {
      e.preventDefault();
      try {
        await signInWithEmailAndPassword(auth, document.getElementById('loginEmail').value.trim(), document.getElementById('loginPassword').value);
        document.getElementById('studentLoginForm').reset();
        checkLogin();
      } catch (err) {
        console.error('Sign in failed:', err);
        showStatus(friendlyAuthError(err), true);
      }
    });

    window.firebaseSignOutUser = async () => { await signOut(auth); switchTab('login'); };

    // ========== ADMIN: GLOBAL SECTIONS & LIVE SUB-SECTION CRUD + DRAG ==========
    window.resetSectionForm = () => {
      document.getElementById('addSectionForm').reset();
      document.getElementById('editSecId').value = "";
      document.getElementById('saveSecBtn').innerText = "Save Section";
      document.getElementById('cancelSecEditBtn').style.display = "none";
    };

    async function persistSectionSubs(secId, newSubs) {
      const s = (window._admSectionsCache || []).find(x => x.id === secId);
      if (!s) return;
      const cleaned = [...new Set(newSubs.map(x => String(x || '').trim()).filter(Boolean))];
      await setDoc(doc(db, "study_sections", secId), {
        course: s.course,
        targetArea: s.targetArea || "Study Materials",
        name: s.name,
        subCategories: cleaned
      });
      showStatus("Sub-sections updated!", false, 'adminStatusMsg');
      await window.renderAdminSectionsList();
    }

    window.addSubToSection = async (secId) => {
      const input = document.getElementById(`newSubInput_${secId}`);
      if (!input) return;
      const val = input.value.trim();
      if (!val) return alert("Enter a sub-section / chapter name first.");
      const s = (window._admSectionsCache || []).find(x => x.id === secId);
      if (!s) return;
      const next = [...(s.subCategories || []), val];
      await persistSectionSubs(secId, next);
    };

    window.editSubInSection = async (secId, index) => {
      const s = (window._admSectionsCache || []).find(x => x.id === secId);
      if (!s) return;
      const subs = [...(s.subCategories || [])];
      const currentName = subs[index] || "";
      const updated = prompt("Edit sub-section / chapter name:", currentName);
      if (updated === null) return;
      const trimmed = updated.trim();
      if (!trimmed) return alert("Name cannot be empty.");
      subs[index] = trimmed;
      await persistSectionSubs(secId, subs);
    };

    window.removeSubFromSection = async (secId, index) => {
      const s = (window._admSectionsCache || []).find(x => x.id === secId);
      if (!s) return;
      const subs = [...(s.subCategories || [])];
      const targetName = subs[index];
      if (!confirm(`Remove sub-section "${targetName}"?`)) return;
      subs.splice(index, 1);
      await persistSectionSubs(secId, subs);
    };

    window.renderAdminSectionsList = async () => {
      const box = document.getElementById('adminSectionsList');
      const snap = await getDocs(collection(db, "study_sections"));
      const list = []; snap.forEach(d => list.push({ id: d.id, ...d.data() }));
      const canonical = ['Modules','MCQ Question Bank','Written Question Bank'];
      const seen = new Set();
      const cleanedList = list.filter(s => { const key = `${String(s.course||'').toLowerCase()}|${String(s.targetArea||'Study Materials').toLowerCase()}|${String(s.name||'').toLowerCase()}`; if (seen.has(key)) return false; seen.add(key); return true; });
      courseSections = cleanedList;
      window._admSectionsCache = cleanedList;
      window.refreshAdminDropdowns();
      if (!cleanedList.length) { box.innerHTML = "<p style='color:#64748b; font-size:13px;'>No custom sections added yet.</p>"; return; }

      box.innerHTML = cleanedList.map(s => {
        const subs = Array.isArray(s.subCategories) ? s.subCategories : [];
        return `
          <div class="list-card" style="display:block;">
            <div style="display:flex; justify-content:space-between; align-items:center; gap:8px; flex-wrap:wrap;">
              <div>
                <h4>${esc(s.name)}</h4>
                <span>${esc(s.course)} • Panel: <strong>${esc(s.targetArea || "Study Materials")}</strong></span>
              </div>
              <div class="btn-group">
                <button type="button" class="ghost-btn" onclick="window.editSection('${esc(s.id)}')">Edit Section</button>
                <button type="button" class="danger-btn" onclick="window.deleteSection('${esc(s.id)}')">Delete Section</button>
              </div>
            </div>
            <div class="admin-subcategories">
              ${subs.length ? subs.map((sub, i) => `<div class="admin-subcategory-row"><span>${esc(sub)}</span><div class="btn-group"><button type="button" class="ghost-btn" onclick="window.editSubInSection('${esc(s.id)}', ${i})">Edit</button><button type="button" class="danger-btn" onclick="window.removeSubFromSection('${esc(s.id)}', ${i})">Delete</button></div></div>`).join('') : '<small>No sub-sections added.</small>'}
              <div class="admin-subcategory-row"><input type="text" id="newSubInput_${esc(s.id)}" placeholder="New sub-section name"><button type="button" class="ghost-btn" onclick="window.addSubToSection('${esc(s.id)}')">Add</button></div>
            </div>
          </div>
        `;
      }).join('');

    };

    window.editSection = (id) => {
      const s = (window._admSectionsCache || []).find(x => x.id === id);
      if (!s) return;
      document.getElementById('editSecId').value = s.id;
      document.getElementById('secCourse').value = s.course || "";
      document.getElementById('secTargetArea').value = s.targetArea || "Study Materials";
      document.getElementById('secName').value = s.name || "";
      document.getElementById('saveSecBtn').innerText = "Update Section";
      document.getElementById('cancelSecEditBtn').style.display = "inline-block";
    };

    window.deleteSection = async (id) => {
      if (!confirm("Delete this section?")) return;
      await deleteDoc(doc(db, "study_sections", id));
      showStatus("Section deleted!", false, 'adminStatusMsg');
      window.renderAdminSectionsList();
    };

    document.getElementById('addSectionForm').addEventListener('submit', async e => {
      e.preventDefault();
      const id = document.getElementById('editSecId').value;
      const payload = {
        course: document.getElementById('secCourse').value.trim(),
        targetArea: document.getElementById('secTargetArea').value,
        name: document.getElementById('secName').value.trim(),
        subCategories: (window._admSectionsCache || []).find(x => x.id === id)?.subCategories || []
      };
      if (id) await setDoc(doc(db, "study_sections", id), payload);
      else await addDoc(collection(db, "study_sections"), payload);
      window.resetSectionForm();
      showStatus(id ? "Section updated!" : "Section & sub-sections saved!", false, 'adminStatusMsg');
      window.renderAdminSectionsList();
    });

    // ========== ADMIN: PDF MATERIALS ==========
    window.resetMatForm = () => {
      document.getElementById('addMaterialForm').reset();
      document.getElementById('editMatId').value = "";
      document.getElementById('saveMatBtn').innerText = "Save Material";
      document.getElementById('cancelMatEditBtn').style.display = "none";
    };

    window.renderAdminMaterialsList = async () => {
      const box = document.getElementById('adminMaterialsList');
      const snap = await getDocs(collection(db, "study_materials"));
      const list = []; snap.forEach(d => list.push({ id: d.id, ...d.data() }));
      list.reverse();
      if (!list.length) { box.innerHTML = "<p style='color:#64748b; font-size:13px;'>No materials added yet.</p>"; return; }
      box.innerHTML = list.map((m, idx) => `
        <div class="list-card">
          <div>
            ${idx === 0 ? '<span class="recent-badge">Latest Added</span><br>' : ''}
            <h4>${esc(m.title)}</h4>
            <span>${esc(m.course)} • ${esc(m.section || "Modules")}${m.subCategory ? " • " + esc(m.subCategory) : ""}</span>
            ${m.source ? `<span class="source-note">Source: ${esc(m.source)}</span>` : ""}
          </div>
          <div class="btn-group">
            <button type="button" class="ghost-btn" onclick="window.editMat('${esc(m.id)}')">Edit</button>
            <button type="button" class="danger-btn" onclick="window.deleteMat('${esc(m.id)}')">Delete</button>
          </div>
        </div>
      `).join('');
      window._admMatCache = list;
    };

    window.editMat = (id) => {
      const m = (window._admMatCache || []).find(x => x.id === id);
      if (!m) return;
      document.getElementById('editMatId').value = m.id;
      document.getElementById('matCourse').value = m.course || "";
      document.getElementById('matSection').value = m.section || "Modules";
      window.refreshAdminDropdowns();
      document.getElementById('matSubCategory').value = m.subCategory || "";
      document.getElementById('matSubSelect').value = m.subCategory || "";
      document.getElementById('matTitle').value = m.title || "";
      document.getElementById('matLink').value = m.link || "";
      document.getElementById('matSource').value = m.source || "";
      document.getElementById('saveMatBtn').innerText = "Update Material";
      document.getElementById('cancelMatEditBtn').style.display = "inline-block";
    };

    window.deleteMat = async (id) => {
      if (!confirm("Delete this PDF material?")) return;
      await deleteDoc(doc(db, "study_materials", id));
      showStatus("Material deleted!", false, 'adminStatusMsg');
      window.renderAdminMaterialsList();
    };

    document.getElementById('addMaterialForm').addEventListener('submit', async e => {
      e.preventDefault();
      const id = document.getElementById('editMatId').value;
      const subVal = document.getElementById('matSubCategory').value.trim() || document.getElementById('matSubSelect').value.trim();
      const payload = {
        course: document.getElementById('matCourse').value.trim(),
        section: document.getElementById('matSection').value.trim(),
        subCategory: subVal,
        title: document.getElementById('matTitle').value.trim(),
        link: document.getElementById('matLink').value.trim(),
        source: document.getElementById('matSource').value.trim()
      };
      if (id) await setDoc(doc(db, "study_materials", id), payload);
      else await addDoc(collection(db, "study_materials"), { ...payload, createdAt: Date.now() });
      window.resetMatForm();
      showStatus(id ? "Material updated!" : "Material saved!", false, 'adminStatusMsg');
      window.renderAdminMaterialsList();
    });

    // ========== ADMIN: MCQs ==========
    window.resetQuestionForm = () => {
      document.getElementById('editQId').value = "";
      ['qText', 'optA', 'optB', 'optC', 'optD'].forEach(id => document.getElementById(id).value = "");
      document.getElementById('saveQBtn').innerText = "Save MCQ";
      document.getElementById('cancelQEditBtn').style.display = "none";
    };

    window.renderAdminMcqList = async () => {
      const box = document.getElementById('adminMcqList');
      const snap = await getDocs(collection(db, "questions"));
      const list = []; snap.forEach(d => list.push({ id: d.id, ...d.data() }));
      list.reverse();
      if (!list.length) { box.innerHTML = "<p style='color:#64748b; font-size:13px;'>No MCQs added yet.</p>"; return; }
      box.innerHTML = list.map((q, idx) => `
        <div class="list-card">
          <div style="flex:1; min-width:220px;">
            ${idx === 0 ? '<span class="recent-badge">Last Added MCQ</span><br>' : ''}
            <h4>${esc(q.question)}</h4>
            <span>${esc(q.course)} • ${esc(q.chapter)} • Target: ${esc(q.target || "Both")} • Ans: <strong>${esc(q.correct)}</strong></span>
          </div>
          <div class="btn-group">
            <button type="button" class="ghost-btn" onclick="window.editMcq('${esc(q.id)}')">Edit</button>
            <button type="button" class="danger-btn" onclick="window.deleteMcq('${esc(q.id)}')">Delete</button>
          </div>
        </div>
      `).join('');
      window._admMcqCache = list;
    };

    window.editMcq = (id) => {
      const q = (window._admMcqCache || []).find(x => x.id === id);
      if (!q) return;
      document.getElementById('editQId').value = q.id;
      document.getElementById('qCourse').value = q.course || "";
      window.refreshAdminDropdowns();
      document.getElementById('qChapter').value = q.chapter || "";
      document.getElementById('qChapterSelect').value = q.chapter || "";
      document.getElementById('qTarget').value = q.target || "Both (Practice Exam & MCQ Bank)";
      document.getElementById('qText').value = q.question || "";
      document.getElementById('optA').value = q.optA || "";
      document.getElementById('optB').value = q.optB || "";
      document.getElementById('optC').value = q.optC || "";
      document.getElementById('optD').value = q.optD || "";
      document.getElementById('qCorrect').value = q.correct || "A";
      document.getElementById('saveQBtn').innerText = "Update MCQ";
      document.getElementById('cancelQEditBtn').style.display = "inline-block";
    };

    window.deleteMcq = async (id) => {
      if (!confirm("Delete this MCQ?")) return;
      await deleteDoc(doc(db, "questions", id));
      showStatus("MCQ deleted!", false, 'adminStatusMsg');
      window.renderAdminMcqList();
    };

    document.getElementById('addQuestionForm').addEventListener('submit', async e => {
      e.preventDefault();
      const id = document.getElementById('editQId').value;
      const chVal = document.getElementById('qChapter').value.trim() || document.getElementById('qChapterSelect').value.trim();
      const payload = {
        course: document.getElementById('qCourse').value.trim(),
        chapter: chVal,
        target: document.getElementById('qTarget').value.trim(),
        question: document.getElementById('qText').value.trim(),
        optA: document.getElementById('optA').value.trim(),
        optB: document.getElementById('optB').value.trim(),
        optC: document.getElementById('optC').value.trim(),
        optD: document.getElementById('optD').value.trim(),
        correct: document.getElementById('qCorrect').value
      };
      if ((await findSavedKeys('mcq', payload.course, id)).has(dedupKey('mcq', payload))) return showStatus('Ei MCQ age thekei ache. Duplicate save hoyni.', true, 'adminStatusMsg');
      if (id) await setDoc(doc(db, "questions", id), payload, { merge: true });
      else await addDoc(collection(db, "questions"), { ...payload, createdAt: Date.now() });
      window.resetQuestionForm();
      showStatus(id ? "MCQ updated!" : "MCQ saved!", false, 'adminStatusMsg');
      window.renderAdminMcqList();
    });

    // ========== ADMIN: WRITTEN Q&A ==========
    window.resetWrittenForm = () => {
      document.getElementById('editWId').value = "";
      document.getElementById('wQuestion').value = "";
      document.getElementById('wAnswer').value = "";
      document.getElementById('saveWBtn').innerText = "Save Written Q&A";
      document.getElementById('cancelWEditBtn').style.display = "none";
    };

    window.renderAdminWrittenList = async () => {
      const box = document.getElementById('adminWrittenList');
      const snap = await getDocs(collection(db, "written_questions"));
      const list = []; snap.forEach(d => list.push({ id: d.id, ...d.data() }));
      list.reverse();
      if (!list.length) { box.innerHTML = "<p style='color:#64748b; font-size:13px;'>No written questions added yet.</p>"; return; }
      box.innerHTML = list.map((w, idx) => `
        <div class="list-card">
          <div style="flex:1; min-width:220px;">
            ${idx === 0 ? '<span class="recent-badge">Last Added Written Q&A</span><br>' : ''}
            <h4>${esc(w.question)}</h4>
            <span>${esc(w.course)} • ${esc(w.chapter)}</span>
          </div>
          <div class="btn-group">
            <button type="button" class="ghost-btn" onclick="window.editWritten('${esc(w.id)}')">Edit</button>
            <button type="button" class="danger-btn" onclick="window.deleteWritten('${esc(w.id)}')">Delete</button>
          </div>
        </div>
      `).join('');
      window._admWrittenCache = list;
    };

    window.editWritten = (id) => {
      const w = (window._admWrittenCache || []).find(x => x.id === id);
      if (!w) return;
      document.getElementById('editWId').value = w.id;
      document.getElementById('wCourse').value = w.course || "";
      document.getElementById('wSection').value = w.section || "Written Question Bank";
      window.refreshAdminDropdowns();
      document.getElementById('wChapter').value = w.chapter || "";
      document.getElementById('wChapterSelect').value = w.chapter || "";
      document.getElementById('wQuestion').value = w.question || "";
      document.getElementById('wAnswer').value = w.answer || "";
      document.getElementById('saveWBtn').innerText = "Update Written Q&A";
      document.getElementById('cancelWEditBtn').style.display = "inline-block";
    };

    window.deleteWritten = async (id) => {
      if (!confirm("Delete this written question?")) return;
      await deleteDoc(doc(db, "written_questions", id));
      showStatus("Written Q&A deleted!", false, 'adminStatusMsg');
      window.renderAdminWrittenList();
    };

    document.getElementById('addWrittenForm').addEventListener('submit', async e => {
      e.preventDefault();
      const id = document.getElementById('editWId').value;
      const chVal = document.getElementById('wChapter').value.trim() || document.getElementById('wChapterSelect').value.trim();
      const payload = {
        course: document.getElementById('wCourse').value.trim(),
        chapter: chVal,
        section: document.getElementById('wSection').value.trim(),
        question: document.getElementById('wQuestion').value.trim(),
        answer: document.getElementById('wAnswer').value.trim()
      };
      if ((await findSavedKeys('written', payload.course, id)).has(dedupKey('written', payload))) return showStatus('Ei written question age thekei ache. Duplicate save hoyni.', true, 'adminStatusMsg');
      if (id) await setDoc(doc(db, "written_questions", id), payload, { merge: true });
      else await addDoc(collection(db, "written_questions"), { ...payload, createdAt: Date.now() });
      window.resetWrittenForm();
      showStatus(id ? "Written Q&A updated!" : "Written Q&A saved!", false, 'adminStatusMsg');
      window.renderAdminWrittenList();
    });

    // ===== PDF IMPORT: read -> preview (edit/add/remove) -> save =====
    const importUi = {
      mcq: { coll: 'questions', course: 'qCourse', file: 'mcqPdfFile', link: 'mcqDriveLink', chapter: 'mcqImportChapter', status: 'mcqPdfImportStatus', box: 'mcqPdfPreview', save: 'saveMcqPdfImportBtn', parse: 'parseMcqPdfBtn', ocr: 'mcqForceOcr', label: 'Save All New MCQs (Skip Duplicates)' },
      written: { coll: 'written_questions', course: 'wCourse', file: 'writtenPdfFile', link: 'writtenDriveLink', chapter: 'writtenImportChapter', status: 'writtenPdfImportStatus', box: 'writtenPdfPreview', save: 'saveWrittenPdfImportBtn', parse: 'parseWrittenPdfBtn', ocr: 'writtenForceOcr', label: 'Save All New Written Questions (Skip Duplicates)' }
    };
    const pendingRows = { mcq: [], written: [] };
    const savedKeys = { mcq: new Set(), written: new Set() };
    const byId = id => document.getElementById(id);
    function setImportStatus(kind, msg, type = '') { const el = byId(importUi[kind].status); el.textContent = msg; el.className = 'import-status ' + type; }

    async function findSavedKeys(kind, course, excludeId = '') {
      const keys = new Set();
      if (!course) return keys;
      const snap = await getDocs(query(collection(db, importUi[kind].coll), where('course', '==', course)));
      snap.forEach(d => { if (d.id !== excludeId) keys.add(dedupKey(kind, d.data())); });
      return keys;
    }
    async function getImportChapterNames(kind, course) {
      const names = [];
      if (!course) return names;
      const [cat, sec, items] = await Promise.all(['chapter_catalog', 'study_sections', importUi[kind].coll].map(c => getDocs(query(collection(db, c), where('course', '==', course)))));
      const wanted = [kind, 'practice-' + kind];
      cat.forEach(d => { if (wanted.includes(d.data().type)) names.push(d.data().name); });
      sec.forEach(d => { const x = d.data(); if (String(x.name || '').toLowerCase().includes(kind)) names.push(...(x.subCategories || [])); });
      items.forEach(d => names.push(d.data().chapter));
      return [...new Set(names.map(n => String(n || '').trim()).filter(Boolean))];
    }
    function rowProblem(kind, r, seen) {
      const need = kind === 'mcq' ? ['question', 'optA', 'optB', 'optC', 'optD', 'correct', 'chapter'] : ['question', 'answer', 'chapter'];
      const missing = need.filter(f => !String(r[f] || '').trim());
      const key = dedupKey(kind, r);
      if (key && (savedKeys[kind].has(key) || seen.has(key))) return { dup: true, text: 'Duplicate: eta save hobe na' };
      if (key) seen.add(key);
      return missing.length ? { text: 'Baki ache: ' + missing.join(', ') } : { ok: true, text: 'Ready' };
    }
    function refreshBadges(kind) {
      const seen = new Set(); let ok = 0, dup = 0, bad = 0;
      pendingRows[kind].forEach((r, i) => {
        const p = rowProblem(kind, r, seen);
        if (p.ok) ok++; else if (p.dup) dup++; else bad++;
        const el = byId(importUi[kind].box).querySelector(`[data-badge="${i}"]`);
        if (el) { el.textContent = p.text; el.style.color = p.ok ? '#166534' : '#b91c1c'; }
      });
      if (pendingRows[kind].length) setImportStatus(kind, `Total ${pendingRows[kind].length} | Ready ${ok} | Duplicate ${dup} | Thik korte hobe ${bad}`, bad ? 'error' : 'success');
      byId(importUi[kind].save).disabled = !ok;
    }
    function renderPreview(kind) {
      const isMcq = kind === 'mcq';
      const area = (i, f, label, v) => `<label>${label}</label><textarea data-i="${i}" data-f="${f}">${esc(v)}</textarea>`;
      const input = (i, f, label, v) => `<div><label>${label}</label><input data-i="${i}" data-f="${f}" value="${esc(v)}"></div>`;
      byId(importUi[kind].box).innerHTML = pendingRows[kind].map((r, i) => `<div class="pdf-import-row">
        <div class="pdf-import-row-head"><strong>Question ${i + 1}</strong><span data-badge="${i}"></span><button type="button" class="danger-btn" data-remove="${i}">Remove</button></div>
        ${input(i, 'chapter', 'Chapter', r.chapter)}${area(i, 'question', 'Question', r.question)}
        ${isMcq ? `<div class="form-row">${['A', 'B', 'C', 'D'].map(k => input(i, 'opt' + k, 'Option ' + k, r['opt' + k])).join('')}</div>
          <label>Correct Answer</label><select data-i="${i}" data-f="correct"><option value="">-- Select --</option>${['A', 'B', 'C', 'D'].map(k => `<option ${r.correct === k ? 'selected' : ''}>${k}</option>`).join('')}</select>` : area(i, 'answer', 'Answer', r.answer)}
      </div>`).join('') + '<button type="button" class="ghost-btn" data-add="1">+ Add Question</button>';
      refreshBadges(kind);
    }
    async function handlePdfImport(kind) {
      const ui = importUi[kind], btn = byId(ui.parse);
      const course = byId(ui.course).value.trim(), chapter = byId(ui.chapter).value.trim();
      let file = byId(ui.file).files[0];
      const link = byId(ui.link).value.trim();
      if (!course) return setImportStatus(kind, 'Age upore Course select korun, tarpor "Read & Preview" chapun.', 'error');
      if (!file && !link) return setImportStatus(kind, 'PDF/Word file ba Drive link din.', 'error');
      btn.disabled = true; byId(ui.save).disabled = true;
      try {
        setImportStatus(kind, 'Reading file… please wait.');
        if (!file) file = await fileFromDriveLink(link);
        const text = await extractImportFileText(file, byId(ui.status), byId(ui.ocr).checked, kind === 'mcq');
        const names = await getImportChapterNames(kind, course);
        const rows = (kind === 'mcq' ? parseMcqPdfText : parseWrittenPdfText)(text, names, chapter);
        savedKeys[kind] = await findSavedKeys(kind, course);
        pendingRows[kind] = rows;
        renderPreview(kind);
        if (!rows.length) setImportStatus(kind, 'Kono proshno shonakto hoyni. "Force OCR" tick diye abar porun, ba "+ Add Question" diye likhun. Proshno number diye shuru hote hobe.', 'error');
      } catch (err) { console.error(err); setImportStatus(kind, err.message || String(err), 'error'); }
      finally { btn.disabled = false; }
    }
    async function saveImport(kind) {
      const ui = importUi[kind], btn = byId(ui.save), course = byId(ui.course).value.trim();
      if (!course) return showStatus('Course select korun.', true, 'adminStatusMsg');
      btn.disabled = true; btn.textContent = 'Saving…';
      try {
        savedKeys[kind] = await findSavedKeys(kind, course);
        const seen = new Set(), good = [], keep = [];
        let duplicates = 0;
        pendingRows[kind].forEach(r => { const p = rowProblem(kind, r, seen); if (p.ok) good.push(r); else if (p.dup) duplicates++; else keep.push(r); });
        const now = Date.now();
        for (let start = 0; start < good.length; start += 450) {
          const batch = writeBatch(db);
          good.slice(start, start + 450).forEach((r, i) => {
            const { no, sub, ...data } = r;
            const extra = kind === 'mcq' ? { target: byId('qTarget').value.trim() || 'Both (Practice Exam & MCQ Bank)' } : { section: 'Written Question Bank' };
            batch.set(doc(collection(db, ui.coll)), { ...data, ...extra, course, createdAt: now + start + i, chapterOrder: start + i + 1, importSource: 'pdf' });
          });
          await batch.commit();
          good.slice(start, start + 450).forEach(r => savedKeys[kind].add(dedupKey(kind, r)));
        }
        pendingRows[kind] = keep;
        renderPreview(kind);
        if (!keep.length) { byId(ui.file).value = ''; byId(ui.link).value = ''; }
        showStatus(`${good.length} ta notun proshno save hoyeche. ${duplicates} ta duplicate bad. ${keep.length} ta osompurno preview te roye geche.`, false, 'adminStatusMsg');
        await (kind === 'mcq' ? window.renderAdminMcqList() : window.renderAdminWrittenList());
        await window.loadCourseContent(course);
      } catch (err) { showStatus('Import save failed: ' + (err.message || err), true, 'adminStatusMsg'); refreshBadges(kind); }
      finally { btn.textContent = ui.label; }
    }
    Object.entries(importUi).forEach(([kind, ui]) => {
      byId(ui.parse).addEventListener('click', () => handlePdfImport(kind));
      byId(ui.file).addEventListener('change', () => { if (byId(ui.file).files[0]) handlePdfImport(kind); });
      byId(ui.save).addEventListener('click', () => saveImport(kind));
      byId(ui.box).addEventListener('click', e => {
        const rm = e.target.closest('[data-remove]');
        if (rm) pendingRows[kind].splice(Number(rm.dataset.remove), 1);
        else if (e.target.closest('[data-add]')) pendingRows[kind].push({ question: '', optA: '', optB: '', optC: '', optD: '', correct: '', answer: '', chapter: byId(ui.chapter).value.trim() });
        else return;
        if (kind === 'written') pendingRows[kind].forEach(r => ['optA', 'optB', 'optC', 'optD', 'correct'].forEach(f => delete r[f]));
        else pendingRows[kind].forEach(r => delete r.answer);
        renderPreview(kind);
      });
      byId(ui.box).addEventListener('input', e => {
        const { i, f } = e.target.dataset;
        if (f && pendingRows[kind][i]) { pendingRows[kind][i][f] = e.target.value.trim(); refreshBadges(kind); }
      });
    });

    window.loadAllResultsForAdmin = async () => {
      const snap = await getDocs(collection(db, "exam_results"));
      const rows = [];
      snap.forEach((d) => {
        const r = d.data();
        rows.push(`<tr><td>${esc(r.name)}</td><td>${esc(r.rollNumber)}</td><td>${esc(r.course)}</td><td>${esc(r.districtTTC)}</td><td>${r.score}/${r.total} (${r.percentage}%)</td></tr>`);
      });
      document.getElementById('allResultsTable').innerHTML = rows.length
        ? `<table><thead><tr><th>Name</th><th>Roll</th><th>Course</th><th>District/TTC</th><th>Score</th></tr></thead><tbody>${rows.join('')}</tbody></table>`
        : `<p>No results.</p>`;
    };
  
    // ===== PHONE / BROWSER BACK BUTTON =====
    const shown = id => { const el = document.getElementById(id); return !!el && getComputedStyle(el).display !== 'none'; };
    function viewNow() {
      if (shown('examFullscreenPage')) return { screen: 'exam' };
      if (shown('adminOuter')) return { screen: 'admin', adminTab: document.querySelector('#adminOuter .dash-panel.active')?.id.replace('admPanel', '').toLowerCase() };
      if (shown('landingOuter')) return { screen: 'landing' };
      if (!shown('dashboardLayout')) return { screen: 'auth' };
      const tab = document.querySelector('#dashboardLayout .dash-panel.active')?.id.replace('panel', '').toLowerCase() || '';
      const v = { screen: 'dash', tab };
      if (tab === 'notes') Object.assign(v, { section: activeSectionName, sub: activeSubFilter, bank: activeBankChapterOpen, pdf: isPdfFullView ? window.currentPdfId : '' });
      if (tab === 'quiz') Object.assign(v, { mode: practiceExamMode, type: practiceSelectedType, chapter: practiceSelectedChapter });
      return v;
    }
    let restoring = false, queued = false;
    function recordView() {
      queued = false;
      if (restoring) return;
      const v = viewNow(), old = history.state;
      if (old && JSON.stringify(old) === JSON.stringify(v)) return;
      const outside = x => x === 'auth' || x === 'landing';
      if (!old?.screen || (outside(old.screen) && !outside(v.screen)) || (!outside(old.screen) && outside(v.screen))) history.replaceState(v, '');
      else history.pushState(v, '');
    }
    new MutationObserver(() => { if (!queued) { queued = true; setTimeout(recordView, 50); } })
      .observe(document.body, { subtree: true, childList: true, attributes: true, attributeFilter: ['class', 'style'] });

    window.addEventListener('popstate', e => {
      const v = e.state, now = viewNow();
      if (!v || !v.screen) return;
      if (now.screen === 'auth' && v.screen === 'landing') return showScreen('landingOuter');
      if (now.screen === 'auth' || now.screen === 'landing') return history.replaceState(now, '');
      if (v.screen === 'landing' || v.screen === 'auth') {
        if (!isGuest) return history.back();
        isGuest = false;
        exitFullScreenExam();
        return showScreen('landingOuter');
      }
      if (now.screen === 'exam') {
        if (!examSubmitted && !isGuest && shown('liveExamTimer') && !confirm('Do you want to leave the exam? Your exam answers will not be saved.')) return history.pushState(now, '');
        exitFullScreenExam();
      }
      restoring = true;
      if (v.screen === 'admin') {
        document.getElementById('dashboardLayout').style.display = 'none';
        document.getElementById('adminOuter').style.setProperty('display', 'flex', 'important');
        switchAdminTab(v.adminTab || 'sections');
      } else if (v.screen === 'dash') {
        document.getElementById('adminOuter').style.display = 'none';
        document.getElementById('dashboardLayout').style.display = 'flex';
        if (!v.tab) resetDashboardToWelcome(false);
        else {
          if (v.tab === 'quiz') { practiceExamMode = v.mode; practiceSelectedType = v.type; practiceSelectedChapter = v.chapter; }
          switchDashTab(v.tab, false);
          if (v.tab === 'notes') {
            activeSectionName = v.section; activeSubFilter = v.sub; activeBankChapterOpen = v.bank;
            closePdfViewer(); renderMaterialSections();
            if (v.pdf) openPdfById(v.pdf);
          }
        }
      }
      setTimeout(() => { restoring = false; history.replaceState(viewNow(), ''); }, 100);
    });
    document.getElementById('navQuiz').addEventListener('click', () => window.openPracticeExamMode(null));
    recordView();
