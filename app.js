
    const host = "www." + "gstatic.com";
    const base = "https://" + host + "/firebasejs/10.8.0/";
    const { initializeApp } = await import(base + "firebase-app.js");
    const { getAuth, createUserWithEmailAndPassword, signInWithEmailAndPassword, onAuthStateChanged, signOut, sendPasswordResetEmail } = await import(base + "firebase-auth.js");
    const { getFirestore, doc, setDoc, getDoc, deleteDoc, collection, addDoc, getDocs, query, where, writeBatch } = await import(base + "firebase-firestore.js");

    // PDF.js is loaded only when an administrator starts a PDF import.
    let pdfJsPromise = null;
    let pendingMcqPdfRows = [];
    let pendingWrittenPdfRows = [];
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
    async function extractImportFileText(file, status) {
      const name = (file.name || '').toLowerCase();
      if (file.type === 'application/pdf' || name.endsWith('.pdf')) return extractPdfText(file, status);
      if (name.endsWith('.docx') || file.type.includes('wordprocessingml')) {
        if (status) status.textContent = 'Reading Word document…';
        const mammothModule = await getMammoth();
        const mammoth = mammothModule.default || mammothModule;
        const result = await mammoth.extractRawText({ arrayBuffer: await file.arrayBuffer() });
        return result.value || '';
      }
      throw new Error('শুধু PDF অথবা Word .docx ফাইল ব্যবহার করো। পুরোনো .doc ফাইল আগে .docx বা PDF হিসেবে Save করো।');
    }
    async function ocrPdfPage(page, status, pageNo, totalPages) {
      const Tesseract = await getTesseract();
      const viewport = page.getViewport({ scale: 2.4 });
      const canvas = document.createElement('canvas');
      canvas.width = Math.ceil(viewport.width); canvas.height = Math.ceil(viewport.height);
      const ctx = canvas.getContext('2d', { willReadFrequently: true });
      await page.render({ canvasContext: ctx, viewport }).promise;
      if (status) status.textContent = `Scanned PDF detected. OCR reading page ${pageNo}/${totalPages}…`;
      const worker = await Tesseract.createWorker('eng', 1, {
        workerPath: 'https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/worker.min.js',
        corePath: 'https://cdn.jsdelivr.net/npm/tesseract.js-core@5/tesseract-core.wasm.js',
        langPath: 'https://tessdata.projectnaptha.com/4.0.0',
        logger: m => { if (status && m.status === 'recognizing text') status.textContent = `OCR page ${pageNo}/${totalPages}: ${Math.round((m.progress || 0) * 100)}%`; }
      });
      try { const result = await worker.recognize(canvas); return result.data.text || ''; }
      finally { await worker.terminate(); canvas.width = 1; canvas.height = 1; }
    }
    async function extractPdfText(file, status) {
      if (!file || (file.type !== 'application/pdf' && !file.name.toLowerCase().endsWith('.pdf'))) throw new Error('Please select a valid PDF file.');
      const pdfjs = await getPdfJs();
      const bytes = new Uint8Array(await file.arrayBuffer());
      const pdf = await pdfjs.getDocument({ data: bytes }).promise;
      const pages = [];
      for (let pageNo = 1; pageNo <= pdf.numPages; pageNo++) {
        const page = await pdf.getPage(pageNo);
        const content = await page.getTextContent();
        const rows = []; let currentY = null; let line = '';
        for (const item of content.items) {
          if (!item.str) continue;
          const y = Math.round(item.transform?.[5] || 0);
          if (currentY !== null && Math.abs(y - currentY) > 3) { if (line.trim()) rows.push(line.trim()); line = ''; }
          line += (line ? ' ' : '') + item.str; currentY = y;
        }
        if (line.trim()) rows.push(line.trim());
        let pageText = rows.join('\n');
        // CamScanner/photo PDFs usually contain no selectable text. OCR those pages automatically.
        if (pageText.replace(/\s/g, '').length < 100 || !/(?:^|\n)\s*(?:q(?:uestion)?\s*)?\d{1,3}[.)\-:]/im.test(pageText)) pageText = await ocrPdfPage(page, status, pageNo, pdf.numPages);
        pages.push(pageText);
      }
      return pages.join('\n');
    }
    function cleanPdfLine(line) { return String(line || '').replace(/\s+/g, ' ').trim(); }
    function parseMcqPdfText(raw) {
      const lines = String(raw || '').replace(/\r/g, '').split('\n').map(cleanPdfLine).filter(Boolean);
      const rows = []; let current = null;
      const flush = () => { if (current && current.question && current.optA && current.optB && current.optC && current.optD && current.correct) rows.push(current); current = null; };
      for (const line of lines) {
        if (/^chapter\s+\d+\s*:/i.test(line) || /^mcq question bank$/i.test(line) || /^correct answer key/i.test(line)) continue;
        const q = line.match(/^(?:q(?:uestion)?\s*)?\d{1,4}[.)\-:]\s+(.+)$/i);
        if (q) { flush(); current = { question: q[1], optA:'', optB:'', optC:'', optD:'', correct:'' }; continue; }
        if (!current) continue;
        const opt = line.match(/^\s*([A-D])[.)\]:\-]\s*(.+)$/i);
        if (opt) { const k=opt[1].toUpperCase(); current['opt'+k] = (current['opt'+k] + ' ' + opt[2]).trim(); continue; }
        const ans = line.match(/^(?:correct\s*answer|ans(?:wer)?)\s*[:.\-]?\s*([A-D])\b/i);
        if (ans) { current.correct = ans[1].toUpperCase(); continue; }
        if (current.correct) continue;
        if (!current.optA) current.question += ' ' + line;
        else { const last = ['D','C','B','A'].find(k => current['opt'+k]); if (last) current['opt'+last] += ' ' + line; }
      }
      flush(); return rows;
    }
    function normalizeChapterLabel(value) {
      return String(value || '').toLowerCase()
        .replace(/^\s*(?:chapter\s*)?\d{1,3}\s*[.)\-:]\s*/, '')
        .replace(/&/g, 'and').replace(/[^a-z0-9]+/g, ' ').trim();
    }
    function detectChapterHeading(line, chapterNames) {
      const raw = cleanPdfLine(line);
      const candidates = [raw, raw.replace(/^chapter\s*\d*\s*[:.)\-]?\s*/i, '')];
      const normalized = candidates.map(normalizeChapterLabel).filter(Boolean);
      for (const name of chapterNames) {
        const key = normalizeChapterLabel(name);
        if (key && normalized.some(x => x === key || (x.length > 12 && (x.includes(key) || key.includes(x))))) return name;
      }
      return '';
    }
    function parseWrittenPdfText(raw, chapterNames = []) {
      const lines = String(raw || '').replace(/\r/g, '').split('\n').map(cleanPdfLine).filter(Boolean);
      const rows = []; let current = null; let inAnswer = false; let activeChapter = '';
      const flush = () => { if (current && current.question && current.answer) rows.push(current); current = null; inAnswer = false; };
      for (const line of lines) {
        const chapter = detectChapterHeading(line, chapterNames);
        if (chapter) { flush(); activeChapter = chapter; continue; }
        const chapterOnly = line.match(/^chapter\s*(\d{1,3})\s*[:.)-]?\s*$/i);
        if (chapterOnly) { flush(); continue; }
        if (/^written question bank$/i.test(line) || /^total\s+\d+/i.test(line) || /^page\s+\d+(?:\s+of\s+\d+)?$/i.test(line) || /^\d{1,3}$/.test(line)) continue;
        const q = line.match(/^(?:q(?:uestion)?\s*)?\d{1,4}[.)\-:]\s+(.+)$/i);
        if (q) {
          // A numbered line matching a saved chapter label is a heading, not a question.
          flush(); current = { question: q[1], answer: '', chapter: activeChapter }; inAnswer = false; continue;
        }
        if (!current) continue;
        const ans = line.match(/^(?:ans(?:wer)?|a\s*n\s*s)\s*[:.\-]?\s*(.*)$/i);
        if (ans) { current.answer = ans[1] || ''; inAnswer = true; continue; }
        if (inAnswer) current.answer += (current.answer ? ' ' : '') + line;
        else current.question += ' ' + line;
      }
      flush(); return rows;
    }
    async function getWrittenImportChapterNames(course) {
      const names = [];
      const catSnap = await getDocs(query(collection(db, 'chapter_catalog'), where('course', '==', course)));
      catSnap.forEach(d => { const x=d.data(); if (!x.type || ['written','practice-written'].includes(x.type)) if (x.name) names.push(String(x.name).trim()); });
      const secSnap = await getDocs(query(collection(db, 'study_sections'), where('course', '==', course)));
      secSnap.forEach(d => {
        const x=d.data();
        if (/written/i.test(String(x.targetArea || '') + ' ' + String(x.name || ''))) (Array.isArray(x.subCategories) ? x.subCategories : []).forEach(n => names.push(String(n).trim()));
      });
      return [...new Set(names.filter(Boolean))].sort((a,b)=>b.length-a.length);
    }
    function renderPdfImportPreview(kind) {
      const isMcq = kind === 'mcq';
      const rows = isMcq ? pendingMcqPdfRows : pendingWrittenPdfRows;
      const box = document.getElementById(isMcq ? 'mcqPdfPreview' : 'writtenPdfPreview');
      const save = document.getElementById(isMcq ? 'saveMcqPdfImportBtn' : 'saveWrittenPdfImportBtn');
      if (!rows.length) {
        box.innerHTML = '<p class="import-help">এখনো কোনো Preview তৈরি হয়নি। PDF নির্বাচন করে Read/Preview বাটনে চাপো।</p>';
        save.disabled = true;
        return;
      }
      box.innerHTML = rows.map((r,i) => `<div class="pdf-import-row" data-import-index="${i}"><div class="pdf-import-row-head"><strong>Question ${i+1}</strong><button type="button" class="danger-btn" data-remove-import="${i}" data-import-kind="${kind}">Remove</button></div><label>Question</label><textarea data-import-field="question" data-import-kind="${kind}" data-import-index="${i}">${esc(r.question)}</textarea>${isMcq ? `<div class="form-row">${['A','B','C','D'].map(k=>`<div><label>Option ${k}</label><input data-import-field="opt${k}" data-import-kind="mcq" data-import-index="${i}" value="${esc(r['opt'+k])}"></div>`).join('')}</div><label>Correct Answer</label><select data-import-field="correct" data-import-kind="mcq" data-import-index="${i}">${['A','B','C','D'].map(k=>`<option value="${k}" ${r.correct===k?'selected':''}>${k}</option>`).join('')}</select>` : `<label>Detected Chapter</label><input data-import-field="chapter" data-import-kind="written" data-import-index="${i}" value="${esc(r.chapter || '')}" placeholder="Chapter not detected — enter exact saved chapter name"><label>Answer</label><textarea data-import-field="answer" data-import-kind="written" data-import-index="${i}">${esc(r.answer)}</textarea>`}</div>`).join('');
      save.disabled = false;
    }
    function syncPdfImportPreview(kind) {
      const rows = kind === 'mcq' ? pendingMcqPdfRows : pendingWrittenPdfRows;
      document.querySelectorAll(`[data-import-kind="${kind}"][data-import-index]`).forEach(el => {
        const i = Number(el.dataset.importIndex), field = el.dataset.importField;
        if (rows[i] && field) rows[i][field] = el.value.trim();
      });
    }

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
  practiceExamMode = type === "written" ? "written_chapters" : "mcq_chapters";
  practiceSelectedChapter = chapterName;
  practiceExamChapterOpen = true;
  if (type === "written") window.openWrittenChapterExam(chapterName);
  else window.openFullScreenExam(chapterName);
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
  const back = `<button type="button" class="ghost-btn" style="margin-bottom:12px;" onclick="window.openPracticeExamMode(null)">← Back to Practice Exam</button>`;
  if (practiceExamMode === 'mcq_chapters' || practiceExamMode === 'written_chapters') {
    const isWritten = practiceExamMode === 'written_chapters'; const pool = isWritten ? writtenPool : mcqPool; const chapters = isWritten ? writtenChapters : mcqChapters;
    const fullCount = pool.length;
    const chapterButtons = chapters.map((ch,i) => {
      const safeType = isWritten ? 'written' : 'mcq';
      const encodedChapter = encodeURIComponent(ch);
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
      <div class="form-row"><div class="form-group"><label>MCQ count</label><input id="customMcqCount2" type="number" min="0" max="200" value="20"></div><div class="form-group"><label>Written count</label><input id="customWrittenCount2" type="number" min="0" max="200" value="10"></div><div class="form-group"><label>Timer (minutes)</label><input id="customExamTimer2" type="number" min="1" max="300" value="30"></div></div>
      <strong>MCQ Chapters</strong>${mcqChapters.map(ch=>`<label style="display:block"><input type="checkbox" class="custom-mcq-ch" value="${esc(ch)}" checked> ${esc(ch)}</label>`).join('')}
      <strong style="display:block;margin-top:12px">Written Chapters</strong>${writtenChapters.map(ch=>`<label style="display:block"><input type="checkbox" class="custom-written-ch" value="${esc(ch)}" checked> ${esc(ch)}</label>`).join('')}
      <button class="primary-btn" style="margin-top:12px" onclick="window.launchCustomPracticeExam()">Start Custom Exam</button></div>`; return;
  }
  const wrongList = Array.isArray(window.wrongAnswersList) ? window.wrongAnswersList : [];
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
          <span class="btn-group"><button type="button" class="ghost-btn" onclick="window.renameManagedChapter('${esc(ch)}')">Edit</button><button type="button" class="danger-btn" onclick="window.deleteManagedChapter('${esc(ch)}')">Delete</button><span class="drag-handle">☰</span></span>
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
        ? `<div class="mcq-card"><p class="q-title">${idx + 1}. ${esc(q.question)}</p><textarea rows="3" placeholder="Type your answer here..."></textarea><details style="margin-top:8px;"><summary style="cursor:pointer; color:#2563eb; font-size:13px;">Show Model Answer</summary><p style="margin-top:6px; font-size:13px; color:#14532d;">${esc(q.answer || "")}</p></details></div>`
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

let pendingExamPreview = null;
    function showExamPreview(title, qs, minutes, mode) {
      pendingExamPreview = { title, qs, minutes, mode };
      document.getElementById('dashboardLayout').style.display = 'none';
      const page = document.getElementById('examFullscreenPage');
      page.style.display = 'block';
      document.getElementById('examHeaderTitle').innerText = title;
      document.getElementById('examHeaderSub').innerText = `${qs.length} Questions • Preview`;
      document.getElementById('liveExamTimer').style.display = 'none';
      document.getElementById('customMinutesInput').parentElement.style.display = 'none';
      document.getElementById('examSummaryDivider').style.display = 'none';
      document.getElementById('submitFullExamBtn').style.display = 'none';
      const written = mode.startsWith('written');
      document.getElementById('fullQuestionsList').innerHTML = qs.map((q, i) => written
        ? `<div class="mcq-card"><p class="q-title">${i + 1}. ${esc(q.question)}</p><p style="color:#64748b;font-size:12px">Written question</p></div>`
        : `<div class="mcq-card"><p class="q-title">${i + 1}. ${esc(q.question)}</p><div>A) ${esc(q.optA)}</div><div>B) ${esc(q.optB)}</div><div>C) ${esc(q.optC)}</div><div>D) ${esc(q.optD)}</div></div>`).join('') +
        `<div class="mcq-card" style="text-align:center"><button type="button" class="submit-btn" onclick="window.beginExamFromPreview()">Start Exam</button></div>`;
      window.scrollTo(0, 0);
    }
    window.beginExamFromPreview = () => {
      if (!pendingExamPreview) return;
      const p = pendingExamPreview; pendingExamPreview = null;
      launchExamUI(p.title, p.qs, p.minutes, p.mode);
    };

    function showGuestExamPreview(title, qs, isWritten) {
      document.getElementById('dashboardLayout').style.display = 'none';
      const page = document.getElementById('examFullscreenPage');
      page.style.display = 'block';
      document.getElementById('examHeaderTitle').innerText = title;
      document.getElementById('examHeaderSub').innerText = `${qs.length} Questions • Preview only`;
      document.getElementById('liveExamTimer').style.display = 'none';
      document.getElementById('customMinutesInput').parentElement.style.display = 'none';
      document.getElementById('submitFullExamBtn').style.display = 'none';
      document.getElementById('examSummaryDivider').style.display = 'none';
      document.getElementById('fullQuestionsList').innerHTML = qs.map((q, i) => (isWritten || q._kind === 'written')
        ? `<div class="mcq-card"><p class="q-title">${i + 1}. ${esc(q.question)}</p><details><summary>Show Model Answer</summary><p>${esc(q.answer || '')}</p></details></div>`
        : `<div class="mcq-card"><p class="q-title">${i + 1}. ${esc(q.question)}</p><div>A) ${esc(q.optA)}</div><div>B) ${esc(q.optB)}</div><div>C) ${esc(q.optC)}</div><div>D) ${esc(q.optD)}</div><div class="mcq-ans-bottom">Answer: ${esc(q.correct)}</div></div>`).join('') +
        `<div class="mcq-card" style="text-align:center"><p style="margin-bottom:10px">Preview only. Create an account or sign in to take this exam.</p><button type="button" class="submit-btn" onclick="window.exitGuestPreviewToSignup()">Start Exam</button></div>`;
      window.scrollTo(0, 0);
    }
    window.exitGuestPreviewToSignup = () => {
      document.getElementById('examFullscreenPage').style.display = 'none';
      document.getElementById('dashboardLayout').style.display = 'none';
      isGuest = false;
      document.getElementById('authOuter').style.display = 'flex';
      switchTab('signup');
    };

    window.openFullScreenExam = (ch) => {
      const qs = allCourseQuestions.filter(q => (q.chapter || "General Chapter").trim() === ch && (q.target || "Both (Practice Exam & MCQ Bank)") !== "MCQ Question Bank Only");
      if (!qs.length) return alert(`No MCQ questions found for "${ch}".`);
      if (isGuest) return showGuestExamPreview(ch, qs, false);
      showExamPreview(ch, qs, Math.max(1, qs.length), "chapter");
    };

    window.openWrittenChapterExam = (ch) => {
      const qs = allCourseWritten.filter(q => (q.chapter || "General Chapter").trim() === ch);
      if (!qs.length) return alert(`No written questions found for "${ch}".`);
      if (isGuest) return showGuestExamPreview(`Written: ${ch}`, qs, true);
      showExamPreview(`Written: ${ch}`, qs, Math.max(5, qs.length * 2), "written_chapter");
    };

    window.startFullWrittenBank = () => {
      const qs = shuffleArray(allCourseWritten || []);
      if (!qs.length) return alert('No written questions available.');
      if (isGuest) return showGuestExamPreview('Full Written Question Bank', qs, true);
      launchExamUI('Full Written Question Bank', qs, Math.max(1, Math.ceil(qs.length * 1.5)), 'written_combined');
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
      const pool = isWritten ? allCourseWritten : allCourseQuestions.filter(q => (q.target || "Both (Practice Exam & MCQ Bank") !== "MCQ Question Bank Only");
      if (!pool.length) return alert('No questions available for this exam.');
      const mixed = shuffleArray(pool);
      const title = isWritten ? 'Combined Full Written Question Bank' : 'Combined Full MCQ Question Bank';
      if (isGuest) return showGuestExamPreview(title, mixed, isWritten);
      launchExamUI(title, mixed, isWritten ? Math.max(1, Math.ceil(mixed.length * 1.5)) : Math.max(1, mixed.length), isWritten ? 'written_combined' : 'mcq_combined');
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

    window.startWrongAnswersExam = () => {
      if (isGuest) return alert("Sign In required");
      if (!allWrongAnswers.length) return alert("Great job! You have no wrong answers to revise.");
      const wrongIds = new Set(allWrongAnswers.map(w => w.id));
      let qs = allCourseQuestions.filter(q => wrongIds.has(q.id));
      if (!qs.length) {
        const wrongTexts = new Set(allWrongAnswers.map(w => (w.question || "").trim()));
        qs = allCourseQuestions.filter(q => wrongTexts.has((q.question || "").trim()));
      }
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
          if (currentStudentProfile && allWrongAnswers.some(w => w.id === q.id)) {
            await deleteDoc(doc(db, "students", currentStudentProfile.uid, "wrong", q.id));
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

      if (currentStudentProfile) {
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
      document.getElementById('dashboardLayout').style.display = 'flex';
      resetDashboardToWelcome(true);
    }

    onAuthStateChanged(auth, u => {
      currentAuthUser = u || null;
      if (u) loadDashboard(u).catch(err => {
        console.error('Dashboard initialization failed:', err);
        showAppToast('Dashboard চালু করতে সমস্যা হয়েছে: ' + (err.message || err), true);
      });
      else if (!isGuest) {
        isAdminUser = false;
        document.getElementById('dashboardLayout').style.display = 'none';
        document.getElementById('authOuter').style.display = 'flex';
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
        subCategories: []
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
      if (id) await setDoc(doc(db, "questions", id), payload);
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
      if (id) await setDoc(doc(db, "written_questions", id), payload);
      else await addDoc(collection(db, "written_questions"), { ...payload, createdAt: Date.now() });
      window.resetWrittenForm();
      showStatus(id ? "Written Q&A updated!" : "Written Q&A saved!", false, 'adminStatusMsg');
      window.renderAdminWrittenList();
    });

    async function handlePdfImport(kind) {
      const isMcq = kind === 'mcq';
      let file = document.getElementById(isMcq ? 'mcqPdfFile' : 'writtenPdfFile').files[0];
      const driveLink = document.getElementById(isMcq ? 'mcqDriveLink' : 'writtenDriveLink').value.trim();
      const chapter = isMcq ? document.getElementById('mcqImportChapter').value.trim() : '';
      const status = document.getElementById(isMcq ? 'mcqPdfImportStatus' : 'writtenPdfImportStatus');
      try {
        if (isMcq && !chapter) throw new Error('Enter the chapter name before importing MCQs.');
        if (!file && !driveLink) throw new Error('Choose a PDF/Word file or paste a public Google Drive link.');
        status.textContent = 'Reading file… please wait.'; status.className = 'import-status';
        if (!file && driveLink) file = await fileFromDriveLink(driveLink);
        const textContent = await extractImportFileText(file, status);
        const writtenChapterNames = isMcq ? [] : await getWrittenImportChapterNames(document.getElementById('wCourse').value.trim());
        const rows = isMcq ? parseMcqPdfText(textContent) : parseWrittenPdfText(textContent, writtenChapterNames);
        if (!rows.length) throw new Error('কোনো সম্পূর্ণ প্রশ্ন শনাক্ত হয়নি। Written PDF-এ প্রতিটি প্রশ্ন নম্বর দিয়ে শুরু এবং উত্তরের আগে Ans: বা Answer: থাকতে হবে। Chapter heading-গুলো Admin-এর Written chapter নামের সঙ্গে মিলতে হবে।');
        if (!isMcq) { const mapped = rows.filter(r=>r.chapter).length; status.textContent = `${rows.length}টি প্রশ্ন পাওয়া গেছে; ${mapped}টি Chapter স্বয়ংক্রিয়ভাবে শনাক্ত হয়েছে।`; }
        if (isMcq) pendingMcqPdfRows = rows; else pendingWrittenPdfRows = rows;
        renderPdfImportPreview(kind);
        status.textContent = `${rows.length} question(s) detected in PDF order. Review the fields below, remove any incorrect rows, then save.`; status.className = 'import-status success';
      } catch (err) { status.textContent = err.message || String(err); status.className = 'import-status error'; }
    }
    document.getElementById('parseMcqPdfBtn')?.addEventListener('click', () => handlePdfImport('mcq'));
    document.getElementById('parseWrittenPdfBtn')?.addEventListener('click', () => handlePdfImport('written'));
    document.getElementById('mcqPdfPreview')?.addEventListener('click', e => { const b=e.target.closest('[data-remove-import]'); if(!b)return; pendingMcqPdfRows.splice(Number(b.dataset.removeImport),1); renderPdfImportPreview('mcq'); });
    document.getElementById('writtenPdfPreview')?.addEventListener('click', e => { const b=e.target.closest('[data-remove-import]'); if(!b)return; pendingWrittenPdfRows.splice(Number(b.dataset.removeImport),1); renderPdfImportPreview('written'); });
    document.getElementById('mcqPdfPreview')?.addEventListener('input', () => syncPdfImportPreview('mcq'));
    document.getElementById('mcqPdfPreview')?.addEventListener('change', () => syncPdfImportPreview('mcq'));
    document.getElementById('writtenPdfPreview')?.addEventListener('input', () => syncPdfImportPreview('written'));
    document.getElementById('writtenPdfPreview')?.addEventListener('change', () => syncPdfImportPreview('written'));
    document.getElementById('saveMcqPdfImportBtn')?.addEventListener('click', async () => {
      const btn=document.getElementById('saveMcqPdfImportBtn'); const course=document.getElementById('qCourse').value.trim(); const chapter=document.getElementById('mcqImportChapter').value.trim();
      syncPdfImportPreview('mcq');
      if(!course || !chapter) return showStatus('Select a course and enter a chapter name first.', true, 'adminStatusMsg');
      const rows=pendingMcqPdfRows.filter(r=>r.question&&r.optA&&r.optB&&r.optC&&r.optD&&r.correct);
      if(!rows.length) return showStatus('No complete MCQs are ready to save.', true, 'adminStatusMsg');
      btn.disabled=true; btn.textContent='Saving…';
      try {
        const snap=await getDocs(query(collection(db,'questions'),where('course','==',course),where('chapter','==',chapter)));
        let orderBase= snap.size;
        for(let i=0;i<rows.length;i++) await addDoc(collection(db,'questions'),{course,chapter,target:document.getElementById('qTarget').value.trim()||'Both (Practice Exam & MCQ Bank)',question:rows[i].question,optA:rows[i].optA,optB:rows[i].optB,optC:rows[i].optC,optD:rows[i].optD,correct:rows[i].correct,createdAt:Date.now()+i,chapterOrder:orderBase+i+1,importSource:'pdf'});
        pendingMcqPdfRows=[]; renderPdfImportPreview('mcq'); document.getElementById('mcqPdfFile').value=''; document.getElementById('mcqDriveLink').value=''; document.getElementById('mcqPdfImportStatus').textContent=`Saved ${rows.length} MCQ(s).`;
        showStatus(`Successfully imported ${rows.length} MCQs. They are now available in the MCQ Bank and Practice Exam according to the selected target.`,false,'adminStatusMsg');
        await window.renderAdminMcqList(); if(currentStudentProfile?.tradeCourse===course) await window.loadCourseContent(course);
      } catch(err) { showStatus('Import failed: '+(err.message||err),true,'adminStatusMsg'); }
      finally { btn.disabled=false; btn.textContent='Save All Imported MCQs'; }
    });
    document.getElementById('saveWrittenPdfImportBtn')?.addEventListener('click', async () => {
      const btn=document.getElementById('saveWrittenPdfImportBtn');
      const course=document.getElementById('wCourse').value.trim();
      syncPdfImportPreview('written');
      if(!course) return showStatus('আগে Course নির্বাচন করো।', true, 'adminStatusMsg');
      const rows=pendingWrittenPdfRows.filter(r=>r.question&&r.answer&&r.chapter);
      const unmapped=pendingWrittenPdfRows.filter(r=>r.question&&r.answer&&!r.chapter).length;
      if(unmapped) return showStatus(`${unmapped}টি প্রশ্নের Chapter শনাক্ত হয়নি। Preview-তে প্রতিটির Detected Chapter ঘরে সঠিক saved chapter name লিখে দাও।`,true,'adminStatusMsg');
      if(!rows.length) return showStatus('Save করার মতো Written Question পাওয়া যায়নি।', true, 'adminStatusMsg');
      btn.disabled=true; btn.textContent='Checking duplicates…';
      try {
        const snap=await getDocs(query(collection(db,'written_questions'),where('course','==',course)));
        const existing=new Set();
        snap.forEach(d=>{const x=d.data(); const key=normalizeQuestionForDedup(x.question); if(key) existing.add(key);});
        const seenImport=new Set();
        const unique=rows.filter(r=>{const key=normalizeQuestionForDedup(r.question); if(!key||existing.has(key)||seenImport.has(key)) return false; seenImport.add(key); return true;});
        const duplicateCount=rows.length-unique.length;
        if(!unique.length) { pendingWrittenPdfRows=[]; renderPdfImportPreview('written'); return showStatus(`নতুন প্রশ্ন নেই। ${duplicateCount}টি প্রশ্ন আগে থেকেই ছিল বা একই PDF-এ ডুপ্লিকেট ছিল।`,false,'adminStatusMsg'); }
        btn.textContent=`Saving ${unique.length} new questions…`;
        const batchLimit=450;
        for(let offset=0;offset<unique.length;offset+=batchLimit){
          const batch=writeBatch(db);
          unique.slice(offset,offset+batchLimit).forEach((r,i)=>{
            const ref=doc(collection(db,'written_questions'));
            batch.set(ref,{course,chapter:r.chapter,section:'Written Question Bank',question:r.question,answer:r.answer,createdAt:Date.now()+offset+i,chapterOrder:offset+i+1,importSource:'whole-book-pdf'});
          });
          await batch.commit();
        }
        pendingWrittenPdfRows=[]; renderPdfImportPreview('written');
        document.getElementById('writtenPdfFile').value=''; document.getElementById('writtenDriveLink').value='';
        document.getElementById('writtenPdfImportStatus').textContent=`Saved ${unique.length} new questions; skipped ${duplicateCount} duplicates.`;
        showStatus(`সফলভাবে ${unique.length}টি নতুন Written Question সেভ হয়েছে। ${duplicateCount}টি ডুপ্লিকেট বাদ দেওয়া হয়েছে।`,false,'adminStatusMsg');
        await window.renderAdminWrittenList(); if(currentStudentProfile?.tradeCourse===course) await window.loadCourseContent(course);
      } catch(err) { showStatus('Import save failed: '+(err.message||err),true,'adminStatusMsg'); }
      finally { btn.disabled=false; btn.textContent='Save All Imported Written Q&A'; }
    });

    function normalizeQuestionForDedup(value) {
      return String(value || '').toLowerCase().replace(/[^\p{L}\p{N}]+/gu,' ').replace(/\s+/g,' ').trim();
    }

    // Safe, course-scoped cleanup helpers for obsolete chapter labels.
    function cleanupKey(value) {
      return String(value || '').toLowerCase().replace(/&/g, 'and')
        .replace(/^\s*\d{1,3}(?:\.\d{1,3})?\s*[.)\-:]?\s*/, '')
        .replace(/[’']/g, '').replace(/[^a-z0-9]+/g, ' ').trim();
    }
    function cleanupIsOneOf(value, labels) {
      const key = cleanupKey(value);
      return labels.some(label => key === cleanupKey(label));
    }
    async function deleteDocsInBatches(refs) {
      for (let i = 0; i < refs.length; i += 450) {
        const batch = writeBatch(db);
        refs.slice(i, i + 450).forEach(ref => batch.delete(ref));
        await batch.commit();
      }
    }
    async function removeChapterLabelsFromCourse({ course, labels, questionCollection, questionField, message }) {
      const keys = labels.map(cleanupKey);
      const matches = value => keys.includes(cleanupKey(value));
      let deletedQuestions = 0, deletedCatalog = 0, removedSubsections = 0;

      // Delete matching question records only for the selected course.
      const qSnap = await getDocs(query(collection(db, questionCollection), where('course', '==', course)));
      const questionRefs = [];
      qSnap.forEach(d => { if (matches(d.data()[questionField])) questionRefs.push(doc(db, questionCollection, d.id)); });
      await deleteDocsInBatches(questionRefs);
      deletedQuestions = questionRefs.length;

      // Remove matching catalog entries for this course (both bank and paired practice types).
      const catSnap = await getDocs(query(collection(db, 'chapter_catalog'), where('course', '==', course)));
      const catalogRefs = [];
      catSnap.forEach(d => { if (matches(d.data().name)) catalogRefs.push(doc(db, 'chapter_catalog', d.id)); });
      await deleteDocsInBatches(catalogRefs);
      deletedCatalog = catalogRefs.length;

      // Remove matching subsection labels from section documents, without deleting the parent section.
      const secSnap = await getDocs(query(collection(db, 'study_sections'), where('course', '==', course)));
      for (const d of secSnap.docs) {
        const data = d.data();
        const subs = Array.isArray(data.subCategories) ? data.subCategories : [];
        const kept = subs.filter(x => !matches(x));
        removedSubsections += subs.length - kept.length;
        if (kept.length !== subs.length) await setDoc(doc(db, 'study_sections', d.id), { subCategories: kept }, { merge: true });
      }

      // Remove labels from every saved order group for this course.
      const orderRef = doc(db, 'chapter_orders', course.replace(/[^a-zA-Z0-9]/g, '_'));
      const orderSnap = await getDoc(orderRef);
      if (orderSnap.exists()) {
        const orders = orderSnap.data().orders || {};
        let changed = false;
        for (const key of Object.keys(orders)) {
          const old = Array.isArray(orders[key]) ? orders[key] : [];
          const next = old.filter(x => !matches(x));
          if (next.length !== old.length) { orders[key] = next; changed = true; }
        }
        if (changed) await setDoc(orderRef, { orders }, { merge: true });
      }
      return { deletedQuestions, deletedCatalog, removedSubsections };
    }

    // Removes the two obsolete Written Bank chapters requested by the site owner.
    window.removeObsoleteWrittenSubsections = async () => {
      const course = document.getElementById('wCourse').value.trim() || document.getElementById('secCourse').value.trim();
      if (!course) return alert('আগে Written Q&A-এর Course নির্বাচন করো।');
      const labels = [
        '12.3 Communicate in the Workplace',
        '13.1 Competency Standard and Course Structure'
      ];
      if (!confirm('এই Course-এর এই দুইটি Written chapter এবং ওই chapter-এর সব Written প্রশ্ন স্থায়ীভাবে ডিলিট হবে। অন্য chapter-এর প্রশ্ন থাকবে। নিশ্চিত?')) return;
      try {
        const result = await removeChapterLabelsFromCourse({ course, labels, questionCollection: 'written_questions', questionField: 'chapter' });
        await window.renderAdminSectionsList();
        await window.renderAdminWrittenList();
        if (currentStudentProfile?.tradeCourse === course) await window.loadCourseContent(course);
        showStatus(`Written cleanup complete: ${result.deletedQuestions}টি প্রশ্ন, ${result.deletedCatalog}টি chapter entry এবং ${result.removedSubsections}টি subsection entry ডিলিট হয়েছে।`, false, 'adminStatusMsg');
      } catch (err) { showStatus('Written cleanup failed: ' + (err.message || err), true, 'adminStatusMsg'); }
    };

    // Removes the four obsolete MCQ groups and all MCQs stored under those exact chapter names.
    window.removeObsoleteMcqChapters = async () => {
      const course = document.getElementById('qCourse').value.trim() || document.getElementById('secCourse').value.trim();
      if (!course) return alert('আগে MCQ Bank-এর Course নির্বাচন করো।');
      const labels = [
        'Uncategorized',
        'Abbreviation and Full Form',
        'Abbreviations and Full Forms',
        'Chapter 1',
        'Chapter One',
        'Foundation of Competency Standard and Core Structure'
      ];
      if (!confirm('এই Course-এর Uncategorized, Abbreviation & Full Form, Chapter 1 এবং Foundation of Competency Standard and Core Structure—এই চারটি MCQ chapter এবং এদের সব MCQ স্থায়ীভাবে ডিলিট হবে। অন্য chapter-এর প্রশ্ন থাকবে। নিশ্চিত?')) return;
      try {
        const result = await removeChapterLabelsFromCourse({ course, labels, questionCollection: 'questions', questionField: 'chapter' });
        await window.renderAdminMcqList();
        if (currentStudentProfile?.tradeCourse === course) await window.loadCourseContent(course);
        showStatus(`MCQ cleanup complete: ${result.deletedQuestions}টি MCQ, ${result.deletedCatalog}টি chapter entry এবং ${result.removedSubsections}টি subsection entry ডিলিট হয়েছে।`, false, 'adminStatusMsg');
      } catch (err) { showStatus('MCQ cleanup failed: ' + (err.message || err), true, 'adminStatusMsg'); }
    };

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
  