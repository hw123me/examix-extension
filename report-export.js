(() => {
  "use strict";

  // تجنب الحقن المكرر أو التشغيل داخل الإطارات الفرعية
  if (window.self !== window.top) return;
  if (document.getElementById("examix-report-export-btn")) return;

  const HEADER_KEYWORDS = [
    'اسم الطالب',
    'اسم الطالبة',
    'الاسم',
    'رقم الهوية',
    'السجل المدني',
    'الهوية الوطنية',
    'رقم رخصة الاقامة',
    'رقم رخصة الإقامة',
    'الصف',
    'الفصل',
    'الشعبة',
  ];

  function cleanText(raw) {
    return (raw || "")
      .replace(/\u00A0/g, " ")
      .replace(/\s+/g, " ")
      .trim();
  }

  function sleep(ms) {
    return new Promise((resolve) => setTimeout(resolve, ms));
  }

  function collectDocuments(rootDoc, acc = []) {
    acc.push(rootDoc);
    const iframes = rootDoc.querySelectorAll("iframe, frame");
    for (const frame of iframes) {
      try {
        const subDoc = frame.contentDocument || frame.contentWindow?.document;
        if (subDoc && !acc.includes(subDoc)) {
          collectDocuments(subDoc, acc);
        }
      } catch (_) {
        // تجاهل الإطارات ذات النطاق المختلف
      }
    }
    return acc;
  }

  function extractRowCells(tr) {
    const cells = Array.from(tr.children).filter(
      (el) => el.tagName === "TD" || el.tagName === "TH",
    );
    return cells.map((cell) => cleanText(cell.innerText || cell.textContent));
  }

  function isHeaderRow(cells) {
    if (cells.length < 2) return false;
    const joined = cells.join(" | ");
    let hits = 0;
    for (const kw of HEADER_KEYWORDS) {
      if (joined.includes(kw)) hits++;
    }
    return hits >= 2;
  }

  /// استخراج اسم الصف من ترويسة التقرير أعلى الجدول (مثلاً: الصف : الأول المتوسط)
  function extractGradeFromDocs(docs) {
    for (const doc of docs) {
      const tds = Array.from(doc.querySelectorAll('td, th, div, span'));
      for (const el of tds) {
        if (el.children.length > 3) continue;
        const txt = cleanText(el.innerText || el.textContent);
        if (!txt || txt.length > 60) continue;

        // حالة وجود التسمية والقيمة في نفس العنصر: "الصف : الأول المتوسط"
        const inlineMatch = txt.match(/^الصف\s*[:：]\s*(.+)$/);
        if (inlineMatch && inlineMatch[1]) {
          const val = cleanText(inlineMatch[1]);
          if (val && val !== ':' && val !== '：') return val;
        }

        // حالة وجود "الصف" في خلية والقيمة في خلية مجاورة داخل نفس الصف <tr>
        if (/^الصف\s*[:：]?$/.test(txt) && el.tagName === 'TD') {
          const tr = el.closest('tr');
          if (!tr) continue;
          const rowTexts = extractRowCells(tr).filter((c) => c && c !== ':' && c !== '：');
          const idx = rowTexts.findIndex((c) => /^الصف\s*[:：]?$/.test(c));
          if (idx !== -1) {
            for (const offset of [1, -1, 2, -2]) {
              const candidate = rowTexts[idx + offset];
              if (
                candidate &&
                !candidate.includes('العام') &&
                !candidate.includes('القسم') &&
                !candidate.includes('الفصل') &&
                !/^\d+$/.test(candidate)
              ) {
                return candidate;
              }
            }
          }
        }
      }
    }
    return null;
  }

  function extractCurrentPageRows(fallbackGrade = '') {
    const docs = collectDocuments(document);
    const detectedGrade = extractGradeFromDocs(docs) || fallbackGrade || '';
    let header = null;
    const dataRows = [];

    for (const doc of docs) {
      const tables = Array.from(doc.querySelectorAll("table"));
      for (const table of tables) {
        if (table.querySelector("table")) continue;

        const trs = Array.from(table.querySelectorAll("tr"));
        if (trs.length < 2) continue;

        let tableHeaderIdx = -1;
        for (let i = 0; i < Math.min(trs.length, 6); i++) {
          const cells = extractRowCells(trs[i]);
          if (isHeaderRow(cells)) {
            tableHeaderIdx = i;
            if (!header) header = cells;
            break;
          }
        }

        if (tableHeaderIdx === -1) continue;

        const headerSig = header.join("|");
        for (let i = tableHeaderIdx + 1; i < trs.length; i++) {
          const cells = extractRowCells(trs[i]);
          if (cells.every((c) => !c)) continue;
          if (cells.join("|") === headerSig || isHeaderRow(cells)) continue;
          const firstNonEmpty = cells.find((c) => c.length > 0) || "";
          if (
            firstNonEmpty.startsWith("المجموع") ||
            firstNonEmpty.startsWith("الإجمالي") ||
            firstNonEmpty.startsWith("عدد الطلاب")
          ) {
            continue;
          }
          dataRows.push(cells);
        }
      }
    }

    if (!header || dataRows.length === 0) return null;
    return { header, dataRows, grade: detectedGrade };
  }

  function findPagerInfo() {
    const docs = collectDocuments(document);
    for (const doc of docs) {
      const curInput = doc.querySelector('input[id*="CurrentPage"]');
      const totalSpan = doc.querySelector('span[id*="TotalPages"]');
      const curPage = curInput ? parseInt(cleanText(curInput.value), 10) : NaN;
      const totalPages = totalSpan
        ? parseInt(cleanText(totalSpan.textContent).replace(/[^\d]/g, ""), 10)
        : NaN;

      const candidates = Array.from(
        doc.querySelectorAll(
          '[id*="Next_ctl00"], [id*="Next_ctl01"], a[title*="Next"], a[title*="التالية"], input[title*="Next"], input[title*="التالية"], [title="Next Page"], [title="الصفحة التالية"]',
        ),
      );

      let nextBtn = null;
      for (const el of candidates) {
        const style = doc.defaultView?.getComputedStyle(el);
        if (
          style &&
          (style.display === "none" || style.visibility === "hidden")
        ) {
          continue;
        }
        const isDisabled =
          el.disabled === true ||
          el.getAttribute("disabled") !== null ||
          el.classList.contains("aspNetDisabled") ||
          el.closest(".aspNetDisabled") !== null;
        if (!isDisabled) {
          nextBtn = el;
          break;
        }
      }

      if (curInput || nextBtn) {
        return {
          doc,
          curInput,
          curPage: Number.isFinite(curPage) ? curPage : 1,
          totalPages: Number.isFinite(totalPages) ? totalPages : null,
          nextBtn,
        };
      }
    }
    return null;
  }

  function isReportLoading() {
    const docs = collectDocuments(document);
    for (const doc of docs) {
      const waitEl = doc.querySelector('div[id*="AsyncWait"]');
      if (waitEl) {
        const style = doc.defaultView?.getComputedStyle(waitEl);
        if (
          style &&
          style.display !== "none" &&
          style.visibility !== "hidden"
        ) {
          return true;
        }
      }
    }
    return false;
  }

  async function extractAllPages(onProgress) {
    let bestHeader = null;
    let hasGradeColumnInTable = false;
    let lastGrade = '';
    const allRows = [];
    const seenRowKeys = new Set();

    function appendPage(pageData) {
      if (!pageData) return 0;
      if (pageData.grade) lastGrade = pageData.grade;
      if (!bestHeader) {
        hasGradeColumnInTable = pageData.header.some(
          (h) => h === 'الصف' || h.includes('الصف الدراسي')
        );
        bestHeader = hasGradeColumnInTable
          ? pageData.header
          : [...pageData.header, 'الصف'];
      }
      let added = 0;
      for (const cells of pageData.dataRows) {
        const fullRow = hasGradeColumnInTable ? cells : [...cells, lastGrade];
        const key = fullRow.join('\t');
        if (!seenRowKeys.has(key)) {
          seenRowKeys.add(key);
          allRows.push(fullRow);
          added++;
        }
      }
      return added;
    }

    const firstPage = extractCurrentPageRows();
    if (!firstPage) return null;
    appendPage(firstPage);

    let visitedPages = 1;
    const maxPagesSafety = 200;

    while (visitedPages < maxPagesSafety) {
      const pager = findPagerInfo();
      if (!pager || !pager.nextBtn) break;
      if (pager.totalPages && pager.curPage >= pager.totalPages) break;

      onProgress?.(
        pager.totalPages
          ? `⏳ جاري جمع صفحة ${pager.curPage + 1} من ${pager.totalPages}...`
          : `⏳ جاري جمع الصفحة ${visitedPages + 1}...`,
      );

      const prevPageNum = pager.curPage;
      const prevFirstRowSig =
        extractCurrentPageRows(lastGrade)?.dataRows?.[0]?.join('|') || '';

      const clickable =
        pager.nextBtn.querySelector("a, input, button") || pager.nextBtn;
      clickable.click();

      const startWait = Date.now();
      let pageChanged = false;
      while (Date.now() - startWait < 20000) {
        await sleep(250);
        if (isReportLoading()) continue;

        const nextPager = findPagerInfo();
        const curPageData = extractCurrentPageRows(lastGrade);
        const curFirstRowSig = curPageData?.dataRows?.[0]?.join("|") || "";

        if (
          (nextPager && nextPager.curPage !== prevPageNum) ||
          (curFirstRowSig && curFirstRowSig !== prevFirstRowSig)
        ) {
          await sleep(150);
          pageChanged = true;
          break;
        }
      }

      if (!pageChanged) break;

      const nextData = extractCurrentPageRows(lastGrade);
      const added = appendPage(nextData);
      if (added === 0 && !findPagerInfo()?.nextBtn) break;
      visitedPages++;
    }

    if (!bestHeader || allRows.length === 0) return null;
    return { rows: [bestHeader, ...allRows], pagesCount: visitedPages };
  }

  // ─── مولد ملف Excel (.xlsx) حقيقي متوافق مع Microsoft Excel و Examix ───
  function escapeXml(str) {
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  function colLetter(idx) {
    let n = idx + 1;
    let s = "";
    while (n > 0) {
      const rem = (n - 1) % 26;
      s = String.fromCharCode(65 + rem) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function buildWorksheetXml(rows) {
    const rowXml = rows
      .map((cells, rIdx) => {
        const rNum = rIdx + 1;
        const cellsXml = cells
          .map((val, cIdx) => {
            const ref = `${colLetter(cIdx)}${rNum}`;
            return `<c r="${ref}" t="inlineStr"><is><t>${escapeXml(val)}</t></is></c>`;
          })
          .join("");
        return `<row r="${rNum}">${cellsXml}</row>`;
      })
      .join("");

    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<sheetViews><sheetView rightToLeft="1" workbookViewId="0"/></sheetViews>' +
      `<sheetData>${rowXml}</sheetData>` +
      "</worksheet>"
    );
  }

  const CRC_TABLE = (() => {
    const table = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) {
        c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      }
      table[n] = c >>> 0;
    }
    return table;
  })();

  function crc32(bytes) {
    let c = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) {
      c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
    }
    return (c ^ 0xffffffff) >>> 0;
  }

  function buildStoredZip(entries) {
    const encoder = new TextEncoder();
    const localParts = [];
    const centralParts = [];
    let offset = 0;

    for (const entry of entries) {
      const nameBytes = encoder.encode(entry.name);
      const dataBytes = encoder.encode(entry.content);
      const crc = crc32(dataBytes);
      const size = dataBytes.length;

      const localHeader = new Uint8Array(30 + nameBytes.length);
      const lv = new DataView(localHeader.buffer);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(4, 20, true);
      lv.setUint16(6, 0x0800, true);
      lv.setUint16(8, 0, true);
      lv.setUint16(10, 0, true);
      lv.setUint16(12, 0, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, size, true);
      lv.setUint32(22, size, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      localHeader.set(nameBytes, 30);

      localParts.push(localHeader, dataBytes);

      const centralHeader = new Uint8Array(46 + nameBytes.length);
      const cv = new DataView(centralHeader.buffer);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint16(10, 0, true);
      cv.setUint16(12, 0, true);
      cv.setUint16(14, 0, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, size, true);
      cv.setUint32(24, size, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);
      cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true);
      cv.setUint16(36, 0, true);
      cv.setUint32(38, 0, true);
      cv.setUint32(42, offset, true);
      centralHeader.set(nameBytes, 46);

      centralParts.push(centralHeader);
      offset += localHeader.length + dataBytes.length;
    }

    const centralSize = centralParts.reduce((s, p) => s + p.length, 0);
    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, entries.length, true);
    ev.setUint16(10, entries.length, true);
    ev.setUint32(12, centralSize, true);
    ev.setUint32(16, offset, true);
    ev.setUint16(20, 0, true);

    return new Blob([...localParts, ...centralParts, eocd], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
  }

  function createXlsxBlob(rows) {
    const contentTypes =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      "</Types>";

    const rootRels =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      "</Relationships>";

    const workbook =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets><sheet name="الطلاب" sheetId="1" r:id="rId1"/></sheets>' +
      "</workbook>";

    const workbookRels =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      "</Relationships>";

    return buildStoredZip([
      { name: "[Content_Types].xml", content: contentTypes },
      { name: "_rels/.rels", content: rootRels },
      { name: "xl/workbook.xml", content: workbook },
      { name: "xl/_rels/workbook.xml.rels", content: workbookRels },
      { name: "xl/worksheets/sheet1.xml", content: buildWorksheetXml(rows) },
    ]);
  }

  function showToast(message, isError = false) {
    const existing = document.getElementById("examix-report-toast");
    if (existing) existing.remove();

    const toast = document.createElement("div");
    toast.id = "examix-report-toast";
    toast.textContent = message;
    Object.assign(toast.style, {
      position: "fixed",
      bottom: "72px",
      left: "20px",
      zIndex: "999999",
      background: isError ? "#b91c1c" : "#0f766e",
      color: "#fff",
      padding: "10px 16px",
      borderRadius: "10px",
      fontFamily: "Tahoma, Arial, sans-serif",
      fontSize: "13px",
      fontWeight: "bold",
      boxShadow: "0 6px 18px rgba(0,0,0,0.22)",
      direction: "rtl",
    });
    document.body.appendChild(toast);
    setTimeout(() => toast.remove(), 4500);
  }

  function injectFloatingButton() {
    if (document.getElementById("examix-report-export-btn")) return;

    const defaultLabel = "📊 تصدير الطلاب إلى Excel (إكزامكس)";
    const btn = document.createElement("button");
    btn.id = "examix-report-export-btn";
    btn.type = "button";
    btn.textContent = defaultLabel;
    Object.assign(btn.style, {
      position: "fixed",
      bottom: "20px",
      left: "20px",
      zIndex: "999999",
      background: "linear-gradient(135deg, #0d9488, #0f766e)",
      color: "#ffffff",
      border: "none",
      borderRadius: "12px",
      padding: "11px 18px",
      fontFamily: "Tahoma, Arial, sans-serif",
      fontSize: "13px",
      fontWeight: "bold",
      cursor: "pointer",
      boxShadow: "0 6px 18px rgba(13, 148, 136, 0.35)",
      direction: "rtl",
    });

    let isRunning = false;
    btn.addEventListener("click", async () => {
      if (isRunning) return;
      isRunning = true;
      btn.disabled = true;
      btn.style.opacity = "0.85";

      try {
        const result = await extractAllPages((statusText) => {
          btn.textContent = statusText;
        });

        if (!result) {
          showToast(
            'لم يتم العثور على جدول طلاب معروض. اضغط "عرض" أولاً ثم أعد المحاولة.',
            true,
          );
          return;
        }

        const { rows, pagesCount } = result;
        const blob = createXlsxBlob(rows);
        const now = new Date();
        const stamp = `${now.getFullYear()}${String(
          now.getMonth() + 1,
        ).padStart(2, "0")}${String(now.getDate()).padStart(2, "0")}_${String(
          now.getHours(),
        ).padStart(2, "0")}${String(now.getMinutes()).padStart(2, "0")}`;
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = `noor_students_${stamp}.xlsx`;
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 1000);

        showToast(
          `تم تصدير ${rows.length - 1} طالب (من ${pagesCount} صفحة) إلى ملف Excel بنجاح ✓`,
        );
      } finally {
        isRunning = false;
        btn.disabled = false;
        btn.style.opacity = "1";
        btn.textContent = defaultLabel;
      }
    });

    document.body.appendChild(btn);
  }

  injectFloatingButton();
})();
