/* RE Tools — Clean Extensible Office Hub & Zero-Config PDF -> Word */

(() => {
  const state = {
    serverStatus: null,
    currentJobId: null,
    isConverting: false,
  };

  const el = {
    brandHomeLink: document.getElementById("brandHomeLink"),
    btnCopyLan: document.getElementById("btnCopyLan"),
    lanUrlText: document.getElementById("lanUrlText"),

    viewHome: document.getElementById("viewHome"),
    viewPdfToWord: document.getElementById("viewPdfToWord"),
    openPdfToWord: document.getElementById("openPdfToWord"),
    btnBackHome: document.getElementById("btnBackHome"),

    stageDrop: document.getElementById("stageDrop"),
    stageConverting: document.getElementById("stageConverting"),
    stageDone: document.getElementById("stageDone"),

    dropzone: document.getElementById("dropzone"),
    fileInput: document.getElementById("fileInput"),
    dropzoneMeta: document.getElementById("dropzoneMeta"),
    cleanupMinsText: document.getElementById("cleanupMinsText"),
    errorBanner: document.getElementById("errorBanner"),

    convertingTitle: document.getElementById("convertingTitle"),
    convertingSub: document.getElementById("convertingSub"),
    convertingFiles: document.getElementById("convertingFiles"),

    doneSub: document.getElementById("doneSub"),
    resultList: document.getElementById("resultList"),
    btnDownloadAll: document.getElementById("btnDownloadAll"),
    btnConvertMore: document.getElementById("btnConvertMore"),
    btnPurgeNow: document.getElementById("btnPurgeNow"),

    toast: document.getElementById("toast"),
  };

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function formatBytes(bytes) {
    if (!bytes) return "0 B";
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  let toastTimer = null;
  function showToast(msg) {
    el.toast.textContent = msg;
    el.toast.classList.remove("hidden");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.toast.classList.add("hidden"), 2600);
  }

  function showError(msg) {
    if (!msg) {
      el.errorBanner.classList.add("hidden");
      el.errorBanner.textContent = "";
      return;
    }
    el.errorBanner.textContent = msg;
    el.errorBanner.classList.remove("hidden");
  }

  // ===== Simple Hash Router (Extensible for Future Tools) =====
  function renderRoute() {
    const hash = window.location.hash || "#/";
    const isPdfTool = hash.startsWith("#/pdf-to-word");
    el.viewHome.classList.toggle("hidden", isPdfTool);
    el.viewPdfToWord.classList.toggle("hidden", !isPdfTool);
    document.title = isPdfTool
      ? "PDF → Word | RE Tools"
      : "RE Tools — ศูนย์รวมเครื่องมือสำนักงาน";
    window.scrollTo({ top: 0, behavior: "instant" });
  }

  function navigate(hash) {
    if (window.location.hash !== hash) {
      window.location.hash = hash;
    } else {
      renderRoute();
    }
  }

  // ===== Stage Management inside PDF -> Word =====
  function showStage(stage) {
    el.stageDrop.classList.toggle("hidden", stage !== "drop");
    el.stageConverting.classList.toggle("hidden", stage !== "converting");
    el.stageDone.classList.toggle("hidden", stage !== "done");
  }

  // ===== Server Status =====
  async function loadServerStatus() {
    try {
      const res = await fetch("/api/status");
      const data = await res.json();
      state.serverStatus = data;

      el.lanUrlText.textContent = data.lan_url.replace(/^https?:\/\//, "");
      el.dropzoneMeta.textContent = `รองรับหลายไฟล์พร้อมกัน • สูงสุด ${data.max_file_size_mb} MB / ไฟล์`;
      el.cleanupMinsText.textContent = String(data.auto_cleanup_minutes || 15);
    } catch {
      el.lanUrlText.textContent = "ออฟไลน์";
    }
  }

  // ===== Instant Auto-Convert on File Drop / Select =====
  async function handleFilesAndConvert(fileListObj) {
    if (state.isConverting) return;
    showError("");

    const incoming = Array.from(fileListObj || []);
    const pdfs = incoming.filter((f) => f.name.toLowerCase().endsWith(".pdf"));
    if (!pdfs.length) {
      showError("กรุณาเลือกไฟล์นามสกุล .pdf เท่านั้น");
      return;
    }

    state.isConverting = true;
    showStage("converting");
    el.convertingTitle.textContent =
      pdfs.length === 1
        ? "กำลังแปลงไฟล์ PDF เป็น Word..."
        : `กำลังแปลง ${pdfs.length} ไฟล์ PDF เป็น Word...`;
    el.convertingSub.textContent =
      "ระบบกำลังจัดตาราง รูปภาพ และตรวจสอบสระภาษาไทยให้อัตโนมัติ รอสักครู่...";
    el.convertingFiles.innerHTML = pdfs
      .map((f) => `<span class="file-pill">${escapeHtml(f.name)} (${formatBytes(f.size)})</span>`)
      .join("");

    const formData = new FormData();
    for (const f of pdfs) {
      formData.append("files", f);
    }
    // Zero-config smart_auto: server automatically picks optimal offline/Gemini 3.5 Flash-Lite path
    formData.append("mode", "smart_auto");
    formData.append("font_policy", "keep");
    formData.append("fix_thai", "true");

    try {
      const res = await fetch("/api/convert", {
        method: "POST",
        body: formData,
      });
      const data = await res.json();
      if (!res.ok) {
        throw new Error(data.detail || "ไม่สามารถแปลงไฟล์ได้ กรุณาลองใหม่อีกครั้ง");
      }
      state.currentJobId = data.job_id;
      renderResults(data);
      showStage("done");
    } catch (err) {
      showStage("drop");
      showError(err.message || "เกิดข้อผิดพลาดระหว่างแปลงไฟล์");
    } finally {
      state.isConverting = false;
    }
  }

  function renderResults(data) {
    el.doneSub.textContent = `พร้อมดาวน์โหลดแล้ว • ไฟล์จะถูกลบออกจากเซิร์ฟเวอร์อัตโนมัติใน ${data.expires_in_minutes} นาที`;

    if (data.is_batch && data.bundle_download_url) {
      el.btnDownloadAll.href = data.bundle_download_url;
      el.btnDownloadAll.classList.remove("hidden");
    } else {
      el.btnDownloadAll.classList.add("hidden");
    }

    el.resultList.innerHTML = (data.results || [])
      .map((r) => {
        const metaParts = [
          `${r.page_count} หน้า`,
          formatBytes(r.output_size_bytes),
          `${r.elapsed_seconds} วินาที`,
        ];
        if (r.cmap_glyphs_repaired > 0 || r.thai_fixes > 0) {
          metaParts.push("ซ่อมสระ/ฟอนต์ไทยแล้ว");
        }
        const warningsHtml = (r.warnings || [])
          .map((w) => `<p class="result-warning">${escapeHtml(w)}</p>`)
          .join("");

        return `
          <div class="result-row">
            <div class="result-info">
              <span class="doc-chip doc-chip--word">W</span>
              <div class="result-text">
                <span class="result-filename" title="${escapeHtml(r.output_filename)}">${escapeHtml(r.output_filename)}</span>
                <div class="result-meta">${metaParts.map((m) => `<span>${escapeHtml(m)}</span>`).join(" • ")}</div>
              </div>
            </div>
            <a class="btn-primary" href="${r.download_url}" download>
              <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2">
                <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
                <polyline points="7 10 12 15 17 10"/>
                <line x1="12" y1="15" x2="12" y2="3"/>
              </svg>
              <span>ดาวน์โหลด Word</span>
            </a>
            ${warningsHtml}
          </div>
        `;
      })
      .join("");
  }

  async function purgeCurrentJob() {
    if (!state.currentJobId) return;
    try {
      await fetch(`/api/jobs/${state.currentJobId}`, { method: "DELETE" });
      state.currentJobId = null;
      showStage("drop");
      showToast("ลบไฟล์ออกจากเซิร์ฟเวอร์เรียบร้อยแล้ว");
    } catch {
      showToast("ไม่สามารถลบไฟล์ได้ในขณะนี้");
    }
  }

  // ===== Event Bindings =====
  window.addEventListener("hashchange", renderRoute);
  el.openPdfToWord.addEventListener("click", () => {
    showError("");
    showStage("drop");
    navigate("#/pdf-to-word");
  });
  el.btnBackHome.addEventListener("click", () => navigate("#/"));

  el.dropzone.addEventListener("click", () => el.fileInput.click());
  el.dropzone.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      el.fileInput.click();
    }
  });
  el.fileInput.addEventListener("change", (e) => {
    if (e.target.files?.length) {
      handleFilesAndConvert(e.target.files);
      el.fileInput.value = "";
    }
  });

  ["dragenter", "dragover"].forEach((evt) => {
    el.dropzone.addEventListener(evt, (e) => {
      e.preventDefault();
      el.dropzone.classList.add("is-dragover");
    });
  });
  ["dragleave", "drop"].forEach((evt) => {
    el.dropzone.addEventListener(evt, (e) => {
      e.preventDefault();
      el.dropzone.classList.remove("is-dragover");
    });
  });
  el.dropzone.addEventListener("drop", (e) => {
    if (e.dataTransfer?.files?.length) {
      handleFilesAndConvert(e.dataTransfer.files);
    }
  });

  el.btnConvertMore.addEventListener("click", () => {
    showError("");
    showStage("drop");
  });
  el.btnPurgeNow.addEventListener("click", purgeCurrentJob);

  el.btnCopyLan.addEventListener("click", async () => {
    const url = state.serverStatus?.lan_url;
    if (!url) return;
    try {
      await navigator.clipboard.writeText(url);
      showToast(`คัดลอกลิงก์ ${url} แล้ว`);
    } catch {
      showToast(url);
    }
  });

  // Boot
  renderRoute();
  loadServerStatus();
})();
