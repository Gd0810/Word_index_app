(() => {
  const dropZone   = document.getElementById("dropZone");
  const fileInput  = document.getElementById("fileInput");
  const fileInfo   = document.getElementById("fileInfo");
  const fileName   = document.getElementById("fileName");
  const removeFile = document.getElementById("removeFile");
  const uploadErr  = document.getElementById("uploadError");
  const settingSec = document.getElementById("settings-section");
  const previewSec = document.getElementById("preview-section");
  const tocPreview = document.getElementById("tocPreview");
  const generateBtn= document.getElementById("generateBtn");
  const resultSec  = document.getElementById("result-section");
  const downloadLnk= document.getElementById("downloadLink");
  const startOver  = document.getElementById("startOver");
  const loader     = document.getElementById("loader");
  const loaderText = document.getElementById("loaderText");
  const tocTitleEl = document.getElementById("tocTitle");
  const formatEl   = document.getElementById("outputFormat");

  let uploadedFilename = null;
  let headingsData = [];

  // ── Drag & Drop ──
  dropZone.addEventListener("dragover", e => { e.preventDefault(); dropZone.classList.add("drag-over"); });
  dropZone.addEventListener("dragleave", () => dropZone.classList.remove("drag-over"));
  dropZone.addEventListener("drop", e => {
    e.preventDefault();
    dropZone.classList.remove("drag-over");
    const files = e.dataTransfer.files;
    if (files.length) handleFile(files[0]);
  });
  dropZone.addEventListener("click", () => fileInput.click());
  fileInput.addEventListener("change", () => { if (fileInput.files.length) handleFile(fileInput.files[0]); });

  removeFile.addEventListener("click", resetUpload);

  function showLoader(text = "Processing…") {
    loaderText.textContent = text;
    loader.style.display = "flex";
  }
  function hideLoader() { loader.style.display = "none"; }

  function showError(msg) {
    uploadErr.textContent = msg;
    uploadErr.style.display = "block";
  }
  function clearError() { uploadErr.style.display = "none"; uploadErr.textContent = ""; }

  function handleFile(file) {
    clearError();
    if (!file.name.endsWith(".docx")) {
      showError("Only .docx files are supported.");
      return;
    }

    fileName.textContent = file.name;
    fileInfo.style.display = "flex";

    const formData = new FormData();
    formData.append("file", file);

    showLoader("Reading document headings…");

    fetch("/upload", { method: "POST", body: formData })
      .then(r => r.json())
      .then(data => {
        hideLoader();
        if (data.error) { showError(data.error); return; }

        uploadedFilename = data.filename;
        headingsData = data.headings;
        renderPreview(headingsData);
        settingSec.style.display = "block";
        previewSec.style.display = "block";
        settingSec.scrollIntoView({ behavior: "smooth" });
      })
      .catch(() => { hideLoader(); showError("Upload failed. Please try again."); });
  }

  // ── Render TOC Preview ──
  function renderPreview(headings) {
    tocPreview.innerHTML = "";
    headings.forEach((h, i) => {
      const indent = (h.level - 1) * 18;
      const label = h.number ? `${h.number}  ${h.text}` : h.text;

      const row = document.createElement("div");
      row.className = `toc-row level-${h.level}`;
      row.style.paddingLeft = indent + "px";

      row.innerHTML = `
        <span class="toc-label" title="${escHtml(label)}">${escHtml(label)}</span>
        <span class="toc-dots"></span>
        <span class="toc-page"><input type="number" value="${h.page}" min="1" data-idx="${i}" /></span>
      `;
      tocPreview.appendChild(row);
    });

    // Sync page number changes back to headingsData
    tocPreview.querySelectorAll("input[type=number]").forEach(inp => {
      inp.addEventListener("change", () => {
        const idx = parseInt(inp.dataset.idx);
        headingsData[idx].page = parseInt(inp.value) || 1;
      });
    });
  }

  function escHtml(str) {
    return str.replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;");
  }

  // ── Generate ──
  generateBtn.addEventListener("click", () => {
    if (!uploadedFilename || !headingsData.length) return;

    const title = tocTitleEl.value.trim() || "Table of Contents";
    const format = formatEl.value;

    showLoader("Generating index file…");

    fetch("/generate", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        filename: uploadedFilename,
        headings: headingsData,
        format: format,
        title: title
      })
    })
      .then(r => r.json())
      .then(data => {
        hideLoader();
        if (data.error) { showError(data.error); return; }

        downloadLnk.href = `/download/${encodeURIComponent(data.download_file)}`;
        downloadLnk.download = data.download_file;
        resultSec.style.display = "block";
        resultSec.scrollIntoView({ behavior: "smooth" });
      })
      .catch(() => { hideLoader(); showError("Generation failed. Please try again."); });
  });

  // ── Start Over ──
  startOver.addEventListener("click", resetAll);

  function resetUpload() {
    fileInput.value = "";
    fileInfo.style.display = "none";
    fileName.textContent = "";
    clearError();
    settingSec.style.display = "none";
    previewSec.style.display = "none";
    resultSec.style.display = "none";
    tocPreview.innerHTML = "";
    uploadedFilename = null;
    headingsData = [];
  }

  function resetAll() {
    resetUpload();
    tocTitleEl.value = "Table of Contents";
    formatEl.value = "docx";
    window.scrollTo({ top: 0, behavior: "smooth" });
  }
})();
