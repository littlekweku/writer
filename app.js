import {
    saveDocument,
    getDocument,
    getAllDocuments,
    deleteDocument,
    createSnapshot,
    getSnapshots,
    restoreSnapshot,
    requestPersistentStorage,
    getStorageStatus
} from "./storage.js";
import { inspectDOCX } from "./integrity.js";
import { displayIntegrityReport } from "./integrity-ui.js";
import { DOCXEngine } from "./docx-engine.js";
import { DOCXPreservation } from "./docx-preservation.js";

(async () => {
  const $ = id => document.getElementById(id);

  const STORAGE_KEY = "emekel_writer_documents_v1";

  let documents = [];
  let activeId = null;
  let saveTimer = null;
  let currentView = "documents";
  let currentMode = "page";

  const editor = $("writingArea");

  function showToast(message) {
    let toast = $("toast");

    if (!toast) {
      toast = document.createElement("div");
      toast.id = "toast";
      toast.className = "toast";
      document.body.appendChild(toast);
    }

    toast.textContent = message;
    toast.classList.add("show");

    clearTimeout(toast.timer);
    toast.timer = setTimeout(() => toast.classList.remove("show"), 2600);
  }

  function openDialog(title) {
    $("dialogTitle").textContent = title;

    const dialog = $("messageDialog");
    if (!dialog.open) dialog.showModal();

    return $("dialogContent");
  }

  function getActive() {
    return documents.find(item => item.id === activeId) || null;
  }

  async function persist(doc) {
    try {
      Object.assign(doc, await saveDocument(doc));
      return true;
    } catch (error) {
      console.error("Save failed:", error);
      showToast("Unable to save document");
      return false;
    }
  }

  function cardActions(doc) {
    if (currentView === "trash") {
      return '<button data-act="restore">Restore</button>' +
        '<button data-act="purge">Delete forever</button>';
    }

    return '<button data-act="star">' + (doc.starred ? "★ Starred" : "☆ Star") + '</button>' +
      '<button data-act="trash">Trash</button>';
  }

  async function cardAction(doc, action) {
    if (action === "purge") {
      if (!confirm("Delete “" + doc.title + "” and all its saved versions permanently?")) return;

      await deleteDocument(doc.id);
      documents = documents.filter(item => item.id !== doc.id);
    } else {
      if (action === "star") doc.starred = !doc.starred;
      if (action === "trash") doc.trashed = true;
      if (action === "restore") doc.trashed = false;

      await persist(doc);
    }

    renderDocuments();
  }

  async function showHistory() {
    const doc = getActive();
    if (!doc) return;

    await saveActive();

    const versions = await getSnapshots(doc.id);
    const box = openDialog("Version history");

    box.innerHTML = versions.length
      ? ""
      : "<p>No saved versions yet. They are saved automatically while you write.</p>";

    versions.forEach(version => {
      const row = document.createElement("button");

      row.className = "secondary history-row";
      row.textContent = new Date(version.savedAt).toLocaleString() + " · " + version.title;

      row.onclick = async () => {
        await restoreSnapshot(version.id);
        Object.assign(doc, await getDocument(doc.id));
        openDocument(doc.id);
        $("messageDialog").close();
        showToast("Version restored");
      };

      box.appendChild(row);
    });
  }

  function uid() {
    return "doc_" + Date.now().toString(36) +
      Math.random().toString(36).slice(2, 7);
  }
  
  async function initialiseStorage() {
    try {
        await requestPersistentStorage();

        const documents = await getAllDocuments();

        console.log("Emekel Writer storage ready.");
        console.log("Documents:", documents.length);

        return documents;
    } catch (error) {
        console.error("Storage initialisation failed:", error);
        showToast("Storage could not be initialised");
        return [];
    }
  }
  
  async function openDOCXFile(file) {
    try {
      showToast("Opening " + file.name + "…");

      const [result, session] = await Promise.all([
        DOCXEngine.importDOCX(file),
        DOCXPreservation.open(file)
      ]);

      const notes = DOCXPreservation.getFeatureWarnings(session.id);
      DOCXPreservation.close(session.id);

      const now = new Date().toISOString();

      const doc = {
        id: uid(),
        title: result.title,
        content: result.html,
        createdAt: now,
        updatedAt: now,
        starred: false,
        original: file,
        source: { filename: file.name, notes }
      };

      documents.unshift(doc);
      await persist(doc);
      await createSnapshot(doc);
      openDocument(doc.id);

      const issues = [...new Set([
        ...notes,
        ...result.warnings.map(item => item.message)
      ])];

      if (issues.length) {
        showMessage(
          "Opened with notes",
          "Your original file is kept untouched. Some parts may not appear here or in exports:\n\n" +
          issues.join("\n")
        );
      } else {
        showToast("DOCX opened");
      }
    } catch (error) {
      console.error("DOCX import failed:", error);
      showMessage(
        "Could not open this DOCX",
        (error && error.message) || "The file may be damaged. Try Review, then Check a DOCX file."
      );
    }
  }

  async function exportCurrentDOCX() {
    try {
        const writingArea = document.getElementById("writingArea");

        if (!writingArea) {
            throw new Error("Writer editing area was not found.");
        }

        await saveActive();
        const title = $("docTitle").value.trim() || "Emekel Document";

        const result = await DOCXEngine.exportDOCX(
            writingArea.innerHTML,
            title
        );

        const check = await inspectDOCX(new File([result.blob], result.filename));

        if (check.summary.error) {
            result.warnings.push("The exported file did not pass the post-export check. Run Full check before sharing it.");
        }

        DOCXEngine.download(result.blob, result.filename);

        if (result.warnings.length) {
            showMessage("Exported with notes", result.warnings.join("\n"));
        }

        showToast("DOCX exported successfully");

    } catch (error) {
        console.error("DOCX export failed:", error);
        showToast("DOCX export failed");
    }
  }

  async function loadDocuments() {
    try {
      documents = await getAllDocuments();
    } catch (error) {
      console.error("Storage unavailable:", error);
      documents = [];
      showToast("Storage could not be opened");
    }

    // One-time copy of documents saved by the earlier preview version.
    try {
      if (localStorage.getItem("emekel_migrated") !== "1") {
        const legacy = JSON.parse(localStorage.getItem(STORAGE_KEY) || "[]");

        for (const doc of legacy) {
          if (doc && doc.id && !documents.some(item => item.id === doc.id)) {
            documents.push(await saveDocument(doc));
          }
        }

        localStorage.setItem("emekel_migrated", "1");
      }
    } catch (error) {
      console.error("Legacy import failed:", error);
    }

    await requestPersistentStorage();
  }

  function textContent(html) {
    const temp = document.createElement("div");
    temp.innerHTML = html;
    return temp.innerText || "";
  }

  function wordTotal(text) {
    return text.trim() ? text.trim().split(/\s+/).length : 0;
  }

  function escapeHTML(text) {
    return String(text).replace(/[&<>"']/g, char => ({
      "&": "&amp;",
      "<": "&lt;",
      ">": "&gt;",
      '"': "&quot;",
      "'": "&#39;"
    })[char]);
  }

  function showMessage(title, message) {
    $("dialogTitle").textContent = title;
    $("dialogContent").textContent = message;

    const dialog = $("messageDialog");

    if (dialog.showModal) {
      dialog.showModal();
    } else {
      alert(title + "\n" + message);
    }
  }

  function createDocument() {
    const now = new Date().toISOString();

    const doc = {
      id: uid(),
      title: "Untitled document",
      content: "<h1>Untitled document</h1><p><br></p>",
      createdAt: now,
      updatedAt: now,
      starred: false
    };

    documents.unshift(doc);
    persist(doc);
    openDocument(doc.id);
  }

  function openDocument(id) {
    const doc = documents.find(item => item.id === id);
    if (!doc) return;

    activeId = id;

    $("home").classList.add("hidden");
    $("editorView").classList.remove("hidden");

    $("docTitle").value = doc.title;
    editor.innerHTML = doc.content;

    $("breadcrumb").textContent = doc.title;
    $("originalBtn").classList.toggle("hidden", !doc.original);

    updateCounts();
    updateOutline();
    updateMode();

    localStorage.setItem("emekel_writer_active", id);
  }

  function closeDocument() {
    saveActive();

    activeId = null;

    $("editorView").classList.add("hidden");
    $("home").classList.remove("hidden");

    renderDocuments();
    $("breadcrumb").textContent = "My documents";
  }
  
  let snapshotTimer;

  function scheduleRecoverySnapshot() {
    clearTimeout(snapshotTimer);

    snapshotTimer = setTimeout(async () => {
      const doc = getActive();
      if (!doc) return;

      try {
        await saveActive();
        await createSnapshot(doc);
      } catch (error) {
        console.error("Recovery snapshot failed:", error);
      }
    }, 30000);
  }

  editor.addEventListener("input", scheduleRecoverySnapshot);

  async function saveActive() {
    const doc = getActive();
    if (!doc) return;

    doc.title = $("docTitle").value.trim() || "Untitled document";
    doc.content = editor.innerHTML;

    const ok = await persist(doc);

    $("saveStatus").textContent = ok ? "● Saved" : "● Save problem";
    $("breadcrumb").textContent = doc.title;

    renderDocuments();
  }

  function scheduleSave() {
    $("saveStatus").textContent = "● Saving…";

    clearTimeout(saveTimer);

    saveTimer = setTimeout(saveActive, 600);
  }

  function renderDocuments() {
    const grid = $("documents");
    grid.innerHTML = "";

    let list = documents.filter(
      doc => Boolean(doc.trashed) === (currentView === "trash")
    );

    if (currentView === "recent") {
      list.sort((a, b) =>
        new Date(b.updatedAt) - new Date(a.updatedAt)
      );
    }

    if (currentView === "starred") {
      list = list.filter(doc => doc.starred);
    }

    $("docCount").textContent =
      list.length + " documents";

    $("empty").classList.toggle("hidden", list.length > 0);
    grid.classList.toggle("hidden", list.length === 0);

    list.forEach(doc => {
      const card = document.createElement("div");
      card.className = "doc-card";

      card.innerHTML = `
        <div class="doc-preview">
          <div class="preview-line"></div>
          <div class="preview-line"></div>
          <div class="preview-line"></div>
        </div>
        <strong>${escapeHTML(doc.title)}</strong>
        <small>Edited ${new Date(doc.updatedAt).toLocaleString()}</small>
        <div class="card-actions">${cardActions(doc)}</div>
      `;

      card.onclick = event => {
        const action = event.target.closest("[data-act]")?.dataset.act;

        if (action) {
          cardAction(doc, action);
        } else if (currentView !== "trash") {
          openDocument(doc.id);
        }
      };

      grid.appendChild(card);
    });
  }

  function updateCounts() {
    const text = textContent(editor.innerHTML);
    const words = wordTotal(text);

    $("words").textContent = words;
    $("characters").textContent = text.length;
    $("footerWords").textContent = words + " words";
  }

  function updateOutline() {
    const outline = $("outline");
    outline.innerHTML = "";

    const headings = editor.querySelectorAll(
      "h1, h2, h3"
    );

    if (!headings.length) {
      outline.textContent = "Headings will appear here.";
      return;
    }

    headings.forEach(heading => {
      const button = document.createElement("button");

      button.textContent = heading.innerText;
      button.style.paddingLeft =
        heading.tagName === "H2" ? "18px" :
        heading.tagName === "H3" ? "28px" : "7px";

      button.onclick = () => {
        heading.scrollIntoView({
          behavior: "smooth",
          block: "center"
        });
      };

      outline.appendChild(button);
    });
  }

  function updateMode() {
    $("page").classList.toggle(
      "flow",
      currentMode === "flow"
    );

    $("modeLabel").textContent =
      currentMode === "page" ? "Page" : "Flow";

    $("footerMode").textContent =
      currentMode === "page" ? "Page mode" : "Flow mode";

    document.querySelectorAll(".mode").forEach(button => {
      button.classList.toggle(
        "active",
        button.dataset.mode === currentMode
      );
    });
  }

  function command(name, value = null) {
    editor.focus();
    document.execCommand(name, false, value);

    scheduleSave();
    updateCounts();
    updateOutline();
  }

  function changeToolbar(id) {
    [
      "fileTools",
      "homeTools",
      "insertTools",
      "layoutTools",
      "reviewTools"
    ].forEach(toolbar => {
      $(toolbar).classList.add("hidden");
    });

    $(id).classList.remove("hidden");

    document.querySelectorAll(".tab").forEach(tab => {
      tab.classList.toggle(
        "active",
        tab.dataset.toolbar === id
      );
    });
  }

  async function checkDocument() {
    const current = getActive();

    if (current && current.original) {
      const box = openDialog("Full document check");
      box.textContent = "Inspecting…";

      try {
        displayIntegrityReport(await inspectDOCX(current.original), box);
      } catch (error) {
        box.textContent = "The inspection could not be completed.";
      }

      return;
    }

    const issues = [];

    if (!editor.innerText.trim()) {
      issues.push("The document appears to be empty.");
    }

    if (editor.querySelector("table")) {
      issues.push("Tables detected. Advanced table validation is not yet implemented.");
    }

    if (editor.querySelector("img")) {
      issues.push("Images detected. Advanced image and resource validation is not yet implemented.");
    }

    issues.push(
      "This is a preliminary check. Full DOCX structural validation and cross-editor testing are not yet available."
    );

    showMessage(
      "Preliminary document health",
      issues.join("\n\n")
    );
  }

  function download(blob, filename) {
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");

    link.href = url;
    link.download = filename;
    link.click();

    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  function exportHTML() {
    if (!activeId) return;

    saveActive();

    const title = $("docTitle").value;

    const html = `<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<title>${escapeHTML(title)}</title>
<style>
body {
  max-width: 800px;
  margin: 50px auto;
  padding: 0 25px;
  font: 16px/1.7 Georgia, serif;
}
table {
  border-collapse: collapse;
  width: 100%;
}
td, th {
  border: 1px solid #999;
  padding: 8px;
}
img { max-width: 100%; }
</style>
</head>
<body>
${editor.innerHTML}
</body>
</html>`;

    download(
      new Blob([html], { type: "text/html" }),
      title + ".html"
    );
  }

  function openTextFile(file) {
    if (!file) return;

    const extension = file.name
      .split(".")
      .pop()
      .toLowerCase();

    if (!["txt", "html", "htm", "md"].includes(extension)) {
      showMessage(
        "Format not available yet",
        "This preview can directly open TXT, HTML and Markdown files. DOCX, PDF, OCR and other formats are planned for the Universal File Reader."
      );
      return;
    }

    const reader = new FileReader();

    reader.onload = () => {
      let content = String(reader.result || "");

      if (extension === "txt" || extension === "md") {
        content = "<p>" +
          escapeHTML(content).replace(/\r?\n/g, "<br>") +
          "</p>";
      }

      if (extension === "html" || extension === "htm") {
        const parsed = new DOMParser().parseFromString(
          content,
          "text/html"
        );
        content = parsed.body.innerHTML;
      }

      const now = new Date().toISOString();

      const doc = {
        id: uid(),
        title: file.name.replace(/\.[^.]+$/, ""),
        content,
        createdAt: now,
        updatedAt: now,
        starred: false
      };

      documents.unshift(doc);
      persist(doc);
      openDocument(doc.id);
    };

    reader.readAsText(file);
  }

  // Document creation
  $("newDoc").onclick = createDocument;
  $("createDoc").onclick = createDocument;
  $("firstDoc").onclick = createDocument;

  // Navigation
  $("backBtn").onclick = closeDocument;

  // Saving
  $("docTitle").addEventListener("input", scheduleSave);
  editor.addEventListener("input", () => {
    scheduleSave();
    updateCounts();
    updateOutline();
  });

  // Formatting
  document.querySelectorAll("[data-cmd]").forEach(button => {
    button.onclick = () => command(button.dataset.cmd);
  });

  $("styleSelect").onchange = event => {
    command("formatBlock", event.target.value);
  };

  $("sizeSelect").onchange = event => {
    command("fontSize", event.target.value);
  };

  // Toolbars
  document.querySelectorAll("[data-toolbar]").forEach(button => {
    button.onclick = () => changeToolbar(button.dataset.toolbar);
  });

  // View modes
  document.querySelectorAll(".mode").forEach(button => {
    button.onclick = () => {
      currentMode = button.dataset.mode;
      updateMode();
    };
  });

  // Tables
  $("addTable").onclick = () => {
    const rows = Math.max(1, Math.min(
      15, Number(prompt("Number of rows:", "3")) || 3
    ));

    const columns = Math.max(1, Math.min(
      8, Number(prompt("Number of columns:", "3")) || 3
    ));

    let html = "<table><tbody>";

    for (let row = 0; row < rows; row++) {
      html += "<tr>";

      for (let col = 0; col < columns; col++) {
        html += "<td></td>";
      }

      html += "</tr>";
    }

    html += "</tbody></table><p><br></p>";

    command("insertHTML", html);
  };

  // Images
  $("addImage").onclick = () => $("imageInput").click();

  $("imageInput").onchange = event => {
    const file = event.target.files[0];
    if (!file) return;

    if (file.size > 2 * 1024 * 1024) {
      showMessage(
        "Image too large",
        "This preview accepts images up to 2 MB."
      );
      return;
    }

    const reader = new FileReader();

    reader.onload = () => {
      command(
        "insertHTML",
        `<img src="${reader.result}" alt="${escapeHTML(file.name)}"><p><br></p>`
      );
    };

    reader.readAsDataURL(file);
    event.target.value = "";
  };

  // Links
  $("addLink").onclick = () => {
    const url = prompt("Enter a complete web address:");

    if (url && /^https?:\/\//i.test(url)) {
      command("createLink", url);
    } else if (url) {
      showMessage(
        "Invalid link",
        "Use an address beginning with https:// or http://."
      );
    }
  };

  // Page break
  $("addBreak").onclick = () => {
    command(
      "insertHTML",
      '<hr style="page-break-after:always;break-after:page"><p><br></p>'
    );
  };

  // Word count
  function showWordCount() {
    const text = textContent(editor.innerHTML);

    showMessage(
      "Word count",
      wordTotal(text) + " words\n" +
      text.length + " characters"
    );
  }

  $("wordCountBtn").onclick = showWordCount;
  $("outlineCount").onclick = showWordCount;

  // Document health
  $("healthBtn").onclick = checkDocument;
  $("checkBtn").onclick = checkDocument;
  $("outlineHealth").onclick = checkDocument;

  // Export
  $("exportBtn").onclick = exportHTML;

  // Open files
  $("openFile").onclick = () => $("fileInput").click();

  $("fileInput").onchange = event => {
    const picked = event.target.files[0];

    if (picked && /\.docx$/i.test(picked.name)) {
      openDOCXFile(picked);
    } else {
      openTextFile(picked);
    }
    event.target.value = "";
  };

  // Dialog
  $("closeDialog").onclick = () => $("messageDialog").close();
  $("okayBtn").onclick = () => $("messageDialog").close();

  // Mobile navigation
  $("menuBtn").onclick = () => {
    $("sidebar").classList.toggle("open");
  };

  document.querySelectorAll(".nav").forEach(button => {
    button.onclick = () => {
      currentView = button.dataset.view;

      $("breadcrumb").textContent = button.textContent.trim();
      $("listTitle").textContent = button.textContent.trim();

      document.querySelectorAll(".nav").forEach(nav => {
        nav.classList.remove("active");
      });

      button.classList.add("active");
      $("sidebar").classList.remove("open");

      renderDocuments();
    };
  });

  // Initial loading
  await loadDocuments();
  renderDocuments();

  const lastId = localStorage.getItem("emekel_writer_active");

  if (lastId && documents.some(doc => doc.id === lastId)) {
    openDocument(lastId);
  }

  // Save before leaving the page
  window.addEventListener("beforeunload", () => {
    if (activeId) saveActive();
  });


async function runDocumentIntegrityCheck(file) {
    const reportContainer = openDialog("Document integrity");

    reportContainer.textContent = "Inspecting document...";

    try {
        const report = await inspectDOCX(file);

        displayIntegrityReport(report, reportContainer);

        return report;
    } catch (error) {
        console.error("Integrity inspection failed:", error);
        reportContainer.textContent =
            "The integrity inspection could not be completed.";
    }
}

const integrityFile = document.getElementById("integrityFile");

integrityFile?.addEventListener("change", async event => {
    const file = event.target.files?.[0];

    if (file) {
        await runDocumentIntegrityCheck(file);
    }

    event.target.value = "";
});

document.getElementById("docxImport")
    ?.addEventListener("change", async event => {
        const file = event.target.files?.[0];

        if (file) await openDOCXFile(file);

        event.target.value = "";
    });

document.getElementById("docxExport")
    ?.addEventListener("click", exportCurrentDOCX);

$("exportHtml2").onclick = exportHTML;
$("historyBtn").onclick = showHistory;
$("checkFileBtn").onclick = () => $("integrityFile").click();

$("saveVersionBtn").onclick = async () => {
  const doc = getActive();
  if (!doc) return;

  await saveActive();
  await createSnapshot(doc);
  showToast("Version saved");
};

$("originalBtn").onclick = () => {
  const doc = getActive();

  if (doc && doc.original) {
    DOCXEngine.download(doc.original, (doc.source && doc.source.filename) || doc.title + ".docx");
  }
};

// Phones often skip beforeunload, so save as soon as the app is backgrounded.
document.addEventListener("visibilitychange", () => {
  if (document.hidden && activeId) saveActive();
});

let installEvent = null;

window.addEventListener("beforeinstallprompt", event => {
  event.preventDefault();
  installEvent = event;
  $("installBtn").classList.remove("hidden");
});

$("installBtn").onclick = async () => {
  if (!installEvent) return;

  installEvent.prompt();
  await installEvent.userChoice;

  installEvent = null;
  $("installBtn").classList.add("hidden");
};

if ("serviceWorker" in navigator) {
  navigator.serviceWorker.register("./sw.js").catch(error => {
    console.warn("Offline support unavailable:", error);
  });
}

})();
