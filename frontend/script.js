const LOCAL_API = "http://127.0.0.1:8000";
const API_BASE = (() => {
    if (window.EASYLEARN_API_URL) return window.EASYLEARN_API_URL;
    if (location.protocol === "file:") return LOCAL_API;
    const localHosts = ["localhost", "127.0.0.1", "0.0.0.0", "[::1]"];
    if (localHosts.includes(location.hostname) && location.port !== "8000") return LOCAL_API;
    return "";
})().replace(/\/$/, "");

const MAX_UPLOAD_MB = 3;
const REQUEST_TIMEOUT_MS = 180000;
const FILE_TYPES = {
    ".pdf": "pdf",
    ".docx": "docx",
    ".pptx": "ppt",
    ".xlsx": "xlsx",
    ".txt": "txt",
    ".md": "md",
    ".markdown": "md",
    ".csv": "csv",
    ".tsv": "tsv",
    ".json": "json",
    ".html": "html",
    ".htm": "html",
    ".xml": "xml"
};

let currentNotesData = null;
let currentFont = "font-kalam";
let isLinedPaper = true;
let currentInputType = "topic";
let selectedFile = null;
let selectedFileBase64 = "";
let isReadingFile = false;
let isGenerating = false;
let requestSequence = 0;
let toastTimer = null;

const $ = (id) => document.getElementById(id);
// Lets the stylesheet apply scroll animations only when JavaScript is running.
document.documentElement?.classList.add("js");
const prefersReducedMotion = window.matchMedia && window.matchMedia("(prefers-reduced-motion: reduce)").matches;
const fileExtension = (name) => name.slice(name.lastIndexOf(".")).toLowerCase();

window.addEventListener("DOMContentLoaded", () => {
    document.querySelectorAll("[role='tab']").forEach((tab) => {
        tab.addEventListener("click", () => switchInputType(tab.dataset.inputType));
        tab.addEventListener("keydown", handleTabKeys);
    });

    $("topicInput").addEventListener("input", updateGenerateButtons);
    $("topicInput").addEventListener("keydown", (event) => {
        if (event.key === "Enter" && !event.isComposing) {
            event.preventDefault();
            generateNotes();
        }
    });
    $("generateBtnTopic").addEventListener("click", generateNotes);
    $("generateBtnDoc").addEventListener("click", generateNotes);
    $("generateBtnText").addEventListener("click", generateNotes);
    $("pasteInput").addEventListener("input", updateGenerateButtons);
    $("clearPasteBtn").addEventListener("click", () => {
        if (isGenerating) return;
        $("pasteInput").value = "";
        updateGenerateButtons();
        $("pasteInput").focus();
    });

    document.querySelectorAll("[data-topic]").forEach((button) => {
        button.addEventListener("click", () => {
            if (isGenerating) return;
            switchInputType("topic");
            $("topicInput").value = button.dataset.topic;
            updateGenerateButtons();
            generateNotes();
        });
    });

    const input = $("documentFile");
    const zone = $("documentDropZone");
    input.addEventListener("change", () => {
        if (input.files?.[0]) handleDocumentFile(input.files[0]);
    });
    zone.addEventListener("keydown", (event) => {
        if (event.key === "Enter" || event.key === " ") {
            event.preventDefault();
            input.click();
        }
    });
    ["dragenter", "dragover"].forEach((name) => zone.addEventListener(name, (event) => {
        event.preventDefault();
        if (!isGenerating) zone.classList.add("drag-over");
    }));
    ["dragleave", "dragend"].forEach((name) => zone.addEventListener(name, () => zone.classList.remove("drag-over")));
    zone.addEventListener("drop", (event) => {
        event.preventDefault();
        zone.classList.remove("drag-over");
        if (!isGenerating && event.dataTransfer.files?.[0]) handleDocumentFile(event.dataTransfer.files[0]);
    });
    $("removeFileBtn").addEventListener("click", clearSelectedFile);

    // Optional personal API key: kept only in this tab's memory, never saved anywhere.
    const keyInput = $("apiKeyInput");
    keyInput.value = ""; // Don't let the browser restore an old value
    keyInput.addEventListener("input", updateApiKeyStatus);
    $("toggleKeyBtn").addEventListener("click", () => {
        const show = keyInput.type === "password";
        keyInput.type = show ? "text" : "password";
        $("toggleKeyBtn").textContent = show ? "Hide" : "Show";
        $("toggleKeyBtn").setAttribute("aria-pressed", String(show));
    });
    $("clearKeyBtn").addEventListener("click", () => {
        keyInput.value = "";
        keyInput.type = "password";
        $("toggleKeyBtn").textContent = "Show";
        $("toggleKeyBtn").setAttribute("aria-pressed", "false");
        updateApiKeyStatus();
        showToast("Key removed. Using EasyLearn's shared key.");
    });
    // Wipe the key when the page is closed, refreshed, or stored in the back/forward cache.
    window.addEventListener("pagehide", () => { keyInput.value = ""; });

    // Links from the "How to use" page can pre-fill a topic (?topic=...) or open the key panel (#apiKeyPanel).
    const presetTopic = new URLSearchParams(location.search).get("topic");
    if (presetTopic) {
        $("topicInput").value = presetTopic.slice(0, 150);
        updateGenerateButtons();
    }
    if (location.hash === "#apiKeyPanel") openApiKeyPanel();

    setUpPageInteractions();

    updateGenerateButtons();
});

// Accepts both Google key formats: older standard keys ("AIza…") and the newer auth keys ("AQ.…"),
// which contain dots. Keys never contain spaces.
const API_KEY_PATTERN = /^[A-Za-z0-9._-]{20,300}$/;

/** Clean up common copy-paste extras: invisible characters, quotes, or a "GEMINI_API_KEY=" prefix. */
function normalizeApiKey(raw) {
    let value = raw.replace(/[\u200B-\u200D\uFEFF\u00A0]/g, "").trim();
    value = value.replace(/^(?:GEMINI_API_KEY|GOOGLE_API_KEY)\s*=\s*/i, "");
    value = value.replace(/^["'`]+|["'`]+$/g, "").trim();
    return value;
}

/** Returns the visitor's key, "" when empty, or null when what they typed isn't a valid key. */
function getUserApiKey() {
    const value = normalizeApiKey($("apiKeyInput").value);
    if (!value) return "";
    return API_KEY_PATTERN.test(value) ? value : null;
}

function updateApiKeyStatus() {
    const key = getUserApiKey();
    const status = $("apiKeyStatus");
    const error = $("apiKeyError");
    $("apiKeyInput").classList.toggle("invalid", key === null);
    if (key === null) {
        status.textContent = "Key not valid";
        status.classList.remove("active");
        error.textContent = "This doesn't look like a Gemini API key. Keys start with \"AQ.\" or \"AIza\" and contain only letters, numbers, \".\", \"-\" and \"_\", with no spaces.";
        error.hidden = false;
    } else {
        status.textContent = key ? "✓ Using your key" : "Using EasyLearn's shared key";
        status.classList.toggle("active", Boolean(key));
        error.hidden = true;
        error.textContent = "";
    }
}

/** Scroll animations, active nav link, back-to-top button, rotating examples and shortcut buttons. */
function setUpPageInteractions() {
    // "Start now" style buttons: scroll to the form, then put the cursor in the topic box.
    document.querySelectorAll("[data-focus-topic]").forEach((link) => link.addEventListener("click", () => {
        if (isGenerating) return;
        if (currentInputType !== "topic") switchInputType("topic");
        setTimeout(() => $("topicInput").focus({ preventScroll: true }), prefersReducedMotion ? 0 : 450);
    }));
    document.querySelectorAll("[data-open-key]").forEach((button) => button.addEventListener("click", openApiKeyPanel));

    // Links to #privacy open that answer.
    const openPrivacy = () => { if (location.hash === "#privacy" && $("privacy")) $("privacy").open = true; };
    window.addEventListener("hashchange", openPrivacy);
    openPrivacy();

    // Sections fade in as they scroll into view.
    const revealItems = document.querySelectorAll(".reveal");
    if (prefersReducedMotion || !("IntersectionObserver" in window)) {
        revealItems.forEach((item) => item.classList.add("visible"));
    } else {
        const revealer = new IntersectionObserver((entries) => entries.forEach((entry) => {
            if (entry.isIntersecting) {
                entry.target.classList.add("visible");
                revealer.unobserve(entry.target);
            }
        }), { threshold: 0.15 });
        revealItems.forEach((item) => revealer.observe(item));
    }

    // Highlight the nav link for the part of the page you're looking at.
    const howTo = $("how-to-use");
    if (howTo && "IntersectionObserver" in window) {
        const navLinks = document.querySelectorAll("[data-nav]");
        new IntersectionObserver(([entry]) => {
            const current = entry.isIntersecting ? "how-to-use" : "create";
            navLinks.forEach((link) => {
                if (link.dataset.nav === current) link.setAttribute("aria-current", "true");
                else link.removeAttribute("aria-current");
            });
        }, { rootMargin: "-45% 0px -45% 0px" }).observe(howTo);
    }

    // Back-to-top button after scrolling down.
    const backToTop = $("backToTop");
    if (backToTop) {
        const toggle = () => { backToTop.hidden = window.scrollY < 700; };
        window.addEventListener("scroll", toggle, { passive: true });
        backToTop.addEventListener("click", () => window.scrollTo({ top: 0, behavior: prefersReducedMotion ? "auto" : "smooth" }));
        toggle();
    }

    // Rotate example topics in the empty topic box.
    if (!prefersReducedMotion) {
        const examples = ["e.g. Photosynthesis for class 10", "e.g. Integration formulas", "e.g. Newton's laws of motion",
            "e.g. Python dictionaries", "e.g. ODVC formulas", "e.g. French Revolution causes"];
        let index = 0;
        setInterval(() => {
            const input = $("topicInput");
            if (input.value || document.activeElement === input) return;
            index = (index + 1) % examples.length;
            input.placeholder = examples[index];
        }, 2800);
    }
}

function handleTabKeys(event) {
    const tabs = [...document.querySelectorAll("[role='tab']")];
    const index = tabs.indexOf(event.currentTarget);
    let next = null;
    if (["ArrowRight", "ArrowDown"].includes(event.key)) next = tabs[(index + 1) % tabs.length];
    if (["ArrowLeft", "ArrowUp"].includes(event.key)) next = tabs[(index - 1 + tabs.length) % tabs.length];
    if (event.key === "Home") next = tabs[0];
    if (event.key === "End") next = tabs[tabs.length - 1];
    if (next) {
        event.preventDefault();
        switchInputType(next.dataset.inputType);
        next.focus();
    }
}

function switchInputType(type) {
    if (isGenerating || !["topic", "document", "text"].includes(type)) return;
    currentInputType = type;
    document.querySelectorAll("[role='tab']").forEach((tab) => {
        const active = tab.dataset.inputType === type;
        tab.classList.toggle("active", active);
        tab.setAttribute("aria-selected", String(active));
        tab.tabIndex = active ? 0 : -1;
    });
    $("topicPanel").hidden = type !== "topic";
    $("documentPanel").hidden = type !== "document";
    $("textPanel").hidden = type !== "text";
    updateGenerateButtons();
    if (type === "topic") $("topicInput").focus();
    else if (type === "text") $("pasteInput").focus();
    else $("documentDropZone").focus();
}

async function handleDocumentFile(file) {
    clearSelectedFile(false);
    clearFileError();
    const extension = fileExtension(file.name);

    if ([".doc", ".ppt"].includes(extension)) {
        showFileError(`Old ${extension.toUpperCase()} files are not supported. Save the file as ${extension}x and upload it again.`);
        return;
    }
    if (!FILE_TYPES[extension]) {
        showFileError("This file type is not supported. Choose one of the formats listed below the upload box.");
        return;
    }
    if (file.size === 0) {
        showFileError("This file is empty.");
        return;
    }
    if (file.size > MAX_UPLOAD_MB * 1024 * 1024) {
        showFileError(`This file is too large. Choose a file under ${MAX_UPLOAD_MB} MB.`);
        return;
    }

    isReadingFile = true;
    $("documentDropZone").setAttribute("aria-busy", "true");
    $("documentDropZone").querySelector(".dropzone-title").textContent = "Reading your file…";
    updateGenerateButtons();

    try {
        selectedFileBase64 = await readFileAsBase64(file);
        selectedFile = file;
        $("documentFileName").textContent = file.name;
        $("documentFileSize").textContent = `${formatBytes(file.size)} · ${extension.slice(1).toUpperCase()}`;
        $("selectedFile").hidden = false;
        showToast("✅ File ready to analyze");
    } catch (error) {
        console.error("File read error:", error);
        clearSelectedFile(false);
        showFileError("The browser could not read this file. Please choose it again.");
    } finally {
        isReadingFile = false;
        $("documentDropZone").removeAttribute("aria-busy");
        $("documentDropZone").querySelector(".dropzone-title").textContent = "Choose a file or drop it here";
        updateGenerateButtons();
    }
}

function readFileAsBase64(file) {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(String(reader.result).split(",")[1] || "");
        reader.onerror = () => reject(reader.error || new Error("File read failed"));
        reader.onabort = () => reject(new Error("File read cancelled"));
        reader.readAsDataURL(file);
    });
}

function clearSelectedFile(resetInput = true) {
    selectedFile = null;
    selectedFileBase64 = "";
    $("selectedFile").hidden = true;
    $("documentFileName").textContent = "";
    $("documentFileSize").textContent = "";
    if (resetInput) $("documentFile").value = "";
    clearFileError();
    updateGenerateButtons();
}

function showFileError(message) {
    const box = $("fileError");
    box.textContent = message;
    box.hidden = false;
    showToast(`⚠️ ${message}`);
}
function clearFileError() { $("fileError").hidden = true; $("fileError").textContent = ""; }
function formatBytes(bytes) { return bytes < 1024 * 1024 ? `${Math.max(1, Math.round(bytes / 1024))} KB` : `${(bytes / 1024 / 1024).toFixed(1)} MB`; }

// Pasted text: same limits as the server. Timestamps like "12:45" aren't counted as words.
const MIN_PASTE_WORDS = 40;
const MAX_PASTE_CHARS = 250000;
const countWords = (text) => (text.replace(/\b\d{1,2}(?::\d{2}){1,2}\b/g, " ").match(/[\p{L}\p{N}_]+/gu) || []).length;

function updatePasteCount() {
    const text = $("pasteInput").value;
    const words = countWords(text);
    const tooLong = text.length > MAX_PASTE_CHARS;
    const counter = $("pasteCount");
    counter.textContent = tooLong
        ? `${words.toLocaleString()} words · too long, please paste up to about 40,000 words`
        : `${words.toLocaleString()} ${words === 1 ? "word" : "words"}`;
    counter.classList.toggle("too-long", tooLong);
    return words >= MIN_PASTE_WORDS && !tooLong;
}

function updateGenerateButtons() {
    $("generateBtnTopic").disabled = isGenerating || !$("topicInput").value.trim();
    $("generateBtnDoc").disabled = isGenerating || isReadingFile || !selectedFile || !selectedFileBase64;
    $("generateBtnText").disabled = !updatePasteCount() || isGenerating;
}

function setGenerating(active, inputType = currentInputType) {
    isGenerating = active;
    document.querySelectorAll("[role='tab'], .sample-btn, #documentFile, #removeFileBtn, #documentDropZone, #apiKeyInput, #clearKeyBtn, #pasteInput, #pasteTitle, #clearPasteBtn").forEach((element) => {
        if ("disabled" in element) element.disabled = active;
        element.setAttribute("aria-disabled", String(active));
    });
    const labels = [
        ["generateBtnTopic", "topic", "Creating notes…", "Generate notes"],
        ["generateBtnDoc", "document", "Analyzing file…", "Generate notes from file"],
        ["generateBtnText", "text", "Creating notes…", "Generate notes from text"],
    ];
    for (const [id, type, busyLabel, idleLabel] of labels) {
        $(id).querySelector(".button-label").textContent = active && inputType === type ? busyLabel : idleLabel;
    }
    updateGenerateButtons();
}

async function generateNotes() {
    if (isGenerating) return;

    let inputType = currentInputType;
    let content = "";
    let filename = "uploaded_file";
    let title;

    if (inputType === "topic") {
        content = $("topicInput").value.trim();
        if (!content) { showToast("⚠️ Enter a topic first"); $("topicInput").focus(); return; }
    } else if (inputType === "text") {
        content = $("pasteInput").value.trim();
        if (!updatePasteCount()) {
            showToast(content.length > MAX_PASTE_CHARS ? "⚠️ The text is too long" : `⚠️ Paste at least ${MIN_PASTE_WORDS} words first`);
            $("pasteInput").focus();
            return;
        }
        title = $("pasteTitle").value.trim() || undefined;
    } else {
        if (!selectedFile || !selectedFileBase64) { showToast("⚠️ Choose a document first"); $("documentDropZone").focus(); return; }
        content = selectedFileBase64;
        filename = selectedFile.name;
        inputType = FILE_TYPES[fileExtension(filename)];
    }

    const userKey = getUserApiKey();
    if (userKey === null) {
        $("apiKeyPanel").open = true;
        $("apiKeyInput").focus();
        showToast("⚠️ Fix or clear the API key first");
        return;
    }
    const headers = { "Content-Type": "application/json" };
    if (userKey) headers["X-User-Gemini-Key"] = userKey;

    const sequence = ++requestSequence;
    setGenerating(true, ["topic", "text"].includes(inputType) ? inputType : "document");
    currentNotesData = null;
    $("result").innerHTML = "";
    showLoading();

    const controller = new AbortController();
    const abortTimer = setTimeout(() => controller.abort(), REQUEST_TIMEOUT_MS);
    const timers = createProgressTimers(!["topic", "text"].includes(inputType));

    try {
        const response = await fetch(`${API_BASE}/generate-notes`, {
            method: "POST",
            headers,
            body: JSON.stringify({ input_type: inputType, content, filename, title }),
            cache: "no-store",
            referrerPolicy: "no-referrer",
            signal: controller.signal
        });
        if (sequence !== requestSequence) return;

        let data = null;
        try { data = await response.json(); } catch (_) { /* handled below */ }
        if (!data) {
            const messages = {
                413: `The file is too large. Choose a file under ${MAX_UPLOAD_MB} MB.`,
                504: "The AI took too long to answer. Please try again in a moment."
            };
            throw new Error(messages[response.status] || `The server returned an unexpected response (HTTP ${response.status}).`);
        }
        if (!response.ok || !data.success) {
            const detail = Array.isArray(data.detail) ? "The request was not valid." : data.detail;
            const failure = new Error(data.message || detail || "The notes could not be generated.");
            failure.code = data.error_code || "";
            throw failure;
        }

        currentNotesData = data;
        renderNotes(data);
    } catch (error) {
        if (sequence !== requestSequence) return;
        console.error("Generation error:", error);
        if (error.name === "AbortError") {
            renderError("The AI took too long to respond. Please try again; a shorter topic, document or text may finish faster.");
        } else if (API_BASE === LOCAL_API && error instanceof TypeError) {
            renderError("Could not connect to EasyLearn on port 8000. Start the server in VS Code, then try again.");
        } else {
            renderError(error.message || "Could not connect to the service. Check your internet connection and try again.", error.code || "");
        }
    } finally {
        clearTimeout(abortTimer);
        timers.forEach((timer) => clearTimeout(timer));
        hideLoading();
        if (sequence === requestSequence) setGenerating(false);
    }
}

function showLoading() {
    $("statusTitle").textContent = "Preparing your material…";
    $("statusStep").textContent = "Reading the source and identifying its main ideas.";
    $("statusContainer").hidden = false;
    $("statusContainer").scrollIntoView({ behavior: "smooth", block: "center" });
}
function hideLoading() { $("statusContainer").hidden = true; }
function createProgressTimers(isDocument = false) {
    const started = Date.now();
    const steps = isDocument
        ? [["Going through every page and slide…", "Making sure no topic is left out."],
           ["Explaining each topic clearly…", "Covering diagrams, formulas, derivations and problems step by step."]]
        : [["Understanding the content…", "Finding definitions, processes, facts, and examples."],
           ["Writing clear study notes…", "Organizing the material into easy-to-review sections."]];
    const show = ([title, step]) => { $("statusTitle").textContent = title; $("statusStep").textContent = step; };
    return [
        setTimeout(() => show(steps[0]), 3500),
        setTimeout(() => show(steps[1]), 14000),
        setTimeout(() => {
            const update = () => {
                if ($("statusContainer").hidden) return;
                const seconds = Math.round((Date.now() - started) / 1000);
                $("statusTitle").textContent = `Still creating detailed notes… (${seconds}s)`;
                $("statusStep").textContent = "The AI service is busy, but your request is still running. Keep this tab open.";
                progressInterval = setTimeout(update, 1000);
            };
            let progressInterval = setTimeout(update, 0);
        }, 30000)
    ];
}

function renderNotes(data) {
    const today = new Date().toLocaleDateString(undefined, { month: "short", day: "numeric", year: "numeric" });
    const [inputIcon, inputLabel] = { topic: ["📝", "Topic"], text: ["\u{1F4CB}", "Pasted text"] }[data.input_type] || ["📄", "Document"];
    const basicWarning = (data.source || "").includes("Smart NLP")
        ? `<div class="source-warning">⚠️ These are basic notes built from your ${data.input_type === "text" ? "text's" : "document's"} own sentences, because the AI wasn't available. ${escapeHTML(data.ai_notice || "Try again later for a more detailed explanation.")}</div>` : "";

    $("result").innerHTML = `
        <section class="source-card" aria-label="Notes source">
            <div class="source-icon" aria-hidden="true">${inputIcon}</div>
            <div class="source-info">
                <div class="source-title">${escapeHTML(data.title)}</div>
                <div class="source-meta">${inputLabel} · ${escapeHTML(data.author)}</div>
                <span class="source-badge">✓ Generated with ${escapeHTML(data.source || "EasyLearn")}</span>
                ${coverageNote(data.coverage)}
                ${basicWarning}
            </div>
        </section>

        <nav class="notebook-toolbar" aria-label="Notes tools">
            <div class="toolbar-group toolbar-settings">
                <label class="toolbar-label" for="fontSelect">Writing style</label>
                <select id="fontSelect" class="font-select">
                    <option value="font-kalam" ${currentFont === "font-kalam" ? "selected" : ""}>Kalam</option>
                    <option value="font-caveat" ${currentFont === "font-caveat" ? "selected" : ""}>Caveat</option>
                    <option value="font-patrick" ${currentFont === "font-patrick" ? "selected" : ""}>Patrick Hand</option>
                    <option value="font-clean" ${currentFont === "font-clean" ? "selected" : ""}>Clean print</option>
                </select>
                <button id="linedPaperBtn" type="button" class="tool-btn ${isLinedPaper ? "active" : ""}" aria-pressed="${isLinedPaper}">📏 Lines</button>
            </div>
            <div class="toolbar-group toolbar-actions">
                <button id="copyNotesBtn" type="button" class="tool-btn">📋 Copy</button>
                <button id="downloadPdfBtn" type="button" class="tool-btn">⬇️ PDF</button>
                <button id="printNotesBtn" type="button" class="tool-btn">🖨️ Print</button>
                <button id="rawContentBtn" type="button" class="tool-btn" aria-expanded="false" aria-controls="rawContent">👁️ Source</button>
            </div>
        </nav>

        <article id="notebookSheet" class="notebook-sheet ${isLinedPaper ? "lined-paper" : ""} ${currentFont}" aria-label="Generated study notes">
            <span class="binder-hole top" aria-hidden="true"></span><span class="binder-hole middle" aria-hidden="true"></span><span class="binder-hole bottom" aria-hidden="true"></span>
            <div class="notebook-header-row">
                <div class="header-field"><span class="field-label">Date</span><span class="field-value">${today}</span></div>
                <div class="header-field subject"><span class="field-label">Subject</span><span class="field-value">${escapeHTML(data.title)}</span></div>
                <div class="header-field"><span class="field-label">Source</span><span class="field-value">${escapeHTML(data.author)}</span></div>
            </div>
            <div class="notes-content">${parseMarkdownToNotesHTML(data.markdown || "")}</div>
        </article>

        <section class="raw-card">
            <button id="rawToggle" type="button" class="raw-toggle" aria-expanded="false" aria-controls="rawContent">
                <span>Original extracted content</span><span aria-hidden="true">⌄</span>
            </button>
            <div id="rawContent" class="raw-body" hidden>${escapeHTML(data.raw_transcript || "Source preview unavailable.")}</div>
        </section>`;

    $("fontSelect").addEventListener("change", (event) => changeFont(event.target.value));
    $("linedPaperBtn").addEventListener("click", toggleLinedPaper);
    $("copyNotesBtn").addEventListener("click", copyNotes);
    $("downloadPdfBtn").addEventListener("click", downloadPDF);
    $("printNotesBtn").addEventListener("click", () => window.print());
    $("rawContentBtn").addEventListener("click", toggleRawContent);
    $("rawToggle").addEventListener("click", toggleRawContent);
    $("result").scrollIntoView({ behavior: "smooth", block: "start" });
}

/** For uploads: "📑 Covers all 21 slides", so students can see nothing was left out. */
function coverageNote(coverage) {
    const required = Number(coverage?.required) || 0;
    if (!required) return "";
    const total = Math.max(Number(coverage.total) || 0, required);
    const copied = Number(coverage.copied) || 0;
    const unit = ["page", "slide", "sheet", "part"].includes(coverage.unit) ? coverage.unit : "page";
    const count = (n, word = unit) => `${n} ${word}${n === 1 ? "" : "s"}`;
    const skipped = total - required;
    let text = skipped > 0
        ? `📑 Covers all ${count(required)} with content (${count(skipped, `title or thank-you ${unit}`)} skipped)`
        : `📑 Covers all ${count(required)}`;
    if (copied > 0) text += ` · ${count(copied)} shown as written in the file because the AI ran out of time`;
    return `<div class="coverage-note">${escapeHTML(text)}</div>`;
}

function parseMarkdownToNotesHTML(markdown) {
    if (!markdown.trim()) return "<p>No notes content is available.</p>";
    // Display formulas often span several lines ($$ on its own line). Join each one onto a single
    // line so the line-by-line parser below keeps the formula together.
    const joinLines = (inner) => inner.replace(/\s*\n\s*/g, " ").trim();
    const prepared = markdown
        .replace(/\$\$([\s\S]+?)\$\$/g, (_, inner) => `$$${joinLines(inner)}$$`)
        .replace(/\\\[([\s\S]+?)\\\]/g, (_, inner) => `\\[${joinLines(inner)}\\]`);
    const lines = prepared.split("\n");
    let html = "";
    let listType = null;
    const closeList = () => {
        if (!listType) return "";
        const closing = `</${listType}>`;
        listType = null;
        return closing;
    };

    for (const rawLine of lines) {
        const line = rawLine.trim();
        if (!line) { html += closeList(); continue; }
        if (/^(-{3,}|\*{3,}|_{3,}|```.*)$/.test(line)) { html += closeList(); continue; }
        if (line.startsWith("### ")) { html += closeList() + `<h3>${formatInlineMarkdown(line.slice(4))}</h3>`; continue; }
        if (line.startsWith("## ")) { html += closeList() + `<h2>${formatInlineMarkdown(line.slice(3))}</h2>`; continue; }
        if (line.startsWith("# ")) { html += closeList() + `<h1>${formatInlineMarkdown(line.slice(2))}</h1>`; continue; }
        if (/^#{4,6}\s/.test(line)) { html += closeList() + `<h3>${formatInlineMarkdown(line.replace(/^#{4,6}\s+/, ""))}</h3>`; continue; }
        if (line.startsWith("> ")) {
            html += closeList() + `<aside class="sticky-note"><div class="sticky-note-title">📌 Summary</div><p>${formatInlineMarkdown(line.slice(2))}</p></aside>`;
            continue;
        }
        const ordered = /^\d+\.\s/.test(line);
        const unordered = /^[-*•]\s/.test(line);
        if (ordered || unordered) {
            const needed = ordered ? "ol" : "ul";
            if (listType !== needed) { html += closeList() + `<${needed}>`; listType = needed; }
            html += `<li>${formatInlineMarkdown(line.replace(/^(?:\d+\.|[-*•])\s*/, ""))}</li>`;
            continue;
        }
        html += closeList() + `<p>${formatInlineMarkdown(line)}</p>`;
    }
    return html + closeList();
}

function formatInlineMarkdown(text) {
    // Code and math are taken out first (before HTML escaping), so "$", "*" and "_" inside them
    // aren't treated as formatting. Each piece is replaced by a placeholder and put back at the end.
    const slots = [];
    const keep = (html) => {
        slots.push(html);
        return `\u0001${slots.length - 1}\u0001`;
    };
    let value = String(text || "");

    value = value.replace(/`([^`]+)`/g, (_, content) => keep(`<code class="inline-code">${escapeHTML(content)}</code>`));

    // LaTeX math ($...$, $$...$$, \(...\), \[...\]) is typeset like a textbook.
    value = value
        .replace(/\$\$([\s\S]+?)\$\$/g, (_, tex) => keep(renderMath(tex, true)))
        .replace(/\\\[([\s\S]+?)\\\]/g, (_, tex) => keep(renderMath(tex, true)))
        .replace(/\\\(([\s\S]+?)\\\)/g, (_, tex) => keep(renderMath(tex, false)))
        // Single $...$: no space just inside the dollars and no digit right after the closing one,
        // so prices like "$5 and $10" are left alone.
        .replace(/\$(?!\s)([^$\n]+?)(?<!\s)\$(?!\d)/g, (_, tex) => keep(renderMath(tex, false)));

    // Matrices written as rows, e.g. [[4, 2], [1, 3]], are drawn as real matrices.
    value = value.replace(MATRIX_LITERAL, (match) => {
        const html = renderMatrixLiteral(match);
        return html ? keep(html) : match;
    });

    value = escapeHTML(value);
    value = value.replace(/\*\*(.+?)\*\*/g, '<strong class="highlight">$1</strong>');
    value = value.replace(/\*(.+?)\*/g, "<em>$1</em>").replace(/_(.+?)_/g, "<em>$1</em>");
    value = value.replace(/✔\s*/g, "✅ ");
    return value.replace(/\u0001(\d+)\u0001/g, (_, index) => slots[Number(index)]);
}

const KATEX_OPTIONS = { throwOnError: true, output: "html", strict: "ignore", trust: false, maxSize: 20, maxExpand: 500 };

/** Typeset LaTeX with KaTeX. If KaTeX isn't loaded or can't parse it, show readable text instead. */
function renderMath(tex, display) {
    const source = String(tex).trim();
    if (window.katex && source) {
        try {
            const html = window.katex.renderToString(source, { ...KATEX_OPTIONS, displayMode: display });
            return `<span class="math-tex${display ? " math-display" : ""}" role="math" aria-label="${escapeHTML(source)}">${html}</span>`;
        } catch (_) {
            // Fall through to the readable-text version below.
        }
    }
    return `<span class="math${display ? " math-block" : ""}">${latexWithMatrices(escapeHTML(source))}</span>`;
}

const LATEX_SYMBOLS = {
    times: "×", cdot: "·", div: "÷", pm: "±", mp: "∓", le: "≤", leq: "≤", ge: "≥", geq: "≥",
    ne: "≠", neq: "≠", approx: "≈", equiv: "≡", sim: "∼", simeq: "≃", propto: "∝", infty: "∞",
    to: "→", rightarrow: "→", leftarrow: "←", leftrightarrow: "↔", Rightarrow: "⇒", Leftarrow: "⇐",
    Leftrightarrow: "⇔", implies: "⇒", iff: "⇔", mapsto: "↦", uparrow: "↑", downarrow: "↓",
    sum: "Σ", prod: "Π", int: "∫", oint: "∮", partial: "∂", nabla: "∇", sqrt: "√",
    in: "∈", notin: "∉", ni: "∋", subset: "⊂", subseteq: "⊆", supset: "⊃", supseteq: "⊇",
    cup: "∪", cap: "∩", setminus: "∖", emptyset: "∅", varnothing: "∅", forall: "∀", exists: "∃",
    neg: "¬", lnot: "¬", land: "∧", wedge: "∧", lor: "∨", vee: "∨", oplus: "⊕", otimes: "⊗",
    angle: "∠", perp: "⊥", parallel: "∥", degree: "°", circ: "∘", bullet: "•", star: "⋆",
    ldots: "…", dots: "…", cdots: "⋯", vdots: "⋮", ddots: "⋱", prime: "′", ell: "ℓ", hbar: "ħ",
    mathbb: "", lfloor: "⌊", rfloor: "⌋", lceil: "⌈", rceil: "⌉", langle: "⟨", rangle: "⟩",
    alpha: "α", beta: "β", gamma: "γ", delta: "δ", epsilon: "ε", varepsilon: "ε", zeta: "ζ",
    eta: "η", theta: "θ", vartheta: "ϑ", iota: "ι", kappa: "κ", lambda: "λ", mu: "μ", nu: "ν",
    xi: "ξ", pi: "π", rho: "ρ", sigma: "σ", tau: "τ", upsilon: "υ", phi: "φ", varphi: "φ",
    chi: "χ", psi: "ψ", omega: "ω", Gamma: "Γ", Delta: "Δ", Theta: "Θ", Lambda: "Λ", Xi: "Ξ",
    Pi: "Π", Sigma: "Σ", Upsilon: "Υ", Phi: "Φ", Psi: "Ψ", Omega: "Ω"
};
const LATEX_WORDS = ["log", "ln", "lg", "exp", "sin", "cos", "tan", "cot", "sec", "csc", "arcsin",
    "arccos", "arctan", "sinh", "cosh", "tanh", "lim", "max", "min", "sup", "inf", "det", "gcd",
    "mod", "bmod", "deg", "dim", "ker", "Pr", "arg"];

// [[a, b], [c, d]]: an outer bracket holding one or more [row] brackets separated by commas.
const MATRIX_LITERAL = /\[\s*\[[^\[\]\n]*\](?:\s*,\s*\[[^\[\]\n]*\])*\s*\]/g;
// Each cell must look like math (numbers, letters, symbols), so ordinary bracketed text isn't drawn as a matrix.
const MATRIX_CELL = /^[\w\s.+\-−*/×÷^√()′·α-ωΑ-Ω⁰-⁹₀-₉⁻⁺]{1,30}$/u;

/** Draw a matrix as a grid with brackets. rows: array of rows, each an array of cell HTML. */
function matrixHTML(rows, bracket = "bracket") {
    const body = rows.map((row) => `<span class="matrix-row">${row.map((cell) =>
        `<span class="matrix-cell">${cell.trim().replace(/^-(?=[\w(])/, "−")}</span>`).join("")}</span>`).join("");
    return `<span class="matrix ${bracket}" role="math"><span class="matrix-body">${body}</span></span>`;
}

/** Turn "[[4, 2], [1, 3]]" into a drawn matrix, or return "" if it doesn't look like one. */
function renderMatrixLiteral(text) {
    const rows = [...text.matchAll(/\[([^\[\]]*)\]/g)].map((m) => m[1].split(",").map((cell) => cell.trim()));
    const columns = rows[0]?.length || 0;
    const cells = rows.flat();
    if (!rows.length || columns === 0 || rows.some((row) => row.length !== columns)) return "";
    // Long words (5+ letters) mean ordinary bracketed text such as [[Page 3], [Slide 2]], not a matrix.
    if (cells.length < 2 || cells.some((cell) => !cell || !MATRIX_CELL.test(cell) || /[A-Za-z]{5,}/.test(cell))) return "";
    if (window.katex) {
        const tex = `\\begin{bmatrix} ${rows.map((row) => row.join(" & ")).join(" \\\\ ")} \\end{bmatrix}`;
        try {
            return `<span class="math-tex" role="math" aria-label="${escapeHTML(text)}">${window.katex.renderToString(tex, KATEX_OPTIONS)}</span>`;
        } catch (_) {
            // Fall back to the drawn grid below.
        }
    }
    return matrixHTML(rows.map((row) => row.map((cell) => latexToReadable(escapeHTML(cell)))));
}

/** Like latexToReadable, but also draws \begin{pmatrix}…\end{pmatrix} style matrices. */
function latexWithMatrices(tex) {
    const drawn = [];
    const brackets = { p: "paren", b: "bracket", B: "brace", v: "vbar", V: "vbar", "": "bracket" };
    const withSlots = tex.replace(/\\begin\{([pbBvV]?)matrix\}([\s\S]*?)\\end\{\1matrix\}/g, (_, kind, inner) => {
        const rows = inner.split(/\\\\/).map((row) => row.trim()).filter(Boolean)
            .map((row) => row.split(/&amp;|&/).map((cell) => latexToReadable(cell)));
        drawn.push(matrixHTML(rows, brackets[kind]));
        return `\u0002${drawn.length - 1}\u0002`;
    });
    return latexToReadable(withSlots).replace(/\u0002(\d+)\u0002/g, (_, i) => drawn[Number(i)]);
}

/** Convert common LaTeX into readable text with real symbols, fractions, superscripts and subscripts. */
function latexToReadable(tex) {
    let s = tex.trim();
    // Wrappers that only style text: keep their content
    s = s.replace(/\\(?:text|textrm|textbf|textit|mathrm|mathbf|mathit|mathsf|mathcal|mathbb|operatorname|boldsymbol)\s*\{([^{}]*)\}/g, "$1");
    // Spacing and sizing commands
    s = s.replace(/\\(?:left|right|big|Big|bigg|Bigg)\s*(?=[()[\]|.]|\\[{}])/g, "")
        .replace(/\\left\./g, "").replace(/\\right\./g, "")
        .replace(/\\[,;:!> ]/g, " ").replace(/\\(?:quad|qquad)(?![a-zA-Z])/g, "  ")
        .replace(/\\\{/g, "{").replace(/\\\}/g, "}").replace(/\\%/g, "%").replace(/\\&amp;/g, "&amp;");
    // Degrees: ^\circ or ^{\circ}
    s = s.replace(/\^\s*\{?\s*\\circ\s*\}?/g, "°");
    // Fractions and roots, repeated so nested ones work
    // Parentheses are added unless the part is a plain number, a single symbol, or already in brackets.
    const wrap = (part) => {
        const p = part.trim();
        return /^(?:\d+(?:\.\d+)?|\S|\(.*\))$/u.test(p) ? p : `(${p})`;
    };
    for (let i = 0; i < 5; i += 1) {
        const before = s;
        s = s.replace(/\\[dt]?frac\s*\{([^{}]*)\}\s*\{([^{}]*)\}/g, (_, a, b) => `${wrap(a)}/${wrap(b)}`);
        s = s.replace(/\\sqrt\s*\[([^\]]*)\]\s*\{([^{}]*)\}/g, (_, n, x) => `<sup>${n.trim()}</sup>√${wrap(x)}`);
        s = s.replace(/\\sqrt\s*\{([^{}]*)\}/g, (_, x) => `√${wrap(x)}`);
        if (s === before) break;
    }
    // Named functions (log, sin, lim…) become plain words
    s = s.replace(new RegExp(`\\\\(${LATEX_WORDS.join("|")})(?![a-zA-Z])`, "g"), "$1");
    // Symbols and Greek letters
    s = s.replace(/\\([a-zA-Z]+)(?![a-zA-Z])/g, (match, name) => (name in LATEX_SYMBOLS ? LATEX_SYMBOLS[name] : name));
    // Superscripts and subscripts, with or without braces
    for (let i = 0; i < 3; i += 1) {
        s = s.replace(/\^\s*\{([^{}]*)\}/g, "<sup>$1</sup>").replace(/_\s*\{([^{}]*)\}/g, "<sub>$1</sub>");
    }
    s = s.replace(/\^\s*([A-Za-z0-9+\-*′]|&#039;)/g, "<sup>$1</sup>").replace(/_\s*([A-Za-z0-9])/g, "<sub>$1</sub>");
    // Leftover grouping braces and doubled spaces
    s = s.replace(/[{}]/g, "").replace(/\s{2,}/g, " ");
    return s.trim();
}

function changeFont(fontClass) {
    currentFont = fontClass;
    const sheet = $("notebookSheet");
    if (sheet) sheet.className = `notebook-sheet ${isLinedPaper ? "lined-paper" : ""} ${currentFont}`;
}
function toggleLinedPaper() {
    isLinedPaper = !isLinedPaper;
    const button = $("linedPaperBtn");
    button.classList.toggle("active", isLinedPaper);
    button.setAttribute("aria-pressed", String(isLinedPaper));
    $("notebookSheet").classList.toggle("lined-paper", isLinedPaper);
}

async function copyNotes() {
    if (!currentNotesData) return showToast("⚠️ No notes to copy");
    try {
        await navigator.clipboard.writeText(currentNotesData.markdown || currentNotesData.title);
        showToast("✅ Notes copied");
    } catch (_) {
        const area = document.createElement("textarea");
        area.value = currentNotesData.markdown || currentNotesData.title;
        document.body.appendChild(area); area.select(); document.execCommand("copy"); area.remove();
        showToast("✅ Notes copied");
    }
}

async function downloadPDF() {
    const sheet = $("notebookSheet");
    const button = $("downloadPdfBtn");
    if (!sheet || !currentNotesData) return showToast("⚠️ No notes to download");
    if (typeof html2pdf === "undefined") { showToast("PDF tool unavailable. Opening Print instead."); window.print(); return; }

    const filename = `${sanitizeFilename(currentNotesData.title)} - EasyLearn Notes.pdf`;
    const oldText = button.textContent;
    const mobile = window.innerWidth < 600; // measured before the page is changed for the PDF
    button.disabled = true;
    button.textContent = "⏳ Creating…";
    sheet.classList.add("pdf-export");
    try {
        if (document.fonts?.ready) await document.fonts.ready;
        await html2pdf().set({
            margin: [7, 5, 7, 5], filename,
            image: { type: "jpeg", quality: mobile ? 0.88 : 0.93 },
            html2canvas: { scale: pdfCaptureScale(sheet, mobile ? 1.35 : 1.8), useCORS: true, backgroundColor: "#fffdfa", scrollX: 0, scrollY: 0 },
            jsPDF: { unit: "mm", format: "a4", orientation: "portrait" },
            // Move a whole line, bullet or formula to the next page instead of cutting it in half.
            pagebreak: { mode: ["css", "legacy"], avoid: ["h1", "h2", "h3", "p", "li", ".math-display", ".sticky-note", ".notebook-header-row"] }
        }).from(sheet).save();
        showToast("✅ PDF downloaded");
    } catch (error) {
        console.error("PDF error:", error);
        sheet.classList.remove("pdf-export");
        showToast("PDF creation failed. Opening Print instead.");
        window.print();
    } finally {
        sheet.classList.remove("pdf-export");
        button.disabled = false;
        button.textContent = oldText;
    }
}

// The PDF is made from one tall picture of the notes. Browsers refuse pictures that are too big
// (iPhones allow about 16 million pixels), which leaves the end of long notes blank or missing.
// So long notes are captured at a slightly lower sharpness to keep the picture within those limits.
function pdfCaptureScale(sheet, preferred) {
    const width = 756; // A4 width minus the PDF margins, in CSS pixels
    const probe = sheet.cloneNode(true);
    probe.removeAttribute("id");
    probe.setAttribute("aria-hidden", "true");
    probe.style.cssText = `position:absolute; left:-99999px; top:0; width:${width}px; visibility:hidden;`;
    document.body.appendChild(probe);
    const height = Math.max(probe.offsetHeight, 1) * 1.15; // plus room for the gaps added at page breaks
    probe.remove();
    const maxPixels = window.matchMedia?.("(pointer: coarse)").matches ? 16e6 : 60e6;
    return Math.min(preferred, 30000 / height, Math.sqrt(maxPixels / (width * height)));
}

function sanitizeFilename(name) {
    return (name || "study-notes").replace(/[\\/:*?"<>|]+/g, "").replace(/\s+/g, " ").trim().slice(0, 80) || "study-notes";
}
function toggleRawContent() {
    const content = $("rawContent");
    const willOpen = content.hidden;
    content.hidden = !willOpen;
    [$("rawContentBtn"), $("rawToggle")].forEach((button) => button?.setAttribute("aria-expanded", String(willOpen)));
    if (willOpen) content.scrollIntoView({ behavior: "smooth", block: "nearest" });
}

// Error codes from the server that can be fixed with the visitor's own key, or by retrying.
const KEY_FIX_CODES = ["shared_quota", "shared_key_unavailable", "ai_busy"];
const RETRY_CODES = ["ai_busy", "user_key_busy", "user_key_invalid", "user_key_error"];

function renderError(message, code = "") {
    const isOwnKeyProblem = code.startsWith("user_key_");
    const actions = [];
    if (KEY_FIX_CODES.includes(code)) actions.push(`<button type="button" class="primary-btn small-btn" data-action="open-key">🔑 Use my own free key</button>`);
    if (isOwnKeyProblem && code !== "user_key_busy") actions.push(`<button type="button" class="primary-btn small-btn" data-action="open-key">🔑 Check my API key</button>`);
    if (RETRY_CODES.includes(code)) actions.push(`<button type="button" class="tool-btn" data-action="retry">↻ Try again</button>`);
    if (KEY_FIX_CODES.includes(code) || isOwnKeyProblem) actions.push(`<a class="tool-btn" href="#quick-fixes">Quick fixes</a>`);
    const tip = code ? "" : `<div class="error-tip">Try a clear topic or a supported document with selectable text.</div>`;

    $("result").innerHTML = `<div class="error-banner" role="alert"><span aria-hidden="true">⚠️</span><div><strong>Could not create the notes</strong><div>${escapeHTML(message)}</div>${tip}${actions.length ? `<div class="error-actions">${actions.join("")}</div>` : ""}</div></div>`;
    $("result").querySelectorAll("[data-action='open-key']").forEach((button) => button.addEventListener("click", openApiKeyPanel));
    $("result").querySelector("[data-action='retry']")?.addEventListener("click", generateNotes);
    $("result").scrollIntoView({ behavior: "smooth", block: "center" });
}

function openApiKeyPanel() {
    const panel = $("apiKeyPanel");
    panel.open = true;
    panel.scrollIntoView({ behavior: "smooth", block: "center" });
    setTimeout(() => $("apiKeyInput").focus({ preventScroll: true }), 350);
}
function showToast(message) {
    const toast = $("toast");
    clearTimeout(toastTimer);
    toast.textContent = message;
    toast.classList.add("show");
    toastTimer = setTimeout(() => toast.classList.remove("show"), 3000);
}
function escapeHTML(value) {
    return String(value || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&#039;");
}
