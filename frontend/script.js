// API location: same server that serves this page (works on Vercel, Render, and `python main.py`).
// When index.html is opened directly as a file, fall back to the local dev server.
// To use a backend on another domain, set window.EASYLEARN_API_URL before this script loads.
const LOCAL_API = "http://127.0.0.1:8000";
const API_BASE = (() => {
    if (window.EASYLEARN_API_URL) return window.EASYLEARN_API_URL;
    // Opened as a file (double-click on index.html)
    if (location.protocol === "file:") return LOCAL_API;
    // Opened on this computer from another local server, e.g. VS Code Live Server on port 5500
    const isLocalHost = ["localhost", "127.0.0.1", "0.0.0.0", "[::1]"].includes(location.hostname);
    if (isLocalHost && location.port !== "8000") return LOCAL_API;
    // Deployed (Vercel/Render) or `python main.py`: the API is on the same server as the page
    return "";
})().replace(/\/$/, "");
const MAX_UPLOAD_MB = 3; // Keep in sync with MAX_UPLOAD_MB in main.py (Vercel limits requests to 4.5 MB)
const REQUEST_TIMEOUT_MS = 280000; // Vercel stops functions at 300 s

// Store current generated notes state
let currentNotesData = null;
let currentFont = 'font-kalam';
let isLinedPaper = true;
let currentInputType = 'topic';

// Trigger generation when user presses Enter in the input box
document.addEventListener("DOMContentLoaded", () => {
    const topicInput = document.getElementById("topicInput");

    if (topicInput) {
        topicInput.addEventListener("keydown", (e) => {
            if (e.key === "Enter") {
                generateNotes();
            }
        });
    }
    
    // Handle document file drag and drop
    const documentInput = document.getElementById("documentFile");
    const documentDropZone = document.querySelector(".document-label");

    // Handle normal file selection via click
    if (documentInput) {
        documentInput.addEventListener("change", (e) => {
            const files = e.target.files;
            if (files && files.length > 0) {
                handleDocumentFile(files[0]);
            }
        });
    }

    if (documentDropZone) {
        documentDropZone.addEventListener("dragover", (e) => {
            e.preventDefault();
            documentDropZone.style.backgroundColor = "#f0f9ff";
            documentDropZone.style.borderColor = "#3b82f6";
        });
        
        documentDropZone.addEventListener("dragleave", (e) => {
            e.preventDefault();
            documentDropZone.style.backgroundColor = "";
            documentDropZone.style.borderColor = "";
        });
        
        documentDropZone.addEventListener("drop", (e) => {
            e.preventDefault();
            documentDropZone.style.backgroundColor = "";
            documentDropZone.style.borderColor = "";
            
            const files = e.dataTransfer.files;
            if (files.length > 0) {
                handleDocumentFile(files[0]);
            }
        });
    }
});

/**
 * Read a selected document file, store its base64 content, and show the name.
 */
function handleDocumentFile(file) {
    const allowedExtensions = ['.pptx', '.pdf', '.txt', '.docx'];
    const fileExtension = file.name.substring(file.name.lastIndexOf('.')).toLowerCase();

    if (fileExtension === '.ppt' || fileExtension === '.doc') {
        showToast(`⚠️ Old ${fileExtension} files aren't supported. Please save it as ${fileExtension}x and try again.`);
        return;
    }
    if (file.size > MAX_UPLOAD_MB * 1024 * 1024) {
        showToast(`⚠️ File is too large (max ${MAX_UPLOAD_MB} MB).`);
        return;
    }

    if (allowedExtensions.includes(fileExtension)) {
        const reader = new FileReader();
        reader.onload = function(e) {
            const base64Content = e.target.result.split(',')[1]; // Remove data URL prefix
            window.documentBase64Content = base64Content;
            window.documentFileName = file.name;
            document.getElementById("documentFileName").textContent = `Selected: ${file.name}`;
        };
        reader.readAsDataURL(file);
    } else {
        showToast("⚠️ Please select a valid document file (.pptx, .pdf, .txt, or .docx)");
    }
}

/**
 * Switch between input types
 */
function switchInputType(type) {
    currentInputType = type;
    
    // Update tab buttons
    document.querySelectorAll('.tab-btn').forEach(btn => {
        btn.classList.toggle('active', btn.getAttribute('onclick') === `switchInputType('${type}')`);
    });
    
    // Show/hide appropriate input groups
    document.getElementById('topicInputGroup').style.display = type === 'topic' ? 'flex' : 'none';
    document.getElementById('documentInput').style.display = type === 'document' ? 'flex' : 'none';

    if (type === 'topic') {
        document.getElementById('topicInput').focus();
    }
}

/**
 * Load sample topic and automatically initiate note generation
 */
function loadSampleTopic(topic) {
    switchInputType('topic');
    const input = document.getElementById("topicInput");
    if (input) {
        input.value = topic;
        generateNotes();
    }
}

/**
 * Main function: Fetch transcript and generate handwritten notes
 */
async function generateNotes() {
    const resultDiv = document.getElementById("result");
    const statusContainer = document.getElementById("statusContainer");
    const statusTitle = document.getElementById("statusTitle");
    const statusStep = document.getElementById("statusStep");
    const generateBtnTopic = document.getElementById("generateBtnTopic");
    const generateBtnDoc = document.getElementById("generateBtnDoc");

    let inputData = null;
    let inputType = currentInputType;
    let filename = "uploaded_file";

    // Get input based on current type
    if (inputType === 'topic') {
        const topicInput = document.getElementById("topicInput");
        inputData = topicInput.value.trim();
        
        if (!inputData) {
            showToast("⚠️ Please enter a topic name first!");
            topicInput.focus();
            return;
        }
    } else if (inputType === 'document') {
        // Check if file is selected
        if (!window.documentBase64Content) {
            showToast("⚠️ Please select a document file first!");
            return;
        }
        
        inputData = window.documentBase64Content;
        filename = window.documentFileName || "uploaded_file";
        
        // Determine file type from extension
        const extension = filename.substring(filename.lastIndexOf('.')).toLowerCase();
        if (extension === '.ppt' || extension === '.pptx') {
            inputType = 'ppt';
        } else if (extension === '.pdf') {
            inputType = 'pdf';
        } else if (extension === '.txt') {
            inputType = 'txt';
        } else if (extension === '.docx' || extension === '.doc') {
            inputType = 'docx';
        } else {
            showToast("⚠️ Unsupported file type. Please use .ppt, .pptx, .pdf, .txt, or .docx files.");
            return;
        }
    }

    // Reset UI and show loading
    resultDiv.innerHTML = "";
    statusContainer.style.display = "flex";
    
    // Disable appropriate button
    if (inputType === 'topic') generateBtnTopic.disabled = true;
    else if (inputType === 'ppt' || inputType === 'pdf' || inputType === 'txt' || inputType === 'docx') generateBtnDoc.disabled = true;
    
    statusTitle.innerText = "Connecting to service...";
    statusStep.innerText = "Preparing your input for analysis";

    // Progress updates to give pleasant user feedback
    const stepTimer1 = setTimeout(() => {
        statusTitle.innerText = "Analyzing content...";
        statusStep.innerText = "Extracting core concepts, definitions, and themes";
    }, 2000);
    
    const stepTimer2 = setTimeout(() => {
        statusTitle.innerText = "Synthesizing study notes...";
        statusStep.innerText = "Structuring conceptual headings, subheadings, and key explanations";
    }, 7000);
    
    const stepTimer3 = setTimeout(() => {
        statusTitle.innerText = "Handwriting study notes...";
        statusStep.innerText = "Formatting clean handwritten notebook sheet with highlights & takeaways";
    }, 15000);

    // Detailed AI notes usually take 40-90 seconds; keep the user informed so it doesn't look stuck.
    const startedAt = Date.now();
    const stepTimer4 = setInterval(() => {
        const secs = Math.round((Date.now() - startedAt) / 1000);
        if (secs < 30) return;
        statusTitle.innerText = `Still writing your detailed notes... (${secs}s)`;
        statusStep.innerText = secs < 90
            ? "Long videos and documents usually take 40-90 seconds. Please keep this tab open."
            : "The AI is busy right now. Still trying; if it takes too long, basic notes will be shown.";
    }, 1000);

    const controller = new AbortController();
    const abortTimer = setTimeout(() => controller.abort(), REQUEST_TIMEOUT_MS);

    try {
        const response = await fetch(`${API_BASE}/generate-notes`, {
            method: "POST",
            headers: {
                "Content-Type": "application/json"
            },
            body: JSON.stringify({
                input_type: inputType,
                content: inputData,
                filename: filename || "uploaded_file"
            }),
            signal: controller.signal
        });

        clearTimeout(abortTimer);
        clearTimeout(stepTimer1);
        clearTimeout(stepTimer2);
        clearTimeout(stepTimer3);
        clearInterval(stepTimer4);
        statusContainer.style.display = "none";
        
        // Re-enable appropriate button
        if (inputType === 'topic') generateBtnTopic.disabled = false;
        else if (inputType === 'ppt' || inputType === 'pdf' || inputType === 'txt' || inputType === 'docx') generateBtnDoc.disabled = false;

        // Hosting platforms may return plain-text/HTML errors (e.g. 413 too large, 504 timeout).
        let data = null;
        try {
            data = await response.json();
        } catch (_) {
            data = null;
        }

        if (!data) {
            if (response.status === 413) {
                renderError(`The file is too large for the server. Please use a file under ${MAX_UPLOAD_MB} MB.`);
            } else if (response.status === 504) {
                renderError("The server took too long to respond. Please try again in a moment.");
            } else if (response.status === 404 || response.status === 405) {
                renderError(`This page couldn't find the EasyLearn API (HTTP ${response.status}). Open the app at http://localhost:8000 after starting the server with Ctrl+Shift+B.`);
            } else {
                renderError(`The server returned an unexpected response (HTTP ${response.status}). Please try again.`);
            }
            return;
        }

        if (!response.ok || !data.success) {
            const detail = Array.isArray(data.detail) ? "The request was invalid." : data.detail;
            renderError(data.message || detail || "Failed to generate notes for this input.");
            return;
        }

        currentNotesData = data;
        renderNotes(data);

    } catch (error) {
        clearTimeout(abortTimer);
        clearInterval(stepTimer4);
        clearTimeout(stepTimer1);
        clearTimeout(stepTimer2);
        clearTimeout(stepTimer3);
        statusContainer.style.display = "none";
        
        // Re-enable appropriate button
        if (inputType === 'topic') generateBtnTopic.disabled = false;
        else if (inputType === 'ppt' || inputType === 'pdf' || inputType === 'txt' || inputType === 'docx') generateBtnDoc.disabled = false;

        console.error("Fetch error:", error);
        if (error.name === "AbortError") {
            renderError("This is taking too long. Please try again, or try a shorter document.");
        } else if (API_BASE === LOCAL_API) {
            renderError("Could not connect to the EasyLearn server on port 8000. In VS Code press Ctrl+Shift+B to start it, then try again.");
        } else {
            renderError("Could not connect to the server. Check your internet connection and try again. (If the site was idle, it may need ~30 seconds to wake up.)");
        }
    }
}

// New function to handle document file generation from base64 (already handled in main generateNotes)

/**
 * Render complete study notes with video preview, toolbar, handwritten sheet, and raw transcript
 */
function renderNotes(data) {
    const resultDiv = document.getElementById("result");
    const today = new Date().toLocaleDateString("en-US", {
        month: "short",
        day: "numeric",
        year: "numeric"
    });

    const parsedHTML = parseMarkdownToNotesHTML(data.markdown || "");

    // Determine input type icon and label
    const inputIcon = data.input_type === "topic" ? "📝" : "📄";
    const inputLabel = data.input_type === "topic" ? "Topic" : "Document";

    const html = `
        <!-- Input Information Card -->
        <div class="video-card">
            ${data.thumbnail_url
                ? `<img class="video-thumb" src="${escapeHTML(data.thumbnail_url)}" alt="${inputLabel} thumbnail" onerror="this.style.display='none'">`
                : `<div class="video-thumb" style="display:flex;align-items:center;justify-content:center;font-size:40px;">${inputIcon}</div>`}
            <div class="video-info">
                <div class="video-title" title="${escapeHTML(data.title)}">${escapeHTML(data.title)}</div>
                <div class="video-author">Source: ${escapeHTML(data.author)}</div>
                <span class="source-badge">⚡ Powered by ${escapeHTML(data.source || 'Free Engine')}</span>
                ${(data.source || '').includes('Smart NLP')
                    ? `<div style="margin-top:6px;font-size:12px;color:#b45309;">⚠️ The AI services were busy, so these are basic notes. Click Generate again in a minute for full AI notes.</div>`
                    : ''}
            </div>
        </div>

        <!-- Notebook Toolbar Controls -->
        <div class="notebook-toolbar">
            <div class="toolbar-group">
                <span class="toolbar-label">✍️ Font:</span>
                <select id="fontSelect" class="font-select" onchange="changeFont(this.value)">
                    <option value="font-kalam" ${currentFont === 'font-kalam' ? 'selected' : ''}>Kalam (Handwritten)</option>
                    <option value="font-caveat" ${currentFont === 'font-caveat' ? 'selected' : ''}>Caveat (Cursive)</option>
                    <option value="font-patrick" ${currentFont === 'font-patrick' ? 'selected' : ''}>Patrick Hand (Neat)</option>
                    <option value="font-clean" ${currentFont === 'font-clean' ? 'selected' : ''}>Clean Sans (Print)</option>
                </select>
                <button type="button" class="tool-btn ${isLinedPaper ? 'active' : ''}" onclick="toggleLinedPaper(this)" title="Toggle ruled notebook lines">
                    📏 Lined Paper
                </button>
            </div>

            <div class="toolbar-group">
                <button type="button" class="tool-btn" onclick="copyNotes()" title="Copy entire study notes to clipboard">
                    📋 Copy Notes
                </button>
                <button type="button" class="tool-btn" id="downloadPdfBtn" onclick="downloadPDF(this)" title="Download the notes as a PDF file">
                    ⬇️ Download PDF
                </button>
                <button type="button" class="tool-btn" onclick="printNotes()" title="Open the browser's print dialog">
                    🖨️ Print
                </button>
                <button type="button" class="tool-btn" onclick="toggleTranscript()" title="Toggle raw input content">
                    👁️ Raw Content
                </button>
            </div>
        </div>

        <!-- Realistic Handwritten Notebook Sheet -->
        <div id="notebookSheet" class="notebook-sheet ${isLinedPaper ? 'lined-paper' : ''} ${currentFont}">
            <!-- Binder Holes Accent -->
            <div class="binder-hole top"></div>
            <div class="binder-hole middle"></div>
            <div class="binder-hole bottom"></div>

            <!-- Notebook Header: Date, Topic, Instructor -->
            <div class="notebook-header-row">
                <div class="header-field">
                    <span class="field-label">📅 Date:</span>
                    <span class="field-value">${today}</span>
                </div>
                <div class="header-field">
                    <span class="field-label">📖 Subject:</span>
                    <span class="field-value">${escapeHTML(data.title.substring(0, 35))}${data.title.length > 35 ? '...' : ''}</span>
                </div>
                <div class="header-field">
                    <span class="field-label">👨‍🏫 Instructor:</span>
                    <span class="field-value">${escapeHTML(data.author)}</span>
                </div>
            </div>

            <!-- Formatted Lecture Notes -->
            <div class="notes-content">
                ${parsedHTML}
            </div>
        </div>

        <!-- Collapsible Raw Transcript Panel -->
        <div id="transcriptCard" class="transcript-card" style="display: none;">
            <div class="transcript-header" onclick="toggleTranscript()">
                <h4>📝 Original Input Content</h4>
                <span class="transcript-toggle-icon">▲</span>
            </div>
            <div class="transcript-body">
                ${escapeHTML(data.raw_transcript || "Content unavailable.")}
            </div>
        </div>
    `;

    resultDiv.innerHTML = html;

    // Smooth scroll down to generated notes
    resultDiv.scrollIntoView({ behavior: 'smooth', block: 'start' });
}

/**
 * Parses structured markdown text into styled handwritten HTML elements
 */
function parseMarkdownToNotesHTML(markdown) {
    if (!markdown) return "<p>No notes content available.</p>";

    const lines = markdown.split("\n");
    let html = "";
    let inList = false;

    for (let i = 0; i < lines.length; i++) {
        let line = lines[i].trim();

        if (!line) {
            if (inList) {
                html += "</ul>";
                inList = false;
            }
            continue;
        }

        // Horizontal rules and code fences: not used in notes, skip them
        if (/^(-{3,}|\*{3,}|_{3,}|```.*)$/.test(line)) {
            if (inList) { html += "</ul>"; inList = false; }
            continue;
        }

        // H4+ headings: show as subheadings
        if (/^#{4,6}\s/.test(line)) {
            if (inList) { html += "</ul>"; inList = false; }
            html += `<h3>${formatInlineMarkdown(line.replace(/^#{4,6}\s+/, ""))}</h3>`;
            continue;
        }

        // H1 Title
        if (line.startsWith("# ")) {
            if (inList) { html += "</ul>"; inList = false; }
            const titleText = formatInlineMarkdown(line.substring(2).trim());
            html += `<h1>${titleText}</h1>`;
            continue;
        }

        // H2 Main Headings
        if (line.startsWith("## ")) {
            if (inList) { html += "</ul>"; inList = false; }
            const h2Text = formatInlineMarkdown(line.substring(3).trim());
            html += `<h2>${h2Text}</h2>`;
            continue;
        }

        // H3 Subheadings
        if (line.startsWith("### ")) {
            if (inList) { html += "</ul>"; inList = false; }
            const h3Text = formatInlineMarkdown(line.substring(4).trim());
            html += `<h3>${h3Text}</h3>`;
            continue;
        }

        // Blockquotes / Sticky Notes (e.g., Executive Summary)
        if (line.startsWith("> ")) {
            if (inList) { html += "</ul>"; inList = false; }
            const quoteContent = formatInlineMarkdown(line.substring(2).trim());
            html += `
                <div class="sticky-note">
                    <div class="sticky-note-title">📌 Summary & Core Takeaway</div>
                    <p>${quoteContent}</p>
                </div>
            `;
            continue;
        }

        // Bullet lists (- or * or numbered)
        if (line.startsWith("- ") || line.startsWith("* ") || line.startsWith("• ") || /^\d+\.\s/.test(line)) {
            if (!inList) {
                html += "<ul>";
                inList = true;
            }
            const bulletText = line.replace(/^(-\s*|\*\s*|•\s*|\d+\.\s*)/, "");
            html += `<li>${formatInlineMarkdown(bulletText)}</li>`;
            continue;
        }

        // Regular paragraph / text line
        if (inList) {
            html += "</ul>";
            inList = false;
        }
        html += `<p>${formatInlineMarkdown(line)}</p>`;
    }

    if (inList) {
        html += "</ul>";
    }

    return html;
}

/**
 * Inline formatting: Bold, Italics, Highlights, Examples
 */
function formatInlineMarkdown(text) {
    // Escape basic HTML
    let s = escapeHTML(text);

    // Inline code: `get()`. Done first so * and _ inside code aren't treated as formatting.
    const codeSpans = [];
    s = s.replace(/`([^`]+)`/g, (_, code) => {
        codeSpans.push(`<code class="inline-code">${code}</code>`);
        return `\u0000${codeSpans.length - 1}\u0000`;
    });

    // Bold with highlighter effect on key concepts: **term**
    s = s.replace(/\*\*(.*?)\*\*/g, '<strong class="highlight">$1</strong>');

    // Italic: *phrase* or _phrase_
    s = s.replace(/\*(.*?)\*/g, '<em>$1</em>');
    s = s.replace(/_(.*?)_/g, '<em>$1</em>');

    // High yield checkmarks: ✔ or [x]
    s = s.replace(/✔\s*/g, '✅ ');

    // Put the inline code back
    s = s.replace(/\u0000(\d+)\u0000/g, (_, i) => codeSpans[Number(i)]);

    return s;
}

/**
 * Font switcher
 */
function changeFont(fontClass) {
    currentFont = fontClass;
    const sheet = document.getElementById("notebookSheet");
    if (sheet) {
        sheet.className = `notebook-sheet ${isLinedPaper ? 'lined-paper' : ''} ${currentFont}`;
    }
}

/**
 * Toggle ruled lines on/off
 */
function toggleLinedPaper(btn) {
    isLinedPaper = !isLinedPaper;
    if (btn) {
        btn.classList.toggle("active", isLinedPaper);
    }
    const sheet = document.getElementById("notebookSheet");
    if (sheet) {
        sheet.classList.toggle("lined-paper", isLinedPaper);
    }
}

/**
 * Copy notes to clipboard
 */
function copyNotes() {
    if (!currentNotesData) {
        showToast("⚠️ No notes to copy!");
        return;
    }

    const textToCopy = currentNotesData.markdown || currentNotesData.title;
    navigator.clipboard.writeText(textToCopy).then(() => {
        showToast("📋 Study notes copied to clipboard!");
    }).catch(err => {
        console.error("Clipboard copy error:", err);
        showToast("⚠️ Could not copy to clipboard.");
    });
}

/**
 * Trigger print dialog with handwritten paper styles
 */
function printNotes() {
    window.print();
}

/**
 * Download the notebook sheet as a PDF file (keeps lined paper, fonts and highlights).
 * Uses html2pdf.js; falls back to the print dialog if the library couldn't load.
 */
async function downloadPDF(btn) {
    const sheet = document.getElementById("notebookSheet");
    if (!sheet || !currentNotesData) {
        showToast("⚠️ No notes to download!");
        return;
    }
    if (typeof html2pdf === "undefined") {
        showToast("PDF tool didn't load. Opening print: choose \"Save as PDF\".");
        window.print();
        return;
    }

    const safeName = (currentNotesData.title || "study-notes")
        .replace(/[\\/:*?"<>|]+/g, "")
        .replace(/\s+/g, " ")
        .trim()
        .substring(0, 80) || "study-notes";

    const originalLabel = btn ? btn.innerHTML : "";
    if (btn) {
        btn.disabled = true;
        btn.innerHTML = "⏳ Creating PDF...";
    }
    sheet.classList.add("pdf-export");

    try {
        // Make sure the handwriting fonts are ready before taking the snapshot
        if (document.fonts && document.fonts.ready) await document.fonts.ready;

        await html2pdf()
            .set({
                margin: [8, 6, 8, 6], // mm: top, left, bottom, right
                filename: `${safeName} - EasyLearn Notes.pdf`,
                image: { type: "jpeg", quality: 0.95 },
                html2canvas: { scale: 2, useCORS: true, backgroundColor: "#fffdfa", scrollY: 0 },
                jsPDF: { unit: "mm", format: "a4", orientation: "portrait" },
                // Don't cut a heading, bullet or summary box in half across pages
                pagebreak: { mode: ["css", "legacy"], avoid: ["li", "h1", "h2", "h3", ".sticky-note", ".notebook-header-row"] }
            })
            .from(sheet)
            .save();
        showToast("✅ PDF downloaded!");
    } catch (err) {
        console.error("PDF export error:", err);
        showToast("⚠️ Couldn't create the PDF. Opening print instead: choose \"Save as PDF\".");
        window.print();
    } finally {
        sheet.classList.remove("pdf-export");
        if (btn) {
            btn.disabled = false;
            btn.innerHTML = originalLabel;
        }
    }
}

/**
 * Show / hide raw transcript
 */
function toggleTranscript() {
    const card = document.getElementById("transcriptCard");
    if (card) {
        const isHidden = card.style.display === "none";
        card.style.display = isHidden ? "block" : "none";
        if (isHidden) {
            card.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
        }
    }
}

/**
 * Render friendly error message
 */
function renderError(message) {
    const resultDiv = document.getElementById("result");
    resultDiv.innerHTML = `
        <div class="error-banner">
            <div class="error-icon">⚠️</div>
            <div>
                <strong>Notice:</strong> ${escapeHTML(message)}
                <div style="margin-top: 6px; font-size: 13px; color: #7f1d1d;">
                    💡 <em>Tip: For topics, enter a clear subject name. For documents, select a valid .pptx, .pdf, .txt, or .docx file.</em>
                </div>
            </div>
        </div>
    `;
}

/**
 * Temporary toast notification popup
 */
function showToast(message) {
    const toast = document.getElementById("toast");
    if (!toast) return;

    toast.innerText = message;
    toast.classList.add("show");

    setTimeout(() => {
        toast.classList.remove("show");
    }, 2600);
}

/**
 * Basic HTML escaping helper
 */
function escapeHTML(str) {
    if (!str) return "";
    return String(str)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#039;");
}