/**
 * WPS Office Add-in: Reference Manager
 *
 * This script provides the bridge between the WPS taskpane UI and the
 * Python backend (docx-ref CLI tool). It communicates with WPS via the
 * WPS JSAPI (wps.Application) and invokes the Python tool through a
 * local HTTP server (server.py) or direct shell execution.
 *
 * Two integration modes are supported:
 *   1. HTTP mode:  Calls a local Flask/HTTP server (server.py)
 *   2. Shell mode: Directly invokes `docx-ref` CLI via WPS shell API
 */

const API_BASE = "http://127.0.0.1:5100";
let useHttpMode = false; // Set to true if server.py is running

// ─── UI Helpers ────────────────────────────────────────────────

function showResult(html) {
  const section = document.getElementById("resultSection");
  const content = document.getElementById("resultContent");
  content.innerHTML = html;
  section.style.display = "block";
}

function showProgress(show, text, pct) {
  const section = document.getElementById("progressSection");
  section.style.display = show ? "block" : "none";
  if (text)
    document.getElementById("progressText").textContent = text;
  if (pct !== undefined)
    document.getElementById("progressFill").style.width = pct + "%";
}

function setButtonsDisabled(disabled) {
  document.getElementById("btnAnalyze").disabled = disabled;
  document.getElementById("btnReorder").disabled = disabled;
}

function getRefHeading() {
  return document.getElementById("refHeading").value;
}

function shouldBackup() {
  return document.getElementById("backupCheck").checked;
}

// ─── WPS JSAPI Helpers ─────────────────────────────────────────

function getActiveDocPath() {
  try {
    if (typeof wps !== "undefined" && wps.Application) {
      const doc = wps.Application.ActiveDocument;
      if (doc && doc.FullName) return doc.FullName;
    }
  } catch (e) {
    console.warn("WPS API not available:", e);
  }
  return null;
}

function saveActiveDoc() {
  try {
    if (typeof wps !== "undefined" && wps.Application) {
      wps.Application.ActiveDocument.Save();
      return true;
    }
  } catch (e) {
    console.warn("Cannot save:", e);
  }
  return false;
}

function reopenDoc(path) {
  try {
    if (typeof wps !== "undefined" && wps.Application) {
      wps.Application.Documents.Open(path);
    }
  } catch (e) {
    console.warn("Cannot reopen:", e);
  }
}

// ─── Core Functions ────────────────────────────────────────────

async function analyzeDocument() {
  const docPath = getActiveDocPath();
  if (!docPath) {
    showResult(
      '<span style="color:red">⚠️ 请先在WPS中打开一个.docx文档</span>\n' +
      '<span style="color:red">Please open a .docx document in WPS first.</span>'
    );
    return;
  }

  saveActiveDoc();
  setButtonsDisabled(true);
  showProgress(true, "正在分析引用 / Analyzing citations...", 30);

  try {
    let result;
    if (useHttpMode) {
      result = await httpRequest("/analyze", { path: docPath, heading: getRefHeading() });
    } else {
      result = await shellExecute("analyze", docPath);
    }

    showProgress(true, "分析完成 / Analysis complete", 100);
    setTimeout(() => showProgress(false), 500);
    showResult(formatAnalysisResult(result));
  } catch (e) {
    showProgress(false);
    showResult(`<span style="color:red">Error: ${e.message}</span>`);
  } finally {
    setButtonsDisabled(false);
  }
}

async function reorderDocument() {
  const docPath = getActiveDocPath();
  if (!docPath) {
    showResult(
      '<span style="color:red">⚠️ 请先在WPS中打开一个.docx文档</span>'
    );
    return;
  }

  saveActiveDoc();
  setButtonsDisabled(true);
  showProgress(true, "正在重排参考文献 / Reordering references...", 20);

  try {
    // Generate output path
    const dotIdx = docPath.lastIndexOf(".");
    const outputPath = docPath.substring(0, dotIdx) + "_reordered" + docPath.substring(dotIdx);

    if (shouldBackup()) {
      showProgress(true, "正在备份 / Creating backup...", 10);
    }

    let result;
    if (useHttpMode) {
      result = await httpRequest("/reorder", {
        path: docPath,
        output: outputPath,
        heading: getRefHeading(),
        backup: shouldBackup(),
      });
    } else {
      result = await shellExecute("reorder", docPath, outputPath);
    }

    showProgress(true, "重排完成 / Reorder complete!", 100);
    setTimeout(() => showProgress(false), 500);
    showResult(formatReorderResult(result, outputPath));

    // Offer to open the result
    reopenDoc(outputPath);
  } catch (e) {
    showProgress(false);
    showResult(`<span style="color:red">Error: ${e.message}</span>`);
  } finally {
    setButtonsDisabled(false);
  }
}

// ─── HTTP Mode ─────────────────────────────────────────────────

async function httpRequest(endpoint, data) {
  const resp = await fetch(API_BASE + endpoint, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(data),
  });
  if (!resp.ok) throw new Error(await resp.text());
  return await resp.json();
}

// ─── Shell Mode ────────────────────────────────────────────────

async function shellExecute(command, inputPath, outputPath) {
  return new Promise((resolve, reject) => {
    try {
      let cmd = `docx-ref ${command} "${inputPath}"`;
      if (outputPath) cmd += ` -o "${outputPath}"`;
      cmd += ` --ref-heading "${getRefHeading()}"`;

      if (typeof wps !== "undefined" && wps.OAAssist) {
        wps.OAAssist.ShellExecute(cmd);
        // Shell mode is fire-and-forget; return a placeholder
        resolve({ status: "ok", message: "Command executed. Check output file." });
      } else {
        reject(new Error(
          "WPS shell API not available.\n" +
          "Please start the HTTP server: python server.py\n" +
          "Or run the CLI directly: " + cmd
        ));
      }
    } catch (e) {
      reject(e);
    }
  });
}

// ─── Result Formatters ─────────────────────────────────────────

function formatAnalysisResult(data) {
  if (typeof data === "string") return data;
  return `<div>
    <div class="stat-row"><span class="stat-label">正文引用总数</span><span class="stat-value">${data.total_citations || "N/A"}</span></div>
    <div class="stat-row"><span class="stat-label">唯一引用数</span><span class="stat-value">${data.unique_citations || "N/A"}</span></div>
    <div class="stat-row"><span class="stat-label">参考文献总数</span><span class="stat-value">${data.total_references || "N/A"}</span></div>
    <div class="stat-row"><span class="stat-label">未引用文献</span><span class="stat-value ${(data.uncited_refs || []).length ? 'warning' : 'success'}">${(data.uncited_refs || []).length || 0}</span></div>
    <div class="stat-row"><span class="stat-label">顺序违规</span><span class="stat-value ${data.order_violations ? 'warning' : 'success'}">${data.order_violations || 0}</span></div>
    <div class="stat-row"><span class="stat-label">已按序排列</span><span class="stat-value ${data.is_sequential ? 'success' : 'warning'}">${data.is_sequential ? '✅ 是' : '❌ 否'}</span></div>
  </div>`;
}

function formatReorderResult(data, outputPath) {
  if (typeof data === "string") return data;
  return `<div>
    <div class="stat-row"><span class="stat-label">更新引用数</span><span class="stat-value success">${data.citations_updated || "✓"}</span></div>
    <div class="stat-row"><span class="stat-label">重排文献数</span><span class="stat-value success">${data.refs_reordered || "✓"}</span></div>
    <div class="stat-row"><span class="stat-label">输出文件</span><span class="stat-value" style="font-size:12px;word-break:break-all">${outputPath || data.output_path || ""}</span></div>
    <p style="margin-top:12px;color:#0d904f;font-weight:500">✅ 参考文献已按正文出现顺序重新排列</p>
  </div>`;
}

// ─── WPS Ribbon Callbacks ──────────────────────────────────────

function OnAnalyzeClick() { analyzeDocument(); }
function OnReorderClick() { reorderDocument(); }
function OnHelpClick() {
  showResult(
    "📖 使用说明 / Usage Guide\n\n" +
    "1. 在WPS中打开包含 [N] 格式引用的 .docx 文档\n" +
    "   Open a .docx with [N]-style citations in WPS\n\n" +
    "2. 点击「分析引用」查看引用状态报告\n" +
    "   Click 'Analyze' to see citation status report\n\n" +
    "3. 点击「重排文献」自动按出现顺序重排\n" +
    "   Click 'Reorder' to renumber by appearance order\n\n" +
    "4. 输出文件保存为 原文件名_reordered.docx\n" +
    "   Output is saved as originalname_reordered.docx\n\n" +
    "⚙️ 需要 Python 后端支持: pip install docx-reference-manager"
  );
}
