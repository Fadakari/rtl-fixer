"""Zero-dependency cross-platform local Web UI for RTL Fixer.

Runs a localhost-only HTTP server and opens a standalone app window (Edge/Chrome
`--app=` mode when available, otherwise default system browser) so Persian/Arabic
RTL shaping, ligatures, Drag & Drop, and responsive layout render natively via the
OS browser engine on Windows, macOS, and Linux.
"""

from __future__ import annotations

import base64
import html
import io
import json
import mimetypes
import os
import platform
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import urllib.parse
import webbrowser
import zipfile
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any

from . import __version__
from .detector import collect_supported_files
from .models import FixOptions
from .processor import fix_file

_MAX_UPLOAD_BYTES = 100 * 1024 * 1024  # 100 MB per request

_HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="fa" dir="rtl">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>اصلاح‌گر هوشمند راست‌چین اسناد و زیرنویس (v__VERSION__)</title>
  <style>
    :root {
      --bg: #0f172a;
      --card: #1e293b;
      --card-2: #273449;
      --border: #334155;
      --text: #f1f5f9;
      --muted: #94a3b8;
      --primary: #3b82f6;
      --primary-hover: #2563eb;
      --success: #22c55e;
      --danger: #ef4444;
      --warn: #f59e0b;
      --shadow: 0 12px 30px rgba(0, 0, 0, 0.35);
    }
    body.light {
      --bg: #f1f5f9;
      --card: #ffffff;
      --card-2: #f8fafc;
      --border: #cbd5e1;
      --text: #0f172a;
      --muted: #475569;
      --primary: #2563eb;
      --primary-hover: #1d4ed8;
      --success: #16a34a;
      --danger: #dc2626;
      --warn: #d97706;
      --shadow: 0 8px 24px rgba(15, 23, 42, 0.08);
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      padding: 14px 16px 20px;
      background: var(--bg);
      color: var(--text);
      font-family: "Vazirmatn", "IRANSans", "Tahoma", "Geeza Pro", "Noto Sans Arabic", "DejaVu Sans", system-ui, -apple-system, sans-serif;
      line-height: 1.65;
      transition: background 0.2s, color 0.2s;
    }
    .container {
      max-width: 920px;
      margin: 0 auto;
      display: flex;
      flex-direction: column;
      gap: 11px;
    }
    .card {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 14px;
      padding: 13px 16px;
      box-shadow: var(--shadow);
    }
    .header {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      flex-wrap: wrap;
    }
    .title h1 {
      margin: 0;
      font-size: 1.28rem;
      font-weight: 700;
    }
    .title p {
      margin: 4px 0 0;
      font-size: 0.85rem;
      color: var(--muted);
    }
    .header-actions {
      display: flex;
      gap: 8px;
      align-items: center;
    }
    button, .btn {
      font-family: inherit;
      cursor: pointer;
      border: 1px solid var(--border);
      background: var(--card-2);
      color: var(--text);
      border-radius: 9px;
      padding: 8px 14px;
      font-size: 0.88rem;
      font-weight: 600;
      transition: 0.15s ease;
      text-decoration: none;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 6px;
    }
    button:hover, .btn:hover { filter: brightness(1.1); }
    button:disabled { opacity: 0.55; cursor: not-allowed; }
    .btn-primary {
      background: var(--primary);
      border-color: var(--primary);
      color: #fff;
    }
    .btn-primary:hover { background: var(--primary-hover); }
    .btn-success {
      background: var(--success);
      border-color: var(--success);
      color: #fff;
    }
    .btn-danger-ghost {
      color: var(--danger);
      border-color: rgba(239, 68, 68, 0.35);
    }
    .dropzone {
      border: 2px dashed var(--border);
      border-radius: 12px;
      padding: 24px 16px;
      text-align: center;
      transition: border-color 0.15s, background 0.15s;
      background: var(--card-2);
    }
    .dropzone.dragover {
      border-color: var(--primary);
      background: rgba(59, 130, 246, 0.1);
    }
    .dropzone h2 {
      margin: 0 0 6px;
      font-size: 1.02rem;
    }
    .formats-pill {
      display: inline-block;
      font-size: 0.78rem;
      color: var(--muted);
      direction: ltr;
      margin-bottom: 12px;
    }
    .btn-row {
      display: flex;
      gap: 8px;
      justify-content: center;
      flex-wrap: wrap;
    }
    .queue-info {
      margin-top: 10px;
      font-size: 0.84rem;
      color: var(--muted);
    }
    .section-title {
      margin: 0 0 10px;
      font-size: 0.98rem;
      font-weight: 700;
    }
    .options-grid {
      display: grid;
      grid-template-columns: repeat(2, minmax(260px, 1fr));
      gap: 8px 18px;
    }
    @media (max-width: 640px) {
      .options-grid { grid-template-columns: 1fr; }
    }
    label.opt {
      display: flex;
      align-items: center;
      gap: 8px;
      font-size: 0.88rem;
      cursor: pointer;
      user-select: none;
    }
    input[type="checkbox"] {
      width: 17px;
      height: 17px;
      accent-color: var(--primary);
      cursor: pointer;
      flex-shrink: 0;
    }
    .justify-box {
      margin-top: 12px;
      padding: 12px 14px;
      border-radius: 10px;
      background: var(--card-2);
      border: 1px solid var(--border);
      display: flex;
      flex-direction: column;
      gap: 6px;
    }
    .justify-hint {
      margin: 4px 0 0;
      font-size: 0.8rem;
      color: var(--muted);
      line-height: 1.65;
    }
    .bottom-opts {
      margin-top: 12px;
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
    }
    select, input[type="text"] {
      font-family: inherit;
      background: var(--card-2);
      color: var(--text);
      border: 1px solid var(--border);
      border-radius: 8px;
      padding: 6px 10px;
      font-size: 0.86rem;
    }
    .local-path-box {
      margin-top: 12px;
      padding-top: 10px;
      border-top: 1px dashed var(--border);
      display: flex;
      gap: 8px;
      align-items: center;
      flex-wrap: wrap;
    }
    .local-path-box input[type="text"] {
      flex: 1;
      min-width: 240px;
      direction: ltr;
      unicode-bidi: embed;
      text-align: left;
    }
    .action-row {
      display: flex;
      gap: 10px;
      align-items: center;
      flex-wrap: wrap;
    }
    .action-row .btn-primary {
      flex: 1;
      padding: 11px 18px;
      font-size: 0.98rem;
    }
    .progress-wrap {
      width: 100%;
      height: 8px;
      background: var(--card-2);
      border-radius: 99px;
      overflow: hidden;
      margin-top: 10px;
    }
    .progress-fill {
      height: 100%;
      width: 0%;
      background: var(--primary);
      transition: width 0.2s ease;
    }
    .status-text {
      margin-top: 6px;
      font-size: 0.85rem;
      color: var(--muted);
    }
    .results-list {
      display: flex;
      flex-direction: column;
      gap: 8px;
      max-height: 280px;
      overflow-y: auto;
    }
    .result-item {
      padding: 10px 12px;
      border-radius: 10px;
      background: var(--card-2);
      border: 1px solid var(--border);
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      flex-wrap: wrap;
    }
    .result-item.ok { border-right: 4px solid var(--success); }
    .result-item.err { border-right: 4px solid var(--danger); }
    .result-meta { flex: 1; min-width: 220px; }
    .result-title { font-weight: 700; font-size: 0.9rem; }
    .result-summary { font-size: 0.8rem; color: var(--muted); margin-top: 2px; }
    .footer {
      display: flex;
      align-items: center;
      justify-content: space-between;
      flex-wrap: wrap;
      gap: 10px;
      font-size: 0.82rem;
      color: var(--muted);
    }
    .social-links {
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
    }
    .social-links a {
      padding: 5px 10px;
      font-size: 0.8rem;
    }
  </style>
</head>
<body>
  <div class="container">
    <div class="card header">
      <div class="title">
        <h1>راست‌چین و مرتب‌ساز هوشمند اسناد فارسی (v__VERSION__)</h1>
        <p>پشتیبانی بدون نیاز به آفیس از Word · PowerPoint · Excel · LibreOffice (ODT/ODP/ODS) · زیرنویس (SRT/VTT)</p>
      </div>
      <div class="header-actions">
        <button id="themeBtn" type="button" onclick="toggleTheme()">تم روشن</button>
        <button class="btn-danger-ghost" type="button" onclick="shutdownApp()">خروج</button>
      </div>
    </div>

    <div class="card">
      <div id="dropzone" class="dropzone">
        <h2>فایل‌ها یا پوشه‌ها را اینجا بکشید و رها کنید (Drag & Drop)</h2>
        <div class="formats-pill">DOCX · PPTX · XLSX · ODT · ODP · ODS · SRT · VTT</div>
        <div class="btn-row">
          <button class="btn-primary" type="button" onclick="document.getElementById('fileInput').click()">انتخاب فایل(ها)</button>
          <button type="button" onclick="document.getElementById('folderInput').click()">انتخاب پوشه (گروهی)</button>
          <button type="button" onclick="clearQueue()">پاک کردن لیست</button>
        </div>
        <input id="fileInput" type="file" multiple accept=".docx,.pptx,.xlsx,.odt,.odp,.ods,.srt,.vtt" hidden />
        <input id="folderInput" type="file" webkitdirectory directory multiple hidden />
        <div id="queueInfo" class="queue-info">هنوز فایلی در صف نیست</div>
      </div>

      <div class="local-path-box">
        <span style="font-size:0.84rem;">یا مسیر فایل/پوشه روی سیستم (ذخیره مستقیم کنار فایل اصلی):</span>
        <input id="localPathInput" type="text" placeholder="C:\Docs   |   /home/user/docs" value="__INITIAL_PATH__" />
        <button type="button" onclick="processLocalPath()">پردازش مسیر محلی</button>
      </div>
    </div>

    <div class="card">
      <div class="section-title">تنظیمات هوشمند اصلاح</div>
      <div class="options-grid">
        <label class="opt"><input id="opt_preserve_center" type="checkbox" checked /> حفظ تیترها و سلول‌های وسط‌چین</label>
        <label class="opt"><input id="opt_preserve_pure_ltr" type="checkbox" checked /> حفظ بخش‌های تماماً انگلیسی</label>
        <label class="opt"><input id="opt_fix_table_direction" type="checkbox" checked /> راست‌به‌چین کردن جداول و شیت‌های اکسل</label>
        <label class="opt"><input id="opt_fix_punctuation" type="checkbox" checked /> اصلاح پرانتز، کروشه و علائم معکوس</label>
        <label class="opt"><input id="opt_strip_bidi_controls" type="checkbox" checked /> حذف کاراکترهای مخفی جهت‌نما (LRM/RLM)</label>
        <label class="opt"><input id="opt_normalize_persian_chars" type="checkbox" checked /> تبدیل ي/ك عربی به ی/ک فارسی</label>
        <label class="opt"><input id="opt_sync_cs_formatting" type="checkbox" checked /> همگام‌سازی سایز و استایل فارسی (szCs/bCs)</label>
        <label class="opt"><input id="opt_wrap_subtitle_rtl" type="checkbox" checked /> تثبیت جهت زیرنویس SRT/VTT برای پخش‌کننده‌ها</label>
      </div>

      <div class="justify-box">
        <label class="opt"><input id="opt_fix_stretched_justify" type="checkbox" checked /> راست‌چین کردن متن‌های کشیده و فاصله‌دار (Distributed / Kashida / خطوط شکسته‌شده)</label>
        <label class="opt"><input id="opt_all_justify_to_right" type="checkbox" /> تبدیل همه متن‌های Justify معمولی (تراز دوطرفه / Between) به راست‌چین ساده</label>
        <p class="justify-hint">
          توضیح: در حالت Justify / Distributed (مثل تراز کشیده یا کپی از وب)، ورد و پاورپوینت برای پر کردن عرض خط بین کلمات فاصله‌های بزرگ می‌اندازند.<br/>
          • گزینه اول فقط حالت‌های کشیده/فاصله‌دار (Distributed، کشیدگی و سطرهای Shift+Enter) را راست‌چین می‌کند.<br/>
          • گزینه دوم تمام پاراگراف‌ها و سلول‌های Justify معمولی را هم به راست‌چین بدون فاصله اضافی تبدیل می‌کند.
        </p>
      </div>

      <div class="bottom-opts">
        <div style="display:flex;align-items:center;gap:8px;">
          <span style="font-size:0.86rem;">فونت فارسی (اختیاری):</span>
          <select id="opt_font">
            <option value="">بدون تغییر (فونت اصلی)</option>
            <option value="Vazirmatn">Vazirmatn</option>
            <option value="B Nazanin">B Nazanin</option>
            <option value="IRANSans">IRANSans</option>
            <option value="Tahoma">Tahoma</option>
            <option value="Sahel">Sahel</option>
          </select>
        </div>
        <label class="opt"><input id="opt_overwrite" type="checkbox" /> ذخیره بدون پسوند _RTL (فقط در حالت مسیر محلی)</label>
      </div>
    </div>

    <div class="card">
      <div class="action-row">
        <button id="runBtn" class="btn-primary" type="button" onclick="processQueue()">شروع راست‌چین و اصلاح فایل‌ها</button>
        <a id="downloadZipBtn" class="btn btn-success" style="display:none;" href="#" download="RTL_Fixed_Files.zip">دانلود همه (ZIP)</a>
      </div>
      <div class="progress-wrap"><div id="progressFill" class="progress-fill"></div></div>
      <div id="statusText" class="status-text">آماده دریافت فایل...</div>
    </div>

    <div id="resultsCard" class="card" style="display:none;">
      <div class="section-title">گزارش پردازش</div>
      <div id="resultsList" class="results-list"></div>
    </div>

    <div class="card footer">
      <span>ساخته‌شده توسط <strong>عرفان فداکار</strong> — نسخه وب‌محور کراس‌پلتفرم</span>
      <div class="social-links">
        <a class="btn" href="https://github.com/Fadakari/rtl-fixer" target="_blank" rel="noopener">⭐ گیت‌هاب</a>
        <a class="btn" href="https://fadakar-dev.ir" target="_blank" rel="noopener">وب‌سایت</a>
        <a class="btn" href="https://www.youtube.com/@ErfanFadakar-f8m" target="_blank" rel="noopener">یوتیوب</a>
        <a class="btn" href="https://t.me/fadakardev" target="_blank" rel="noopener">کانال تلگرام</a>
        <a class="btn" href="https://t.me/fadakargroup" target="_blank" rel="noopener">گروه پشتیبانی</a>
        <a class="btn" href="https://instagram.com/fadakardev" target="_blank" rel="noopener">اینستاگرام</a>
      </div>
    </div>
  </div>

  <script>
    const SUPPORTED_EXTS = new Set([".docx", ".pptx", ".xlsx", ".odt", ".odp", ".ods", ".srt", ".vtt"]);
    let queuedFiles = [];

    function extOf(name) {
      const i = name.lastIndexOf(".");
      return i >= 0 ? name.slice(i).toLowerCase() : "";
    }

    function addFiles(fileList) {
      const existing = new Set(queuedFiles.map(f => f.name + ":" + f.size));
      let added = 0;
      for (const f of fileList) {
        if (!SUPPORTED_EXTS.has(extOf(f.name))) continue;
        if (f.name.startsWith("~$") || f.name.includes("_RTL.")) continue;
        const key = f.name + ":" + f.size;
        if (!existing.has(key)) {
          existing.add(key);
          queuedFiles.push(f);
          added++;
        }
      }
      updateQueueInfo();
      if (added > 0) {
        setStatus(added + " فایل به صف اضافه شد (مجموع: " + queuedFiles.length + ").");
      } else if (fileList.length > 0) {
        setStatus("فایل پشتیبانی‌شده جدیدی در انتخاب شما نبود.");
      }
    }

    function updateQueueInfo() {
      const el = document.getElementById("queueInfo");
      if (!queuedFiles.length) {
        el.textContent = "هنوز فایلی در صف نیست";
        return;
      }
      const counts = {};
      for (const f of queuedFiles) {
        const ext = extOf(f.name).slice(1).toUpperCase();
        counts[ext] = (counts[ext] || 0) + 1;
      }
      const parts = Object.entries(counts).map(([k, v]) => k + ": " + v);
      el.textContent = "تعداد کل فایل‌ها: " + queuedFiles.length + " (" + parts.join(" | ") + ")";
    }

    function clearQueue() {
      queuedFiles = [];
      updateQueueInfo();
      setProgress(0);
      setStatus("صف فایل‌ها پاک شد.");
    }

    function setProgress(pct) {
      document.getElementById("progressFill").style.width = pct + "%";
    }

    function setStatus(msg) {
      document.getElementById("statusText").textContent = msg;
    }

    function toggleTheme() {
      const light = document.body.classList.toggle("light");
      document.getElementById("themeBtn").textContent = light ? "تم تیره" : "تم روشن";
    }

    function collectOptions() {
      return {
        preserve_center: document.getElementById("opt_preserve_center").checked,
        preserve_justify: !document.getElementById("opt_all_justify_to_right").checked,
        fix_stretched_justify: document.getElementById("opt_fix_stretched_justify").checked,
        preserve_pure_ltr: document.getElementById("opt_preserve_pure_ltr").checked,
        fix_table_direction: document.getElementById("opt_fix_table_direction").checked,
        fix_punctuation: document.getElementById("opt_fix_punctuation").checked,
        strip_bidi_controls: document.getElementById("opt_strip_bidi_controls").checked,
        normalize_persian_chars: document.getElementById("opt_normalize_persian_chars").checked,
        sync_cs_formatting: document.getElementById("opt_sync_cs_formatting").checked,
        wrap_subtitle_rtl: document.getElementById("opt_wrap_subtitle_rtl").checked,
        persian_font: document.getElementById("opt_font").value || null,
        overwrite: document.getElementById("opt_overwrite").checked
      };
    }

    function fileToBase64(file) {
      return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => {
          const res = reader.result;
          resolve(res.slice(res.indexOf(",") + 1));
        };
        reader.onerror = () => reject(reader.error);
        reader.readAsDataURL(file);
      });
    }

    async function processQueue() {
      if (!queuedFiles.length) {
        const localVal = document.getElementById("localPathInput").value.trim();
        if (localVal) {
          return processLocalPath();
        }
        document.getElementById("fileInput").click();
        return;
      }

      const runBtn = document.getElementById("runBtn");
      runBtn.disabled = true;
      document.getElementById("downloadZipBtn").style.display = "none";
      setProgress(10);
      setStatus("در حال ارسال و پردازش فایل‌ها...");

      try {
        const encodedFiles = [];
        for (let i = 0; i < queuedFiles.length; i++) {
          const f = queuedFiles[i];
          setStatus("آماده‌سازی " + (i + 1) + " از " + queuedFiles.length + ": " + f.name);
          encodedFiles.push({ name: f.name, data_b64: await fileToBase64(f) });
        }
        setProgress(45);
        setStatus("در حال اصلاح ساختار RTL...");

        const resp = await fetch("/api/process-upload", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ files: encodedFiles, options: collectOptions() })
        });
        const data = await resp.json();
        if (!resp.ok) throw new Error(data.error || "خطا در پردازش");

        renderResults(data.results || [], data.zip_url || null);
        setProgress(100);
        const okCount = (data.results || []).filter(r => r.success).length;
        setStatus("عملیات کامل شد: " + okCount + " از " + (data.results || []).length + " فایل با موفقیت اصلاح شدند.");
      } catch (err) {
        setProgress(0);
        setStatus("خطا: " + err.message);
      } finally {
        runBtn.disabled = false;
      }
    }

    async function processLocalPath() {
      const pathVal = document.getElementById("localPathInput").value.trim();
      if (!pathVal) {
        setStatus("لطفاً مسیر فایل یا پوشه را وارد کنید.");
        return;
      }
      const runBtn = document.getElementById("runBtn");
      runBtn.disabled = true;
      document.getElementById("downloadZipBtn").style.display = "none";
      setProgress(35);
      setStatus("در حال پردازش مستقیم مسیر محلی...");

      try {
        const resp = await fetch("/api/process-local", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ path: pathVal, options: collectOptions() })
        });
        const data = await resp.json();
        if (!resp.ok) throw new Error(data.error || "خطا در پردازش مسیر");

        renderResults(data.results || [], null);
        setProgress(100);
        const okCount = (data.results || []).filter(r => r.success).length;
        setStatus("پردازش محلی کامل شد: " + okCount + " از " + (data.results || []).length + " فایل اصلاح و کنار فایل اصلی ذخیره شدند.");
      } catch (err) {
        setProgress(0);
        setStatus("خطا: " + err.message);
      } finally {
        runBtn.disabled = false;
      }
    }

    function renderResults(results, zipUrl) {
      const card = document.getElementById("resultsCard");
      const list = document.getElementById("resultsList");
      list.innerHTML = "";
      card.style.display = "block";

      const zipBtn = document.getElementById("downloadZipBtn");
      if (zipUrl && results.filter(r => r.success).length > 1) {
        zipBtn.href = zipUrl;
        zipBtn.style.display = "inline-flex";
      } else {
        zipBtn.style.display = "none";
      }

      for (const r of results) {
        const item = document.createElement("div");
        item.className = "result-item " + (r.success ? "ok" : "err");

        const meta = document.createElement("div");
        meta.className = "result-meta";

        const title = document.createElement("div");
        title.className = "result-title";
        title.textContent = r.success
          ? r.input_name + "  ←  " + (r.output_name || r.output_path || "")
          : "خطا: " + r.input_name;

        const sum = document.createElement("div");
        sum.className = "result-summary";
        sum.textContent = r.summary;

        meta.appendChild(title);
        meta.appendChild(sum);
        item.appendChild(meta);

        if (r.download_url) {
          const a = document.createElement("a");
          a.className = "btn btn-success";
          a.href = r.download_url;
          a.download = r.output_name || "fixed";
          a.textContent = "دانلود فایل";
          item.appendChild(a);
        } else if (r.output_path) {
          const badge = document.createElement("span");
          badge.style.fontSize = "0.78rem";
          badge.style.color = "var(--success)";
          badge.textContent = "ذخیره شد روی سیستم";
          item.appendChild(badge);
        }

        list.appendChild(item);
      }
    }

    // Drag & Drop handlers (including directories when supported by browser)
    const dz = document.getElementById("dropzone");
    dz.addEventListener("dragover", e => { e.preventDefault(); dz.classList.add("dragover"); });
    dz.addEventListener("dragleave", () => dz.classList.remove("dragover"));
    dz.addEventListener("drop", async e => {
      e.preventDefault();
      dz.classList.remove("dragover");
      const items = e.dataTransfer.items;
      if (items && items.length && items[0].webkitGetAsEntry) {
        const collected = [];
        async function walk(entry) {
          if (entry.isFile) {
            await new Promise(res => entry.file(f => { collected.push(f); res(); }));
          } else if (entry.isDirectory) {
            const reader = entry.createReader();
            const entries = await new Promise(res => reader.readEntries(res));
            for (const sub of entries) await walk(sub);
          }
        }
        for (const it of items) {
          const entry = it.webkitGetAsEntry();
          if (entry) await walk(entry);
        }
        addFiles(collected);
      } else {
        addFiles(e.dataTransfer.files);
      }
    });

    document.getElementById("fileInput").addEventListener("change", e => {
      addFiles(e.target.files);
      e.target.value = "";
    });
    document.getElementById("folderInput").addEventListener("change", e => {
      addFiles(e.target.files);
      e.target.value = "";
    });

    // Heartbeat & clean shutdown on window close (without killing on F5 refresh)
    setInterval(() => {
      fetch("/api/ping", { method: "POST" }).catch(() => {});
    }, 2000);

    window.addEventListener("pagehide", () => {
      if (navigator.sendBeacon) {
        navigator.sendBeacon("/api/closing");
      }
    });

    async function shutdownApp() {
      try { await fetch("/api/shutdown", { method: "POST" }); } catch (_) {}
      setStatus("برنامه بسته شد. می‌توانید این پنجره را ببندید.");
      window.close();
    }

    if (document.getElementById("localPathInput").value.trim()) {
      setStatus("مسیر اولیه آماده است؛ برای پردازش دکمه «شروع» یا «پردازش مسیر محلی» را بزنید.");
    }
  </script>
</body>
</html>
"""


class _WebSessionState:
    """Thread-safe server session state for downloads and auto-shutdown."""

    def __init__(self, initial_path: str = "", idle_auto_exit: bool = True) -> None:
        self.initial_path = initial_path
        self.idle_auto_exit = idle_auto_exit
        self.temp_dir = Path(tempfile.mkdtemp(prefix="rtl_web_"))
        self.downloads: dict[str, Path] = {}
        self.lock = threading.Lock()
        self.last_ping = time.monotonic()
        self.has_connected = False
        self.closing_deadline: float | None = None
        self.shutdown_event = threading.Event()
        self.file_counter = 0

    def register_download(self, file_path: Path) -> str:
        with self.lock:
            self.file_counter += 1
            token = f"f{self.file_counter}_{urllib.parse.quote(file_path.name)}"
            self.downloads[token] = file_path
            return f"/api/download/{token}"

    def touch_ping(self) -> None:
        with self.lock:
            self.has_connected = True
            self.last_ping = time.monotonic()
            self.closing_deadline = None

    def mark_closing(self, grace_seconds: float = 3.0) -> None:
        with self.lock:
            self.closing_deadline = time.monotonic() + grace_seconds

    def request_shutdown(self) -> None:
        self.shutdown_event.set()

    def cleanup(self) -> None:
        shutil.rmtree(self.temp_dir, ignore_errors=True)


def _options_from_dict(raw: dict[str, Any]) -> FixOptions:
    return FixOptions(
        preserve_center=bool(raw.get("preserve_center", True)),
        preserve_justify=bool(raw.get("preserve_justify", True)),
        fix_stretched_justify=bool(raw.get("fix_stretched_justify", True)),
        preserve_pure_ltr=bool(raw.get("preserve_pure_ltr", True)),
        fix_table_direction=bool(raw.get("fix_table_direction", True)),
        fix_punctuation=bool(raw.get("fix_punctuation", True)),
        strip_bidi_controls=bool(raw.get("strip_bidi_controls", True)),
        normalize_persian_chars=bool(raw.get("normalize_persian_chars", True)),
        sync_cs_formatting=bool(raw.get("sync_cs_formatting", True)),
        wrap_subtitle_rtl=bool(raw.get("wrap_subtitle_rtl", True)),
        persian_font=raw.get("persian_font") or None,
        overwrite=bool(raw.get("overwrite", False)),
    )


def create_web_server(
    host: str = "127.0.0.1",
    port: int = 0,
    initial_path: str = "",
    idle_auto_exit: bool = True,
) -> tuple[ThreadingHTTPServer, _WebSessionState]:
    """Create the localhost HTTP server for the cross-platform Web UI."""
    state = _WebSessionState(initial_path=initial_path, idle_auto_exit=idle_auto_exit)

    class Handler(BaseHTTPRequestHandler):
        def log_message(self, format: str, *args: Any) -> None:  # noqa: A002
            return

        def _send_json(self, status: int, payload: dict[str, Any]) -> None:
            raw = json.dumps(payload, ensure_ascii=False).encode("utf-8")
            self.send_response(status)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(raw)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(raw)

        def _read_json_body(self) -> dict[str, Any]:
            length = int(self.headers.get("Content-Length", "0"))
            if length <= 0 or length > _MAX_UPLOAD_BYTES:
                raise ValueError("حجم درخواست نامعتبر است.")
            raw = self.rfile.read(length)
            return json.loads(raw.decode("utf-8"))

        def do_GET(self) -> None:  # noqa: N802
            parsed = urllib.parse.urlparse(self.path)
            if parsed.path == "/":
                state.touch_ping()
                escaped_init = html.escape(state.initial_path, quote=True)
                page = (
                    _HTML_TEMPLATE.replace("__VERSION__", __version__)
                    .replace("__INITIAL_PATH__", escaped_init)
                    .encode("utf-8")
                )
                self.send_response(HTTPStatus.OK)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(page)))
                self.send_header("Cache-Control", "no-store")
                self.end_headers()
                self.wfile.write(page)
                return

            if parsed.path.startswith("/api/download/"):
                token = parsed.path[len("/api/download/") :]
                with state.lock:
                    target = state.downloads.get(token)
                if target is None or not target.is_file():
                    self.send_error(HTTPStatus.NOT_FOUND)
                    return
                payload = target.read_bytes()
                mime, _ = mimetypes.guess_type(str(target))
                quoted_name = urllib.parse.quote(target.name)
                self.send_response(HTTPStatus.OK)
                self.send_header("Content-Type", mime or "application/octet-stream")
                self.send_header("Content-Length", str(len(payload)))
                self.send_header(
                    "Content-Disposition",
                    f"attachment; filename*=UTF-8''{quoted_name}",
                )
                self.end_headers()
                self.wfile.write(payload)
                return

            self.send_error(HTTPStatus.NOT_FOUND)

        def do_POST(self) -> None:  # noqa: N802
            parsed = urllib.parse.urlparse(self.path)

            if parsed.path == "/api/ping":
                state.touch_ping()
                self._send_json(HTTPStatus.OK, {"ok": True})
                return

            if parsed.path == "/api/closing":
                state.mark_closing(3.0)
                self._send_json(HTTPStatus.OK, {"ok": True})
                return

            if parsed.path == "/api/shutdown":
                state.request_shutdown()
                self._send_json(HTTPStatus.OK, {"ok": True})
                return

            if parsed.path == "/api/process-upload":
                state.touch_ping()
                try:
                    body = self._read_json_body()
                    files = body.get("files", [])
                    opts = _options_from_dict(body.get("options", {}))
                    opts.overwrite = False

                    batch_dir = Path(tempfile.mkdtemp(dir=str(state.temp_dir)))
                    out_dir = batch_dir / "out"
                    out_dir.mkdir(parents=True, exist_ok=True)

                    results: list[dict[str, Any]] = []
                    success_outputs: list[Path] = []

                    for idx, item in enumerate(files):
                        safe_name = Path(str(item.get("name", f"file_{idx}"))).name
                        data = base64.b64decode(item["data_b64"])
                        src_path = batch_dir / safe_name
                        src_path.write_bytes(data)

                        rep = fix_file(src_path, options=opts, output_dir=out_dir)
                        dl_url = None
                        out_name = None
                        if rep.success and rep.output_path is not None and rep.output_path.exists():
                            dl_url = state.register_download(rep.output_path)
                            out_name = rep.output_path.name
                            success_outputs.append(rep.output_path)

                        results.append(
                            {
                                "input_name": safe_name,
                                "output_name": out_name,
                                "success": rep.success,
                                "summary": rep.summary_persian(),
                                "download_url": dl_url,
                            }
                        )

                    zip_url = None
                    if len(success_outputs) > 1:
                        zip_path = batch_dir / "RTL_Fixed_Files.zip"
                        with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                            for p in success_outputs:
                                zf.write(p, arcname=p.name)
                        zip_url = state.register_download(zip_path)

                    self._send_json(HTTPStatus.OK, {"results": results, "zip_url": zip_url})
                except Exception as exc:
                    self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
                return

            if parsed.path == "/api/process-local":
                state.touch_ping()
                try:
                    body = self._read_json_body()
                    raw_path = str(body.get("path", "")).strip().strip('"')
                    opts = _options_from_dict(body.get("options", {}))
                    target = Path(raw_path)
                    if not target.exists():
                        raise ValueError(f"مسیر پیدا نشد: {raw_path}")

                    candidates = collect_supported_files([target], recursive=True)
                    if not candidates:
                        raise ValueError("فایل پشتیبانی‌شده‌ای در این مسیر پیدا نشد.")

                    results = []
                    for src_path in candidates:
                        rep = fix_file(src_path, options=opts)
                        results.append(
                            {
                                "input_name": src_path.name,
                                "output_name": rep.output_path.name if rep.output_path else None,
                                "output_path": str(rep.output_path) if rep.output_path else None,
                                "success": rep.success,
                                "summary": rep.summary_persian(),
                                "download_url": None,
                            }
                        )
                    self._send_json(HTTPStatus.OK, {"results": results})
                except Exception as exc:
                    self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
                return

            self.send_error(HTTPStatus.NOT_FOUND)

    server = ThreadingHTTPServer((host, port), Handler)
    server.daemon_threads = True
    return server, state


def _open_standalone_or_browser(url: str) -> None:
    """Launch Edge/Chrome in standalone `--app=` window when present, else default browser."""
    system = platform.system()
    candidates: list[list[str]] = []

    if system == "Windows":
        for exe in (
            r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
            r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
            r"C:\Program Files\Google\Chrome\Application\chrome.exe",
            r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        ):
            if os.path.isfile(exe):
                candidates.append([exe, f"--app={url}", "--window-size=980,960", "--proxy-bypass-list=localhost;127.0.0.1"])
    elif system == "Darwin":
        for app_bin in (
            "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
            "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
            "/Applications/Brave Browser.app/Contents/MacOS/Brave Browser",
        ):
            if os.path.isfile(app_bin):
                candidates.append([app_bin, f"--app={url}", "--window-size=980,960", "--proxy-bypass-list=localhost;127.0.0.1"])
    else:
        for cmd in ("google-chrome", "chromium", "chromium-browser", "microsoft-edge", "brave-browser"):
            found = shutil.which(cmd)
            if found:
                candidates.append([found, f"--app={url}", "--window-size=980,960", "--proxy-bypass-list=localhost;127.0.0.1"])

    for cmd_args in candidates:
        try:
            subprocess.Popen(
                cmd_args,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
            return
        except OSError:
            continue

    webbrowser.open(url, new=1)


def run_web_app(
    initial_paths: list[str] | None = None,
    port: int = 0,
    open_browser: bool = True,
    idle_auto_exit: bool = True,
) -> int:
    """Start the cross-platform Web UI server and block until exit."""
    initial = initial_paths[0] if initial_paths else ""
    server, state = create_web_server(
        host="127.0.0.1",
        port=port,
        initial_path=initial,
        idle_auto_exit=idle_auto_exit,
    )
    actual_port = server.server_address[1]
    url = f"http://localhost:{actual_port}/"

    serve_thread = threading.Thread(target=server.serve_forever, daemon=True)
    serve_thread.start()

    if open_browser:
        _open_standalone_or_browser(url)
    else:
        print(f"RTL Fixer Web UI running at {url}")

    try:
        while not state.shutdown_event.is_set():
            time.sleep(0.4)
            if state.idle_auto_exit:
                with state.lock:
                    deadline = state.closing_deadline
                    has_conn = state.has_connected
                    since_ping = time.monotonic() - state.last_ping
                if deadline is not None and time.monotonic() >= deadline:
                    break
                if not has_conn and since_ping > 30.0:
                    break
                if has_conn and since_ping > 300.0:
                    break
    except KeyboardInterrupt:
        pass
    finally:
        server.shutdown()
        server.server_close()
        state.cleanup()

    return 0
