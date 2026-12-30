(() => {
  "use strict";

  const state = {
    files: [],
    sessionId: null,
    results: [],
    activeDocIndex: 0,
    severityFilter: "ALL",
    categoryFilter: "ALL",
    searchQuery: "",
    refLoaded: false,
    lastFix: null,
  };

  const KIND_LABEL = {
    text: "Sửa chữ",
    format: "Định dạng",
    page: "Trang & Lề",
    header: "Số trang",
    insert: "Bổ sung",
  };

  const SEV_LABEL = {
    ERROR: "LỖI",
    WARNING: "CẢNH BÁO",
    INFO: "LƯU Ý",
    PASS: "ĐẠT",
  };

  const $ = (sel) => document.querySelector(sel);
  const $$ = (sel) => Array.from(document.querySelectorAll(sel));

  function esc(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function showBanner(msg, type = "info") {
    const el = $("#status-banner");
    el.textContent = msg;
    el.className = `status-banner ${type}`;
  }
  function hideBanner() {
    $("#status-banner").classList.add("hidden");
  }

  // ---- Top Navigation Tabs ----
  $$(".nav-tab").forEach((btn) => {
    btn.addEventListener("click", () => {
      const target = btn.dataset.tab;
      $$(".nav-tab").forEach((b) => b.classList.toggle("active", b === btn));
      $$(".tab-panel").forEach((p) => p.classList.toggle("active", p.id === `tab-${target}`));
      if ((target === "compare" || target === "reference") && !state.refLoaded) {
        loadReferenceData();
      }
    });
  });

  // ---- Sub tabs (File / Text) ----
  $$(".sub-tab").forEach((btn) => {
    btn.addEventListener("click", () => {
      const mode = btn.dataset.input;
      $$(".sub-tab").forEach((b) => b.classList.toggle("active", b === btn));
      $("#input-file-pane").classList.toggle("active", mode === "file");
      $("#input-text-pane").classList.toggle("active", mode === "text");
    });
  });

  // ---- File Upload & Drag-Drop ----
  const fileInput = $("#file-input");
  const dropzone = $("#dropzone");
  const btnCheckFiles = $("#btn-check-files");

  function setSelectedFiles(fileList) {
    state.files = Array.from(fileList || []);
    const box = $("#selected-files");
    if (state.files.length === 0) {
      box.classList.add("hidden");
      box.innerHTML = "";
      btnCheckFiles.disabled = true;
      return;
    }
    box.classList.remove("hidden");
    box.innerHTML = state.files
      .map((f) => `<span class="file-chip">📄 ${esc(f.name)} (${Math.max(1, Math.round(f.size / 1024))} KB)</span>`)
      .join("");
    btnCheckFiles.disabled = false;
  }

  fileInput.addEventListener("change", () => setSelectedFiles(fileInput.files));
  ["dragenter", "dragover"].forEach((ev) => {
    dropzone.addEventListener(ev, (e) => {
      e.preventDefault();
      dropzone.classList.add("dragover");
    });
  });
  ["dragleave", "drop"].forEach((ev) => {
    dropzone.addEventListener(ev, (e) => {
      e.preventDefault();
      dropzone.classList.remove("dragover");
    });
  });
  dropzone.addEventListener("drop", (e) => {
    if (e.dataTransfer && e.dataTransfer.files) {
      setSelectedFiles(e.dataTransfer.files);
    }
  });

  btnCheckFiles.addEventListener("click", async () => {
    if (!state.files.length) return;
    hideBanner();
    btnCheckFiles.disabled = true;
    btnCheckFiles.textContent = "Đang phân tích...";
    try {
      const fd = new FormData();
      fd.append("mode", $("#reg-mode").value);
      fd.append("report_type", $("#report-type-mode").value);
      state.files.forEach((f) => fd.append("files", f));
      const resp = await fetch("/api/check/files", { method: "POST", body: fd });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.error || "Không thể kiểm tra tệp.");
      if (data.warnings && data.warnings.length) {
        showBanner(data.warnings.join(" | "), "info");
      }
      applyResponse(data);
    } catch (err) {
      showBanner(err.message, "error");
    } finally {
      btnCheckFiles.disabled = state.files.length === 0;
      btnCheckFiles.textContent = "Kiểm tra tệp đã chọn";
    }
  });

  // ---- Sample Buttons ----
  $$("[data-sample]").forEach((btn) => {
    btn.addEventListener("click", async () => {
      hideBanner();
      const key = btn.dataset.sample;
      try {
        const resp = await fetch(`/api/check/sample/${key}`, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ mode: $("#reg-mode").value, report_type: $("#report-type-mode").value }),
        });
        const data = await resp.json();
        if (!resp.ok) throw new Error(data.error || "Không tải được mẫu.");
        applyResponse(data);
      } catch (err) {
        showBanner(err.message, "error");
      }
    });
  });

  // ---- Plain Text Check ----
  $("#btn-clear-text").addEventListener("click", () => {
    $("#plain-text-input").value = "";
    $("#text-title").value = "";
    hideBanner();
  });

  $("#btn-check-text").addEventListener("click", async () => {
    const text = $("#plain-text-input").value.trim();
    if (!text) {
      showBanner("Vui lòng dán nội dung văn bản cần kiểm tra.", "error");
      return;
    }
    hideBanner();
    const btn = $("#btn-check-text");
    btn.disabled = true;
    btn.textContent = "Đang kiểm tra...";
    try {
      const resp = await fetch("/api/check/text", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          text,
          title: $("#text-title").value.trim() || "van_ban_dan_truc_tiep.txt",
          mode: $("#reg-mode").value,
          report_type: $("#report-type-mode").value,
        }),
      });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.error || "Lỗi kiểm tra văn bản.");
      applyResponse(data);
    } catch (err) {
      showBanner(err.message, "error");
    } finally {
      btn.disabled = false;
      btn.textContent = "Kiểm tra nội dung văn bản";
    }
  });

  // ---- Export Buttons ----
  $$("[data-export]").forEach((btn) => {
    btn.addEventListener("click", () => {
      if (!state.sessionId) return;
      const fmt = btn.dataset.export;
      window.location.href = `/api/export/${fmt}/${state.sessionId}`;
    });
  });

  // ---- Filters ----
  function setSeverityFilter(sev) {
    state.severityFilter = sev;
    $$(".f-pill").forEach((p) => p.classList.toggle("active", p.dataset.filter === sev));
    renderFindings();
  }
  $$(".f-pill").forEach((btn) => {
    btn.addEventListener("click", () => setSeverityFilter(btn.dataset.filter));
  });
  $$(".stat-card").forEach((btn) => {
    btn.addEventListener("click", () => setSeverityFilter(btn.dataset.filter));
  });
  $("#category-filter").addEventListener("change", (e) => {
    state.categoryFilter = e.target.value;
    renderFindings();
  });
  $("#search-input").addEventListener("input", (e) => {
    state.searchQuery = e.target.value.trim().toLowerCase();
    renderFindings();
  });

  // ---- Apply & Render Results ----
  function applyResponse(data) {
    state.sessionId = data.session_id;
    state.results = data.results || [];
    state.activeDocIndex = 0;
    state.severityFilter = "ALL";
    state.categoryFilter = "ALL";
    state.searchQuery = "";
    $("#search-input").value = "";
    $$(".f-pill").forEach((p) => p.classList.toggle("active", p.dataset.filter === "ALL"));

    $("#results-area").classList.remove("hidden");
    $("#fix-result-card").classList.add("hidden");
    state.lastFix = null;
    renderBatchBar();
    renderActiveResult();
    $("#results-area").scrollIntoView({ behavior: "smooth", block: "start" });
  }

  // ---- Auto-Fix with Track Changes ----
  $("#btn-autofix").addEventListener("click", async () => {
    if (!state.sessionId) return;
    const groups = Array.from($("#fix-groups").querySelectorAll("input:checked")).map((c) => c.value);
    if (!groups.length) {
      showBanner("Vui lòng chọn ít nhất một nhóm lỗi để tự động chỉnh sửa.", "error");
      return;
    }
    hideBanner();
    const btn = $("#btn-autofix");
    btn.disabled = true;
    btn.textContent = "Đang sửa & tạo Track Changes...";
    try {
      const resp = await fetch(`/api/fix/${state.sessionId}/${state.activeDocIndex}`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          groups,
          review: true,
          mode: $("#reg-mode").value,
          report_type: $("#report-type-mode").value,
        }),
      });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.error || "Không thể tự động chỉnh sửa văn bản.");
      state.lastFix = data;
      renderFixResult(data);
    } catch (err) {
      showBanner(err.message, "error");
    } finally {
      btn.disabled = false;
      btn.textContent = "✨ Sửa tự động (kèm Track Changes)";
    }
  });

  function renderFixResult(fx) {
    const card = $("#fix-result-card");
    card.classList.remove("hidden");
    $("#fix-total-changes").textContent = String(fx.total_changes || 0);
    $("#fix-audit-id").textContent = `Mã lượt: ${fx.session_id} · Mã bản sửa: ${fx.fix_id}`;
    renderRemainingFindings(fx.after_result);

    renderFixSummary(fx);
    renderWordReview(fx);

    const dlBtn = $("#btn-download-fixed");
    dlBtn.classList.toggle("hidden", !fx.download_url);
    if (fx.download_url) dlBtn.href = fx.download_url;
    else dlBtn.removeAttribute("href");
    $("#btn-view-after-check").classList.toggle("hidden", !fx.recheck_url);
    dlBtn.textContent = fx.source_type === "docx"
      ? "Tải bản Word đã duyệt"
      : "Tải bản văn bản đã sửa";

    const copyBtn = $("#btn-copy-fixed-text");
    const plainBox = $("#fix-plain-text-box");
    if (fx.fixed_text) {
      copyBtn.classList.remove("hidden");
      plainBox.classList.remove("hidden");
      $("#fix-plain-text-out").value = fx.fixed_text;
    } else {
      copyBtn.classList.add("hidden");
      plainBox.classList.add("hidden");
    }

    renderProposedChanges(fx);
    card.scrollIntoView({ behavior: "smooth", block: "start" });
  }

  function renderFixSummary(fx) {
    const b = fx.before_summary || { score: 0, counts: { ERROR: 0, WARNING: 0 } };
    const a = fx.after_summary || { score: 0, counts: { ERROR: 0, WARNING: 0 } };
    $("#fix-score-compare").innerHTML = `
      <span class="compare-pill">Điểm: ${b.score}% → <b>${a.score}%</b></span>
      <span class="compare-pill ${a.counts.ERROR === 0 ? "good" : "bad"}">Lỗi: ${b.counts.ERROR} → ${a.counts.ERROR}</span>
      <span class="compare-pill">Cảnh báo: ${b.counts.WARNING} → ${a.counts.WARNING}</span>
    `;

  }

  function renderProposedChanges(fx) {

    // Inline diff preview
    const diffSec = $("#fix-diff-section");
    const diffList = $("#fix-diff-list");
    if (fx.diff_preview && fx.diff_preview.length) {
      diffSec.classList.remove("hidden");
      diffList.innerHTML = fx.diff_preview.map((item) => {
        const htmlSegs = item.segments.map((s) => {
          if (s.op === "del") return `<span class="diff-del">${esc(s.text)}</span>`;
          if (s.op === "ins") return `<span class="diff-ins">${esc(s.text)}</span>`;
          return esc(s.text);
        }).join("");
        return `
          <div class="diff-item">
            <div class="diff-meta">${esc(item.location)} • ${esc(item.category)}</div>
            <div class="diff-body">${htmlSegs}</div>
          </div>
        `;
      }).join("");
    } else {
      diffSec.classList.add("hidden");
      diffList.innerHTML = "";
    }

    // Full change log table
    const tbody = $("#fix-changes-tbody");
    if (fx.changes && fx.changes.length) {
      tbody.innerHTML = fx.changes.map((c) => `
        <tr>
          <td>${c.id}</td>
          <td><span class="kind-chip ${esc(c.kind)}">${esc(KIND_LABEL[c.kind] || c.kind)}</span></td>
          <td><small>${esc(c.location)}</small></td>
          <td><b>${esc(c.category)}:</b> ${esc(c.description)}</td>
          <td><small>${esc(c.before)}</small></td>
          <td><small>${esc(c.after)}</small></td>
          <td><small>${esc(c.regulation_ref)}</small></td>
        </tr>
      `).join("");
    } else {
      tbody.innerHTML = `<tr><td colspan="7" style="text-align:center;color:#475569;padding:16px">Văn bản đã đạt chuẩn ở các mục có thể sửa tự động — không cần thay đổi gì thêm.</td></tr>`;
    }

  }

  function renderWordReview(fix) {
    const panel = $("#fix-review");
    panel.classList.toggle("hidden", !fix.review_url);
    const list = $("#fix-review-list");
    list.replaceChildren();
    $("#fix-review-status").textContent = fix.review_url
      ? "Kết quả phía trên là ước tính khi áp dụng toàn bộ đề xuất."
      : "";
    for (const item of fix.review_items || []) {
      const label = document.createElement("label");
      label.className = "review-choice";
      const input = document.createElement("input");
      input.type = "checkbox";
      input.value = String(item.id);
      const detail = document.createElement("span");
      detail.textContent = [
        item.label, item.location,
        item.before && `Trước: ${item.before}`,
        item.after && `Sau: ${item.after}`,
      ].filter(Boolean).join("\n");
      label.append(input, detail);
      list.append(label);
    }
  }

  function invalidateReviewDownload() {
    const fix = state.lastFix;
    if (!fix?.review_url) return;
    delete fix.download_url;
    delete fix.recheck_url;
    $("#btn-download-fixed").removeAttribute("href");
    $("#btn-download-fixed").classList.add("hidden");
    $("#btn-view-after-check").classList.add("hidden");
    $("#fix-review-status").textContent = "Lựa chọn đã thay đổi. Bấm Áp dụng lựa chọn để tạo bản tải mới.";
  }

  $("#fix-review-list").addEventListener("change", invalidateReviewDownload);
  for (const [id, checked] of [["#fix-review-all", true], ["#fix-review-none", false]]) {
    $(id).addEventListener("click", () => {
      for (const input of $("#fix-review-list").querySelectorAll("input")) input.checked = checked;
      invalidateReviewDownload();
    });
  }

  $("#fix-review-approve").addEventListener("click", async (event) => {
    const fix = state.lastFix;
    if (!fix?.review_url) return;
    const button = event.currentTarget;
    const controls = [...$("#fix-review-list").querySelectorAll("input"), $("#fix-review-all"), $("#fix-review-none"), button];
    const selected = controls.filter(input => input.checked).map(input => Number(input.value));
    controls.forEach(control => { control.disabled = true; });
    try {
      const response = await fetch(fix.review_url, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ selected }),
      });
      const data = await response.json();
      if (!response.ok) throw new Error(data.error || "Không áp dụng được lựa chọn.");
      if (state.lastFix !== fix) return;
      Object.assign(fix, data);
      renderFixSummary(fix);
      renderRemainingFindings(fix.after_result);
      $("#fix-audit-id").textContent = `Mã lượt: ${fix.session_id} · Mã bản xuất: ${fix.fix_id}`;
      $("#btn-download-fixed").href = data.download_url;
      $("#btn-download-fixed").classList.remove("hidden");
      $("#btn-view-after-check").classList.remove("hidden");
      $("#fix-review-status").textContent = `Đã áp dụng ${data.selected_count} mục. Có thể tải bản Word.`;
    } catch (error) {
      showBanner(error.message, "error");
    } finally {
      controls.forEach(control => { control.disabled = false; });
    }
  });

  $("#btn-copy-fixed-text").addEventListener("click", async () => {
    const txt = $("#fix-plain-text-out").value;
    if (!txt) return;
    try {
      await navigator.clipboard.writeText(txt);
      showBanner("Đã sao chép văn bản đã sửa vào clipboard.", "info");
    } catch {
      $("#fix-plain-text-out").select();
      document.execCommand("copy");
      showBanner("Đã sao chép văn bản đã sửa.", "info");
    }
  });

  function renderRemainingFindings(result) {
    const list = $("#fix-remaining-findings");
    const checks = (result?.findings || []).filter(f => ["ERROR", "WARNING"].includes(f.severity));
    list.replaceChildren();
    if (!checks.length) {
      const item = document.createElement("li");
      item.textContent = "Bộ kiểm tra tự động chưa phát hiện lỗi hoặc cảnh báo trên bản này.";
      list.append(item);
      return;
    }
    for (const finding of checks) {
      const item = document.createElement("li");
      item.textContent = [
        finding.severity === "ERROR" ? "Lỗi" : "Cảnh báo",
        finding.title, finding.location, finding.suggestion, finding.regulation_ref,
      ].filter(Boolean).join(" · ");
      list.append(item);
    }
  }

  $("#btn-view-after-check").addEventListener("click", async (event) => {
    const fix = state.lastFix;
    if (!fix?.recheck_url) return;
    const button = event.currentTarget;
    button.disabled = true;
    try {
      const response = await fetch(fix.recheck_url, { method: "POST" });
      const result = await response.json();
      if (!response.ok) throw new Error(result.error || "Kiểm tra lại không thành công.");
      if (state.lastFix !== fix) return;
      renderRemainingFindings(result);
      showBanner("Đã kiểm tra lại đúng bản sửa đang hiển thị.", "info");
    } catch (error) {
      showBanner(error.message, "error");
    } finally {
      button.disabled = false;
    }
  });

  function renderBatchBar() {
    const bar = $("#batch-bar");
    if (state.results.length <= 1) {
      bar.classList.add("hidden");
      return;
    }
    bar.classList.remove("hidden");
    $("#batch-count").textContent = String(state.results.length);
    const pills = $("#batch-pills");
    pills.innerHTML = state.results
      .map((r, i) => `<button class="batch-pill ${i === state.activeDocIndex ? "active" : ""}" data-idx="${i}">${esc(r.metadata.filename)} — ${r.summary.score}%</button>`)
      .join("");
    pills.querySelectorAll(".batch-pill").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.activeDocIndex = Number(btn.dataset.idx);
        state.categoryFilter = "ALL";
        renderBatchBar();
        renderActiveResult();
      });
    });
  }

  function renderActiveResult() {
    const res = state.results[state.activeDocIndex];
    if (!res) return;
    const { metadata: m, summary: s, findings, manual_checklist: checklist } = res;

    // Score ring
    const ringColor = s.score >= 85 ? "#16a34a" : s.score >= 60 ? "#d97706" : "#dc2626";
    $("#score-ring").style.background = `conic-gradient(${ringColor} ${s.score}%, #e2e8f0 ${s.score}%)`;
    $("#score-value").textContent = `${s.score}%`;
    $("#grade-label").textContent = s.grade;
    $("#res-filename").textContent = m.filename;

    // Counts
    $("#cnt-err").textContent = s.counts.ERROR || 0;
    $("#cnt-warn").textContent = s.counts.WARNING || 0;
    $("#cnt-info").textContent = s.counts.INFO || 0;
    $("#cnt-pass").textContent = s.counts.PASS || 0;

    // Metadata grid
    const ef = m.extracted_fields || {};
    const metaItems = [
      ["Quy định kiểm tra", m.regulation_name],
      ["Cách chọn quy định", m.detected_automatically ? `Tự động (${m.detection_reason})` : "Người dùng chọn thủ công"],
      ["Loại văn bản", m.doc_kind],
    ];
    if (m.report_type_label) metaItems.push(["Loại báo cáo", m.report_type_label]);
    if (ef.ky_bao_cao) metaItems.push(["Kỳ báo cáo", ef.ky_bao_cao]);
    metaItems.push(["Nguồn dữ liệu", m.source_type === "docx" ? `DOCX (${m.section_count} section, ${m.table_count} bảng, ${m.paragraph_count} đoạn)` : "Văn bản dán trực tiếp"]);
    if (ef.co_quan_ban_hanh) metaItems.push(["Cơ quan ban hành", ef.co_quan_ban_hanh]);
    if (ef.so_ky_hieu) metaItems.push(["Số, ký hiệu", ef.so_ky_hieu]);
    if (ef.dia_danh_ngay) metaItems.push(["Địa danh & thời gian", ef.dia_danh_ngay]);
    if (ef.nguoi_ky) metaItems.push(["Người ký", ef.nguoi_ky]);
    $("#meta-grid").innerHTML = metaItems
      .map(([k, v]) => `<div class="meta-item"><strong>${esc(k)}</strong>${esc(v)}</div>`)
      .join("");

    // Category dropdown
    const cats = Array.from(new Set(findings.map((f) => f.category)));
    $("#category-filter").innerHTML = `<option value="ALL">Mọi nhóm tiêu chí (${cats.length})</option>` +
      cats.map((c) => `<option value="${esc(c)}">${esc(c)}</option>`).join("");
    $("#category-filter").value = state.categoryFilter;

    renderFindings();
    renderChecklist(checklist);
  }

  function renderFindings() {
    const res = state.results[state.activeDocIndex];
    if (!res) return;
    const order = { ERROR: 0, WARNING: 1, INFO: 2, PASS: 3 };
    const filtered = res.findings
      .filter((f) => state.severityFilter === "ALL" || f.severity === state.severityFilter)
      .filter((f) => state.categoryFilter === "ALL" || f.category === state.categoryFilter)
      .filter((f) => {
        if (!state.searchQuery) return true;
        const hay = `${f.title} ${f.message} ${f.category} ${f.expected} ${f.actual} ${f.location} ${f.regulation_ref} ${f.suggestion}`.toLowerCase();
        return hay.includes(state.searchQuery);
      })
      .sort((a, b) => (order[a.severity] ?? 9) - (order[b.severity] ?? 9));

    const list = $("#findings-list");
    if (!filtered.length) {
      list.innerHTML = `<div class="empty-findings">Không có mục nào khớp với bộ lọc hiện tại.</div>`;
      return;
    }

    list.innerHTML = filtered.map((f) => `
      <article class="finding-item ${esc(f.severity)}">
        <div class="finding-head">
          <span class="sev-badge ${esc(f.severity)}">${esc(SEV_LABEL[f.severity] || f.severity)}</span>
          <span class="cat-tag">${esc(f.category)}</span>
          <span class="ref-tag">${esc(f.regulation_ref)}</span>
        </div>
        <div class="finding-title">${esc(f.title)}</div>
        <div class="finding-msg">${esc(f.message)}</div>
        <div class="finding-details">
          ${f.expected ? `<span><b>Chuẩn:</b> ${esc(f.expected)}</span>` : ""}
          ${f.actual ? `<span><b>Thực tế:</b> ${esc(f.actual)}</span>` : ""}
          ${f.location ? `<span><b>Vị trí:</b> ${esc(f.location)}</span>` : ""}
        </div>
        ${f.suggestion ? `<div class="finding-suggestion">💡 <b>Gợi ý sửa:</b> ${esc(f.suggestion)}</div>` : ""}
      </article>
    `).join("");
  }

  function renderChecklist(items) {
    const box = $("#manual-checklist");
    const total = items.length;
    const updateProgress = () => {
      const done = box.querySelectorAll("input:checked").length;
      $("#checklist-progress").textContent = `${done}/${total} đã rà soát`;
    };
    box.innerHTML = items.map((it, i) => `
      <label class="chk-item" data-i="${i}">
        <input type="checkbox" />
        <div class="chk-body">
          <div>${esc(it.item)}</div>
          <div class="chk-meta"><b>${esc(it.group)}</b> • ${esc(it.regulation_ref)}</div>
        </div>
      </label>
    `).join("");
    box.querySelectorAll(".chk-item input").forEach((chk) => {
      chk.addEventListener("change", () => {
        chk.closest(".chk-item").classList.toggle("done", chk.checked);
        updateProgress();
      });
    });
    updateProgress();
  }

  // ---- Reference Data ----
  async function loadReferenceData() {
    try {
      const resp = await fetch("/api/reference");
      const data = await resp.json();
      $("#compare-tbody").innerHTML = data.comparison
        .map((r) => `<tr><td><b>${esc(r.item)}</b></td><td>${esc(r.nd30)}</td><td>${esc(r.hd05)}</td></tr>`)
        .join("");
      $("#nd30-typo-tbody").innerHTML = data.nd30_typography
        .map((r) => `<tr><td>${esc(r.name)}</td><td>${esc(r.case)}</td><td><b>${esc(r.size)}</b></td><td>${esc(r.style)}</td></tr>`)
        .join("");
      $("#hd05-typo-tbody").innerHTML = data.hd05_typography
        .map((r) => `<tr><td>${esc(r.name)}</td><td>${esc(r.case)}</td><td><b>${esc(r.size)}</b></td><td>${esc(r.style)}</td></tr>`)
        .join("");
      $("#nd30-abbr-tbody").innerHTML = data.nd30_doc_types
        .map((r) => `<tr><td>${esc(r.name)}</td><td><b>${esc(r.abbr)}</b></td></tr>`)
        .join("");
      $("#hd05-organ-tbody").innerHTML = data.hd05_organs
        .map((r) => `<tr><td>${esc(r.name)}</td><td><b>${esc(r.abbr)}</b></td></tr>`)
        .join("");
      state.refLoaded = true;
    } catch (err) {
      console.error("Không tải được bảng tra cứu:", err);
    }
  }
})();
