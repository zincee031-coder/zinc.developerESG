// ── Navigation ──
let currentSection = "gri-collector";
let currentIndustry = null;
let currentCopilotTab = "gri";
let currentDbFilter = "all";
let allStandards = {};
let allDetails = {};

function switchSection(sectionId) {
  currentSection = sectionId;
  document.querySelectorAll(".section").forEach(s => s.classList.remove("active"));
  document.querySelectorAll(".nav-tab").forEach(t => t.classList.remove("active"));
  document.getElementById(sectionId).classList.add("active");
  document.querySelector(`.nav-tab[data-section="${sectionId}"]`).classList.add("active");

  if (sectionId === "gri-collector") loadIndustries();
  else if (sectionId === "esg-copilot") { loadCopilotIndustrySelect(); initCopilot(); }
  else if (sectionId === "esg-db") loadIndicatorDatabase();
}

// ── GRI Collector ──
async function loadIndustries() {
  const res = await fetch("/api/industries");
  const industries = await res.json();
  const sel = document.getElementById("industry-selector");
  sel.innerHTML = industries.map(ind => `
    <button class="industry-btn" data-id="${ind.id}" onclick="selectIndustry('${ind.id}')">
      ${ind.name}
      <span class="tip">${ind.name_en}</span>
    </button>
  `).join("");
}

async function selectIndustry(id) {
  currentIndustry = id;
  document.querySelectorAll(".industry-btn").forEach(b => b.classList.remove("active"));
  document.querySelector(`.industry-btn[data-id="${id}"]`).classList.add("active");
  document.getElementById("gri-content").style.display = "block";
  document.getElementById("gri-content").innerHTML = '<div class="loading">加载中...</div>';

  const [standardsRes, industryNameRes] = await Promise.all([
    fetch(`/api/industry/${id}/gri`),
    fetch("/api/industries"),
  ]);
  const standards = await standardsRes.json();
  const industries = await industryNameRes.json();
  const indName = industries.find(i => i.id === id)?.name || id;

  // Store for export
  window._currentIndustryStandards = standards;
  window._currentIndustryId = id;
  window._currentIndustryName = indName;

  // Stats
  const economic = standards.filter(s => s.category === "经济").length;
  const env = standards.filter(s => s.category === "环境").length;
  const social = standards.filter(s => s.category === "社会").length;

  let html = `
    <div class="stat-grid">
      <div class="stat-card"><div class="num">${standards.length}</div><div class="label">相关GRI标准总数</div></div>
      <div class="stat-card"><div class="num">${economic}</div><div class="label">经济类</div></div>
      <div class="stat-card"><div class="num">${env}</div><div class="label">环境类</div></div>
      <div class="stat-card"><div class="num">${social}</div><div class="label">社会类</div></div>
    </div>
    <div class="industry-context">
      <strong>${indName}行业</strong> — 以下列出与该行业高度相关的GRI标准及其详细解释。
      点击指标名称查看完整定义、行业意义和关联风险。点击按钮导出Excel数据采集表。
    </div>
    <div style="margin-bottom: 16px;">
      <button class="btn btn-accent" onclick="exportExcel()">
        📥 导出Excel数据采集表
      </button>
    </div>
  `;

  // Table
  html += `<table class="gri-table"><thead><tr>
    <th>GRI编号</th><th>指标名称</th><th>类别</th><th>指标解释</th>
    <th>数据来源</th><th>行业意义</th><th>关联风险</th>
  </tr></thead><tbody>`;

  let currentCat = "";
  for (const s of standards) {
    if (s.category !== currentCat) {
      currentCat = s.category;
      const tagClass = currentCat === "经济" ? "tag-economy" :
        currentCat === "环境" ? "tag-environment" : "tag-social";
      html += `<tr class="cat-row"><td colspan="7">${currentCat}类</td></tr>`;
    }
    const tagClass = s.category === "经济" ? "tag-economy" :
      s.category === "环境" ? "tag-environment" : currentCat === "通用标准" ? "tag-universal" : "tag-social";

    html += `<tr>
      <td><strong>${s.number}</strong></td>
      <td><a href="#" onclick="showDetail('${s.id}');return false;" style="color:var(--primary);font-weight:600;">${s.name_cn}</a></td>
      <td><span class="tag ${tagClass}">${s.category}</span></td>
      <td>${truncate(s.definition, 80)}</td>
      <td>${s.data_source || "-"}</td>
      <td>${truncate(s.industry_significance, 60)}</td>
      <td>${truncate(s.risk_context, 60)}</td>
    </tr>`;
  }

  html += "</tbody></table>";
  document.getElementById("gri-content").innerHTML = html;
}

function truncate(text, len) {
  if (!text) return "-";
  return text.length > len ? text.substr(0, len) + "..." : text;
}

async function showDetail(id) {
  const res = await fetch("/api/gri-details");
  const details = await res.json();
  const d = details[id];
  if (!d) return;

  const overlay = document.getElementById("detail-modal");
  document.getElementById("detail-modal-title").textContent = id.replace("GRI", "GRI ");
  document.getElementById("detail-modal-subtitle").textContent = allStandards[id]?.name_cn || "";

  document.getElementById("detail-definition").textContent = d.definition || "-";
  document.getElementById("detail-definition-en").textContent = d.definition_en || "-";
  document.getElementById("detail-data-source").textContent = d.data_source || "-";
  document.getElementById("detail-calculation").textContent = d.calculation_method || "-";
  document.getElementById("detail-industries").textContent = d.applicable_industries || "-";
  document.getElementById("detail-regulations").textContent = d.related_regulations || "-";
  document.getElementById("detail-ratings").textContent = d.related_ratings || "-";
  document.getElementById("detail-significance").textContent = d.industry_significance || "-";
  document.getElementById("detail-risk").textContent = d.risk_context || "-";
  overlay.classList.add("show");
}

function closeDetail() {
  document.getElementById("detail-modal").classList.remove("show");
}

async function exportExcel() {
  const id = window._currentIndustryId;
  if (!id) return;
  window.open(`/api/industry/${id}/export-excel`);
}

// ── ESG Copilot ──
async function loadCopilotIndustrySelect() {
  const res = await fetch("/api/industries");
  const inds = await res.json();
  const sel = document.getElementById("copilot-industry");
  if (sel.options.length <= 1) {
    inds.forEach(ind => {
      const opt = document.createElement("option");
      opt.value = ind.id;
      opt.textContent = ind.name;
      sel.appendChild(opt);
    });
  }
}

function switchCopilotTab(tabId) {
  currentCopilotTab = tabId;
  document.querySelectorAll(".copilot-tab").forEach(t => t.classList.remove("active"));
  document.querySelectorAll(".copilot-panel").forEach(p => p.classList.remove("active"));
  document.querySelector(`.copilot-tab[data-tab="${tabId}"]`).classList.add("active");
  document.getElementById(`panel-${tabId}`).classList.add("active");
}

async function initCopilot() {
  loadCopilotGRI();
  loadCopilotSASB();
  loadCopilotCDP();
  loadCopilotReport();
  loadCopilotChecklist();
  loadCopilotRisks();
  loadCopilotBenchmarks();
}

async function loadCopilotGRI() {
  const [standardsRes, detailsRes] = await Promise.all([
    fetch("/api/gri-standards"),
    fetch("/api/gri-details"),
  ]);
  allStandards = await standardsRes.json();
  allDetails = await detailsRes.json();

  const id = document.getElementById("copilot-industry").value;
  if (!id) return;

  const mappingRes = await fetch(`/api/industry/${id}/gri`);
  const griList = await mappingRes.json();

  const container = document.getElementById("copilot-gri-content");
  let html = `<div class="tab-note">根据当前行业筛选，共 ${griList.length} 个相关GRI标准</div><table class="gri-table"><thead><tr>
    <th>编号</th><th>名称</th><th>类别</th><th>中文定义</th>
  </tr></thead><tbody>`;

  for (const s of griList) {
    const tagClass = s.category === "经济" ? "tag-economy" :
      s.category === "环境" ? "tag-environment" : "tag-social";
    html += `<tr>
      <td><strong>${s.number}</strong></td>
      <td>${s.name_cn}</td>
      <td><span class="tag ${tagClass}">${s.category}</span></td>
      <td>${truncate(s.definition, 60)}</td>
    </tr>`;
  }
  html += "</tbody></table>";
  container.innerHTML = html;
}

async function loadCopilotSASB() {
  const id = document.getElementById("copilot-industry").value;
  if (!id) return;
  const res = await fetch("/api/sasb-references");
  const data = await res.json();
  document.getElementById("copilot-sasb-content").innerHTML =
    `<div class="tab-note">SASB行业标准实质性议题参考</div>
     <div class="card">${data[id] || "请选择行业查看SASB参考信息"}</div>`;
}

async function loadCopilotCDP() {
  const res = await fetch("/api/cdp-reference");
  const data = await res.json();
  let html = `<div class="tab-note">CDP问卷各模块章节参考</div>`;
  for (const [key, val] of Object.entries(data)) {
    html += `<div class="checklist-group">
      <h4>${val.title}</h4>
      ${val.sections.map(s => `<div class="list-item">${s}</div>`).join("")}
    </div>`;
  }
  document.getElementById("copilot-cdp-content").innerHTML = html;
}

async function loadCopilotReport() {
  const res = await fetch("/api/report-outline");
  const data = await res.json();
  let html = `<div class="tab-note">ESG报告标准目录结构（可参考GRI 2021通用标准编制）</div>`;
  data.forEach(item => {
    html += `<div class="outline-section">
      <div class="sec-title">${item.section}</div>
      <div class="sec-content">${item.content}</div>
    </div>`;
  });
  document.getElementById("copilot-report-content").innerHTML = html;
}

async function loadCopilotChecklist() {
  const mappingRes = await fetch("/api/industry-gri");
  const standardsRes = await fetch("/api/gri-standards");
  const detailsRes = await fetch("/api/gri-details");
  const mapping = await mappingRes.json();
  const standards = await standardsRes.json();
  const details = await detailsRes.json();

  const id = document.getElementById("copilot-industry").value;
  if (!id || !mapping[id]) return;

  const griIds = mapping[id];
  let html = `<div class="tab-note">共 ${griIds.length} 项数据采集项，请逐项确认数据准备情况</div>`;

  let currentCat = "";
  for (const gid of griIds) {
    const s = standards[gid];
    if (!s) continue;
    if (s.category !== currentCat) {
      currentCat = s.category;
      const tagClass = currentCat === "经济" ? "tag-economy" :
        currentCat === "环境" ? "tag-environment" : "tag-social";
      html += `<div class="checklist-group"><h4><span class="tag ${tagClass}">${currentCat}</span></h4>`;
    }
    html += `<label class="checklist-item">
      <input type="checkbox" onchange="updateChecklistProgress()">
      <strong>${s.number}</strong> — ${s.name_cn}
    </label>`;
  }
  html += `</div><div style="margin-top:12px;font-size:13px;color:var(--text-light);">
    已选择: <span id="checklist-count">0</span> / ${griIds.length}</div>`;
  document.getElementById("copilot-checklist-content").innerHTML = html;
}

function updateChecklistProgress() {
  const checked = document.querySelectorAll("#copilot-checklist-content input:checked").length;
  document.getElementById("checklist-count").textContent = checked;
}

async function loadCopilotRisks() {
  const id = document.getElementById("copilot-industry").value;
  if (!id) return;
  const res = await fetch("/api/risk-alerts");
  const data = await res.json();
  const risks = data[id] || [];
  if (!risks.length) {
    document.getElementById("copilot-risks-content").innerHTML = '<div class="tab-note">请选择行业查看风险提示</div>';
    return;
  }
  let html = `<div class="tab-note">该行业主要ESG风险提示</div>`;
  risks.forEach(r => {
    const levelClass = r.level === "高" ? "risk-high" : r.level === "中高" ? "risk-med-high" : "risk-mid";
    const badgeClass = r.level === "高" ? "risk-level-high" : r.level === "中高" ? "risk-level-mid" : "risk-level-low";
    html += `<div class="risk-card ${levelClass}">
      <span class="risk-level ${badgeClass}">${r.level}</span>
      <div><strong>${r.risk}</strong><br><span style="font-size:13px;color:#555;">${r.description}</span></div>
    </div>`;
  });
  document.getElementById("copilot-risks-content").innerHTML = html;
}

async function loadCopilotBenchmarks() {
  const id = document.getElementById("copilot-industry").value;
  if (!id) return;
  const res = await fetch("/api/benchmark-cases");
  const data = await res.json();
  const cases = data[id] || [];
  if (!cases.length) {
    document.getElementById("copilot-benchmarks-content").innerHTML = '<div class="tab-note">请选择行业查看对标案例</div>';
    return;
  }
  let html = `<div class="tab-note">行业ESG对标参考案例</div>`;
  cases.forEach(c => {
    html += `<div class="benchmark-card">
      <div class="company">${c.company}</div>
      <div class="highlight">${c.highlight}</div>
    </div>`;
  });
  document.getElementById("copilot-benchmarks-content").innerHTML = html;
}

function onCopilotIndustryChange() {
  loadCopilotGRI();
  loadCopilotSASB();
  loadCopilotChecklist();
  loadCopilotRisks();
  loadCopilotBenchmarks();
}

// ── ESG Indicator Database ──
async function loadIndicatorDatabase() {
  const res = await fetch("/api/gri-standards");
  allStandards = await res.json();
  renderDBList("all");
}

function renderDBList(filter) {
  currentDbFilter = filter;
  document.querySelectorAll(".filter-btn").forEach(b => b.classList.remove("active"));
  document.querySelector(`.filter-btn[data-filter="${filter}"]`)?.classList.add("active");

  const search = (document.getElementById("db-search-input")?.value || "").toLowerCase();
  let list = Object.entries(allStandards);

  if (filter !== "all") {
    const catMap = { "economy": "经济", "environment": "环境", "social": "社会", "universal": "通用标准" };
    list = list.filter(([_, s]) => s.category === catMap[filter]);
  }

  if (search) {
    list = list.filter(([id, s]) =>
      id.toLowerCase().includes(search) ||
      s.number.toLowerCase().includes(search) ||
      s.name.toLowerCase().toLowerCase().includes(search) ||
      s.name_cn.toLowerCase().includes(search)
    );
  }

  const container = document.getElementById("db-list");
  if (list.length === 0) {
    container.innerHTML = '<div class="loading">未找到匹配的标准</div>';
    return;
  }

  let html = "";
  list.forEach(([id, s]) => {
    const tagClass = s.category === "经济" ? "tag-economy" :
      s.category === "环境" ? "tag-environment" :
      s.category === "通用标准" ? "tag-universal" : "tag-social";
    html += `<div class="db-item" onclick="showDetail('${id}')">
      <div class="number">${s.number}</div>
      <div class="info">
        <div class="name">${s.name_cn}</div>
        <div class="cat"><span class="tag ${tagClass}">${s.category}</span> ${s.name}</div>
      </div>
      <div class="db-arrow">→</div>
    </div>`;
  });
  container.innerHTML = html;
}

function filterDB(filter) {
  renderDBList(filter);
}

function searchDB() {
  renderDBList(currentDbFilter);
}

// ── Init ──
document.addEventListener("DOMContentLoaded", () => {
  switchSection("gri-collector");
  // Click outside modal to close
  document.getElementById("detail-modal").addEventListener("click", (e) => {
    if (e.target === e.currentTarget) closeDetail();
  });
  // Enter key on search
  document.getElementById("db-search-input")?.addEventListener("keyup", (e) => {
    if (e.key === "Enter") searchDB();
  });
});
