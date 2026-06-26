const ACCOUNTS = {
  admin: { password: "123456", name: "陈老师", role: "PC 管理端", view: "pc" },
  inspector: { password: "123456", name: "李同学", role: "巡检移动端", view: "mobile" },
  regulator: { password: "123456", name: "监管老师", role: "监管端", view: "regulator" },
  warehouse: { password: "123456", name: "赵老师", role: "仓管员", view: "pc" }
};

const PORTALS = {
  pc: { key: "pc", roleValue: "admin", title: "PC 管理端", accountHint: "admin / warehouse", route: "/?portal=pc" },
  mobile: { key: "mobile", roleValue: "inspector", title: "巡检移动端", accountHint: "inspector", route: "/?portal=mobile" },
  regulator: { key: "regulator", roleValue: "regulator", title: "监管端", accountHint: "regulator", route: "/?portal=regulator" }
};

const PC_SECTIONS_BY_ROLE = {
  admin: ["overview", "institution", "user", "warehouse", "chemical", "evidence", "intelligence", "source"],
  warehouse: ["warehouse", "chemical", "evidence"]
};

const PC_DEFAULT_SECTION_BY_ROLE = {
  admin: "overview",
  warehouse: "warehouse"
};

const MOBILE_TIMELINE_PAGE_SIZE = 5;

function portalFromUrl() {
  const params = new URLSearchParams(window.location.search);
  const key = params.get("portal") || "pc";
  return PORTALS[key] || PORTALS.pc;
}

function portalFromRole(roleValue) {
  const account = ACCOUNTS[roleValue];
  if (account) {
    return Object.values(PORTALS).find((portal) => portal.key === account.view) || PORTALS.pc;
  }
  return Object.values(PORTALS).find((portal) => portal.roleValue === roleValue) || PORTALS.pc;
}

function currentPortal() {
  return state.portal || portalFromRole($("#role-select")?.value || "admin");
}

function currentRoleKey() {
  return state.user?.username || $("#role-select")?.value || "admin";
}

function pcSectionsForRole(roleKey = currentRoleKey()) {
  return PC_SECTIONS_BY_ROLE[roleKey] || PC_SECTIONS_BY_ROLE.admin;
}

function defaultPcSectionForRole(roleKey = currentRoleKey()) {
  return PC_DEFAULT_SECTION_BY_ROLE[roleKey] || "overview";
}

function normalizePcSection(section, roleKey = currentRoleKey()) {
  const allowed = pcSectionsForRole(roleKey);
  return allowed.includes(section) ? section : allowed[0];
}

function configurePortal(portal = currentPortal()) {
  state.portal = portal;
  document.body.dataset.portal = portal.key;
  const roleSelect = $("#role-select");
  const loginForm = $("#login-form");
  const routeHint = $("#portal-route-hint");
  if (roleSelect && ACCOUNTS[roleSelect.value]?.view !== portal.key) roleSelect.value = portal.roleValue;
  if (loginForm && !state.user) {
    const accountValue = roleSelect?.value || portal.roleValue;
    loginForm.username.value = accountValue;
    loginForm.password.value = ACCOUNTS[accountValue]?.password || "123456";
    $("#login-error").textContent = "";
    const nextUrl = `${window.location.pathname}${portal.route.replace("/", "")}`;
    if (window.location.search !== portal.route.slice(1)) {
      window.history.replaceState({}, "", nextUrl);
    }
  }
  if (routeHint) routeHint.textContent = `当前选择：${portal.title}，登录后只显示该端内容`;
  const pcNavLabel = $(".nav-label[data-portal-only=\"pc\"]");
  if (pcNavLabel) pcNavLabel.textContent = currentRoleKey() === "warehouse" ? "仓管端" : "PC 管理";
  $$("[data-portal-only]").forEach((el) => {
    const allowedPcSection = portal.key !== "pc"
      || !el.dataset.section
      || el.dataset.portalOnly !== "pc"
      || pcSectionsForRole().includes(el.dataset.section);
    const visible = el.dataset.portalOnly === portal.key && allowedPcSection;
    el.hidden = !visible;
    if (!el.classList.contains("nav-item")) return;
    el.disabled = !visible;
    const activeSection = sectionForPortal(portal.key);
    el.classList.toggle("active", visible && (el.dataset.section ? el.dataset.section === activeSection : el.dataset.view === portal.key));
  });
  return portal;
}

const state = {
  user: null,
  view: "pc",
  overview: null,
  overviewRetryTimer: null,
  overviewRetryCount: 0,
  lastReceipt: null,
  mobileTimelinePage: 0,
  portal: null,
  pcSection: "overview",
  mobileSection: "mobile-overview",
  regulatorSection: "reg-overview"
};

const $ = (selector) => document.querySelector(selector);
const $$ = (selector) => Array.from(document.querySelectorAll(selector));

function sectionForPortal(portalKey) {
  if (portalKey === "mobile") return state.mobileSection;
  if (portalKey === "regulator") return state.regulatorSection;
  return state.pcSection;
}

function nextId(prefix) {
  const now = new Date();
  const ymd = [
    now.getFullYear(),
    String(now.getMonth() + 1).padStart(2, "0"),
    String(now.getDate()).padStart(2, "0")
  ].join("");
  return `${prefix}-${ymd}-${String(Math.floor(Math.random() * 900) + 100)}`;
}

async function api(path, options = {}) {
  const response = await fetch(path, {
    ...options,
    headers: {
      "Content-Type": "application/json",
      ...(state.user ? {
        "X-Lab-Role": state.user.username
      } : {}),
      ...(options.headers || {})
    }
  });
  const data = await response.json();
  if (!response.ok) {
    throw new Error(data.error || "请求失败");
  }
  return data;
}

function formatTime(value) {
  if (!value) return "--";
  return new Date(value).toLocaleString("zh-CN", { hour12: false });
}

function shortHash(value, head = 10, tail = 8) {
  if (!value) return "--";
  if (value.length <= head + tail + 3) return value;
  return `${value.slice(0, head)}...${value.slice(-tail)}`;
}

function formJson(form) {
  const data = Object.fromEntries(new FormData(form).entries());
  for (const checkbox of form.querySelectorAll('input[type="checkbox"]')) {
    data[checkbox.name] = checkbox.checked;
  }
  return data;
}

function showActionFeedback({ title, detail = "", meta = "", status = "info" }) {
  const box = $("#action-feedback");
  if (!box) return;
  box.hidden = false;
  box.className = `action-feedback ${status}`;
  $("#feedback-title").textContent = title;
  $("#feedback-detail").textContent = detail;
  $("#feedback-meta").textContent = meta || new Date().toLocaleTimeString("zh-CN", { hour12: false });
}

function toast(message, status = "info") {
  showActionFeedback({ title: message, status });
}

function initLoginParticles() {
  const canvas = $("#login-particles");
  if (!canvas || window.matchMedia("(prefers-reduced-motion: reduce)").matches) return;

  const ctx = canvas.getContext("2d");
  const colors = ["#6f2479", "#12a59a", "#d7a12a", "#72ced7"];
  let particles = [];
  let width = 0;
  let height = 0;
  let rafId = 0;

  const reset = () => {
    const rect = canvas.getBoundingClientRect();
    const dpr = Math.min(window.devicePixelRatio || 1, 2);
    width = Math.max(1, Math.floor(rect.width));
    height = Math.max(1, Math.floor(rect.height));
    canvas.width = Math.floor(width * dpr);
    canvas.height = Math.floor(height * dpr);
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);

    const startY = Math.min(170, height * 0.18);
    const count = Math.min(54, Math.max(26, Math.round((width * height) / 32000)));
    particles = Array.from({ length: count }, (_, index) => {
      const band = index % 4;
      return {
        x: width * (0.52 + Math.random() * 0.43),
        y: startY + Math.random() * Math.max(120, height - startY - 40),
        r: 1.4 + Math.random() * 2.3,
        vx: (Math.random() - 0.5) * 0.16,
        vy: (Math.random() - 0.5) * 0.12,
        phase: Math.random() * Math.PI * 2,
        color: colors[band],
        band
      };
    });
  };

  const draw = (time) => {
    ctx.clearRect(0, 0, width, height);
    const active = !$("#login-screen")?.classList.contains("hidden");
    if (!active) {
      rafId = requestAnimationFrame(draw);
      return;
    }

    const leftBound = width * 0.5;
    const rightBound = width * 0.98;
    const topBound = Math.min(170, height * 0.18);
    const bottomBound = height - 26;

    for (const p of particles) {
      p.x += p.vx + Math.sin(time / 1800 + p.phase) * 0.018;
      p.y += p.vy + Math.cos(time / 2200 + p.phase) * 0.018;
      if (p.x < leftBound || p.x > rightBound) p.vx *= -1;
      if (p.y < topBound || p.y > bottomBound) p.vy *= -1;
      p.x = Math.min(rightBound, Math.max(leftBound, p.x));
      p.y = Math.min(bottomBound, Math.max(topBound, p.y));
    }

    for (let i = 0; i < particles.length; i += 1) {
      for (let j = i + 1; j < particles.length; j += 1) {
        const a = particles[i];
        const b = particles[j];
        const dx = a.x - b.x;
        const dy = a.y - b.y;
        const distance = Math.hypot(dx, dy);
        if (distance < 128 && Math.abs(a.band - b.band) <= 2) {
          ctx.globalAlpha = (1 - distance / 128) * 0.18;
          ctx.strokeStyle = a.band === b.band ? "#6f2479" : "#0f9f9a";
          ctx.lineWidth = 1;
          ctx.beginPath();
          ctx.moveTo(a.x, a.y);
          ctx.lineTo(b.x, b.y);
          ctx.stroke();
        }
      }
    }

    for (const p of particles) {
      const pulse = 0.65 + Math.sin(time / 900 + p.phase) * 0.25;
      ctx.globalAlpha = 0.25;
      ctx.fillStyle = p.color;
      ctx.beginPath();
      ctx.arc(p.x, p.y, p.r * 3.2, 0, Math.PI * 2);
      ctx.fill();
      ctx.globalAlpha = 0.82;
      ctx.beginPath();
      ctx.arc(p.x, p.y, p.r * pulse, 0, Math.PI * 2);
      ctx.fill();
    }
    ctx.globalAlpha = 1;
    rafId = requestAnimationFrame(draw);
  };

  reset();
  window.addEventListener("resize", reset);
  rafId = requestAnimationFrame(draw);
  window.addEventListener("beforeunload", () => cancelAnimationFrame(rafId));
}

function setReceipt(receipt, context = {}) {
  state.lastReceipt = receipt;
  const rows = [
    ["状态", receipt.statusOK ? "成功" : receipt.message || "已返回"],
    ["交易哈希", receipt.transactionHash || receipt.hash || "--"],
    ["区块高度", receipt.blockNumber ?? "--"],
    ["Gas", receipt.gasUsed || "--"],
    ["消息", receipt.message || "--"]
  ];
  const receiptBox = $("#receipt-box");
  if (receiptBox) receiptBox.innerHTML = rows.map(([key, value]) => `<dt>${key}</dt><dd>${value}</dd>`).join("");

  const audit = receipt.audit || {};
  const action = context.action || audit.action || "链上操作";
  const doneLabel = context.doneLabel || "已提交";
  const subject = audit.subjectId || context.subjectId || "业务对象";
  const tx = receipt.transactionHash || receipt.hash || audit.receipt?.transactionHash || "--";
  const blockNumber = receipt.blockNumber ?? audit.receipt?.blockNumber ?? "--";
  const title = receipt.statusOK ? `${action}${doneLabel}` : `${action}未确认`;
  const detail = receipt.statusOK
    ? `${subject} 已写入链上。可在${context.target || "对应操作流水和监管端审计清单"}查看。`
    : (receipt.message || "WeBASE 已返回，但交易状态未确认。");
  showActionFeedback({
    title,
    detail,
    meta: `block ${blockNumber} · tx ${shortHash(tx, 12, 10)}`,
    status: receipt.statusOK ? "success" : "warn"
  });
}

function statusBadge(value) {
  const status = String(value || "--");
  const cls = /WARN|异常|SUSPENDED|DISABLED/.test(status)
    ? "warn"
    : /ACTIVE|ENABLED|QUALIFIED|REGISTERED|整改|复核|成功|已提交|链上/.test(status)
      ? "ok"
      : "info";
  return `<span class="badge ${cls}">${status}</span>`;
}

function login(user) {
  const portal = configurePortal(user.portal || currentPortal());
  state.user = { ...user, view: portal.key, portal };
  state.view = portal.key;
  if (portal.key === "pc") {
    state.pcSection = normalizePcSection(state.pcSection, state.user.username);
    if (state.user.username === "warehouse") state.pcSection = defaultPcSectionForRole("warehouse");
  }
  sessionStorage.setItem("labSafetyUser", JSON.stringify(state.user));
  document.body.classList.remove("login-open");
  $("#login-screen").classList.add("hidden");
  $("#app-shell").classList.remove("hidden");
  window.scrollTo(0, 0);
  $("#current-role").textContent = `${state.user.name} · ${state.user.role}`;
  switchView(portal.key);
  if (portal.key === "pc") switchPcSection(state.pcSection || defaultPcSectionForRole(state.user.username));
  refreshAll({ waitForLive: false });
}

function logout() {
  sessionStorage.removeItem("labSafetyUser");
  state.user = null;
  $("#app-shell").classList.add("hidden");
  $("#login-screen").classList.remove("hidden");
  document.body.classList.add("login-open");
  window.scrollTo(0, 0);
}

function switchView(view) {
  const portal = currentPortal();
  if (state.user && view !== portal.key) {
    toast("当前入口不允许切换到其他端");
    view = portal.key;
  }
  state.view = view;
  const titles = { pc: "PC 管理端", mobile: "巡检移动端", regulator: "监管端" };
  $("#view-title").textContent = titles[view];
  $$(".view").forEach((el) => el.classList.toggle("active", el.id === `${view}-view`));
  $$("[data-portal-only]").forEach((el) => {
    const allowedPcSection = portal.key !== "pc"
      || !el.dataset.section
      || el.dataset.portalOnly !== "pc"
      || pcSectionsForRole().includes(el.dataset.section);
    const visible = el.dataset.portalOnly === portal.key && allowedPcSection;
    el.hidden = !visible;
    if (!el.classList.contains("nav-item")) return;
    el.disabled = !visible;
    const activeSection = sectionForPortal(portal.key);
    el.classList.toggle("active", visible && (el.dataset.section ? el.dataset.section === activeSection : el.dataset.view === view));
  });
  if (view === "pc") switchPcSection(state.pcSection || defaultPcSectionForRole());
  if (view === "mobile") switchMobileSection(state.mobileSection || "mobile-overview");
  if (view === "regulator") switchRegulatorSection(state.regulatorSection || "reg-overview");
}

async function refreshAll({ waitForLive = true, currentOnly = false } = {}) {
  setLoadingState();
  state.overviewRetryCount = 0;
  try {
    state.overview = await loadBaseOverview();
    renderAll();
    const liveRefresh = refreshLiveOverview({ currentOnly });
    if (waitForLive) return liveRefresh;
  } catch (error) {
    toast(`链上数据读取失败：${error.message}`);
    try {
      state.overview = await api("/api/overview/demo");
      renderAll();
      scheduleOverviewRetryIfNeeded();
    } catch {
      if (!state.overview) setDataError(error);
    }
  }
}

function pendingDataset(label) {
  return { ok: false, loading: true, error: `正在读取${label}链上数据`, data: [] };
}

async function loadBaseOverview() {
  const [health, audit, submissions] = await Promise.all([
    api("/api/health"),
    api("/api/audit"),
    api("/api/submissions")
  ]);
  return {
    health,
    chemicals: pendingDataset("危化品台账"),
    institutions: pendingDataset("机构准入"),
    users: pendingDataset("用户身份"),
    evidence: pendingDataset("文件存证"),
    audit: { ok: true, data: audit },
    submissions: { ok: true, data: submissions }
  };
}

function activeDatasetKey() {
  if (state.view === "pc") {
    return {
      institution: "institutions",
      user: "users",
      warehouse: "chemicals",
      chemical: "chemicals",
      evidence: "evidence"
    }[state.pcSection] || "";
  }
  if (state.view === "mobile") return "chemicals";
  if (state.view === "regulator") {
    return ["reg-verify", "reg-lineage"].includes(state.regulatorSection) ? "evidence" : "";
  }
  return "";
}

function liveLoaders() {
  const loaders = [
    ["users", "/api/users", "用户身份"],
    ["institutions", "/api/institutions", "机构准入"],
    ["evidence", "/api/evidence", "文件存证"],
    ["chemicals", "/api/chemicals", "危化品台账"]
  ];
  const activeKey = activeDatasetKey();
  if (!activeKey) return loaders;
  return [
    ...loaders.filter(([key]) => key === activeKey),
    ...loaders.filter(([key]) => key !== activeKey)
  ];
}

async function loadDataset(key, path, label) {
  try {
    const data = await api(path);
    if (!state.overview) return;
    state.overview[key] = { ok: true, data };
  } catch (error) {
    if (!state.overview) return;
    state.overview[key] = { ok: false, error: `${label}读取失败：${error.message}`, data: state.overview[key]?.data || [] };
  }
  renderAll();
}

async function refreshLiveOverview({ currentOnly = false } = {}) {
  const loaders = liveLoaders();
  const [first, ...rest] = loaders;
  if (first) {
    await loadDataset(...first);
  }
  if (currentOnly) {
    if (rest.length) {
      Promise.resolve().then(async () => {
        for (const loader of rest) await loadDataset(...loader);
        scheduleOverviewRetryIfNeeded();
      });
    }
    return;
  }
  for (const loader of rest) {
    await loadDataset(...loader);
  }
  scheduleOverviewRetryIfNeeded();
}

function scheduleOverviewRetryIfNeeded() {
  const overview = state.overview;
  const hasError = ["chemicals", "institutions", "users", "evidence"]
    .some((key) => overview?.[key]?.error && !overview?.[key]?.loading);
  if (!hasError) {
    state.overviewRetryCount = 0;
    return;
  }
  if (state.overviewRetryTimer || state.overviewRetryCount >= 4) return;
  state.overviewRetryCount += 1;
  const retryDelay = 2500 * state.overviewRetryCount;
  state.overviewRetryTimer = setTimeout(async () => {
    state.overviewRetryTimer = null;
    try {
      await refreshLiveOverview();
      scheduleOverviewRetryIfNeeded();
    } catch {
      // Keep the current fallback view; manual refresh remains available.
    }
  }, retryDelay);
}

function setLoadingState() {
  const loading = '<div class="empty loading-line">链上数据同步中...</div>';
  const sync = $("#contract-sync");
  if (sync) sync.textContent = `正在读取真实链上数据 · ${new Date().toLocaleTimeString("zh-CN", { hour12: false })}`;
  ["#contract-grid", "#institution-list", "#user-list", "#warehouse-list", "#chemical-list", "#overview-audit-log", "#evidence-list", "#mobile-record-list", "#regulator-board"].forEach((selector) => {
    const el = $(selector);
    if (el && !el.children.length) el.innerHTML = loading;
  });
}

function setDataError(error) {
  const message = `<div class="empty error-line">链上数据暂时未返回：${error.message}</div>`;
  ["#contract-grid", "#institution-list", "#user-list", "#chemical-list", "#evidence-list", "#mobile-record-list", "#regulator-board"].forEach((selector) => {
    const el = $(selector);
    if (el) el.innerHTML = message;
  });
}

function reviewActionLabel(value) {
  return /异常复核|整改复验|整改确认|复核通过/.test(String(value || ""));
}

function hasReviewAudit(record, audit = []) {
  return audit.some((row) => row.module === "lab"
    && reviewActionLabel(row.action)
    && row.subjectId === record.chemicalId
    && (!row.subjectName || !record.location || row.subjectName.includes(record.location)));
}

function hasLaterReviewRecord(item, record) {
  return (item.records || []).some((next) => !next.warning
    && reviewActionLabel(next.action)
    && (Number(next.index) > Number(record.index) || Number(next.timestamp) > Number(record.timestamp)));
}

function collectOpenWarnings(chemicals, audit = []) {
  return chemicals.flatMap((item) => (item.records || [])
    .filter((record) => record.warning)
    .map((record) => ({ ...record, chemicalId: item.chemicalId, chemicalName: item.chemicalName, labName: item.labName })))
    .filter((record) => {
      const item = chemicals.find((chemical) => chemical.chemicalId === record.chemicalId) || { records: [] };
      return !hasLaterReviewRecord(item, record) && !hasReviewAudit(record, audit);
    });
}

function buildInsights({ chemicals, institutions, users, evidence, warnings, contracts }) {
  const records = chemicals.flatMap((item) => (item.records || []).map((record) => ({ ...record, chemical: item })));
  const activeContracts = contracts.filter((item) => item.contractAddress).length;
  const activeInstitutions = institutions.filter((item) => /ENABLED|QUALIFIED|ACTIVE/.test(item.status)).length;
  const evidenceCoverage = chemicals.length ? Math.min(100, Math.round((evidence.length / Math.max(1, chemicals.length * 3)) * 100)) : 100;
  const warningImpact = Math.min(36, warnings.length * 18);
  const missingEvidenceImpact = Math.max(0, 24 - Math.floor(evidenceCoverage / 5));
  const roleImpact = users.length >= 3 ? 0 : 12;
  const contractImpact = activeContracts >= 4 ? 0 : 14;
  const riskScore = Math.min(99, Math.max(8, 34 + warningImpact + missingEvidenceImpact + roleImpact + contractImpact));
  const riskLabel = riskScore >= 72 ? "高风险" : riskScore >= 48 ? "中风险" : "低风险";
  const pendingApprovals = warnings.length + Math.max(1, institutions.length ? institutions.length - activeInstitutions + 1 : 2);
  const highRiskChemical = chemicals.find((item) => (item.records || []).some((record) => record.warning)) || chemicals[0];
  return {
    records,
    activeContracts,
    activeInstitutions,
    evidenceCoverage,
    riskScore,
    riskLabel,
    pendingApprovals,
    highRiskChemical
  };
}

function renderAll() {
  const overview = state.overview;
  const health = overview.health;
  const chemicals = overview.chemicals.data || [];
  const institutions = overview.institutions.data || [];
  const users = overview.users.data || [];
  const evidence = overview.evidence.data || [];
  const audit = overview.audit?.data || [];
  const submissions = overview.submissions?.data || [];
  const contracts = Object.values(health.contracts || {});
  const warnings = collectOpenWarnings(chemicals, audit);
  const insights = buildInsights({ chemicals, institutions, users, evidence, warnings, contracts });

  $("#webase-url").textContent = health.webaseFront || "--";
  $("#group-id").textContent = health.groupId || "--";
  $("#block-number").textContent = health.blockNumber ?? "--";
  $("#contract-count").textContent = contracts.filter((item) => item.contractAddress).length;
  $("#warning-count").textContent = warnings.length;
  $("#risk-score").textContent = insights.riskScore;
  $("#pending-count").textContent = insights.pendingApprovals;
  const hasLoading = ["chemicals", "institutions", "users", "evidence"].some((key) => overview?.[key]?.loading);
  const hasFallback = ["chemicals", "institutions", "users", "evidence"].some((key) => overview?.[key]?.fallback);
  const currentKey = activeDatasetKey();
  const currentReady = currentKey && overview?.[currentKey]?.ok && !overview?.[currentKey]?.loading && !overview?.[currentKey]?.fallback;
  const syncLabel = currentReady && hasLoading
    ? "当前页真实链上数据"
    : hasLoading ? "正在读取真实链上数据" : hasFallback ? "示例兜底数据 · 等待链上同步" : "真实链上数据";
  $("#contract-sync").textContent = `${syncLabel} · ${new Date().toLocaleTimeString("zh-CN", { hour12: false })}`;

  renderContracts(health.contracts || {});
  renderEvidenceFlow(chemicals, institutions, users, evidence, insights);
  renderRiskRadar(insights, warnings, evidence);
  renderApprovalCenter(chemicals, institutions, evidence, warnings, insights);
  renderEmergencyPanel(insights, warnings);
  renderInstitutions(institutions, overview.institutions.error);
  renderUsers(users, overview.users.error);
  renderWarehouse(chemicals, audit);
  renderChemicals(chemicals, overview.chemicals.error, audit);
  renderEvidence(evidence, overview.evidence.error);
  renderAuditLists(audit);
  syncMobileChemicalContext(chemicals);
  renderMobileTimeline(chemicals, audit, submissions);
  renderMobileTasks(audit, submissions);
  renderMobileSubmitStatus(audit, submissions);
  renderMobileChecklist();
  renderRegulator(chemicals, institutions, users, evidence, warnings, insights, audit);
}

function renderEvidenceFlow(chemicals, institutions, users, evidence, insights) {
  const chemical = insights.highRiskChemical;
  const nodes = [
    ["机构", institutions[0]?.orgName || "待入驻", institutions[0]?.status || "PENDING"],
    ["人员", users[0]?.userName || "待确权", users[0]?.role || "ROLE"],
    ["危化品", chemical?.chemicalName || "待登记", chemical?.chemicalId || "CHEM"],
    ["文件", evidence[0]?.fileName || "待存证", evidence[0] ? shortHash(evidence[0].fileHash, 8, 6) : "HASH"],
    ["监管", insights.riskLabel, `风险 ${insights.riskScore}`]
  ];
  $("#evidence-flow").innerHTML = nodes.map(([label, title, meta], index) => `
    <div class="flow-node ${index === nodes.length - 1 ? "risk-node" : ""}">
      <span>${label}</span>
      <strong>${title}</strong>
      <small>${meta}</small>
    </div>
    ${index < nodes.length - 1 ? '<div class="flow-link"><span></span></div>' : ""}
  `).join("");
}

function renderRiskRadar(insights, warnings, evidence) {
  $("#risk-radar").innerHTML = `
    <div class="radar-ring" style="--score:${insights.riskScore}">
      <strong>${insights.riskScore}</strong>
      <span>${insights.riskLabel}</span>
    </div>
    <div class="radar-factors">
      <div><span>异常影响</span><strong>${warnings.length * 18}</strong></div>
      <div><span>证据覆盖</span><strong>${insights.evidenceCoverage}%</strong></div>
      <div><span>存证文件</span><strong>${evidence.length}</strong></div>
    </div>
  `;
}

function renderApprovalCenter(chemicals, institutions, evidence, warnings, insights) {
  const chemical = insights.highRiskChemical;
  const approvals = [
    {
      type: "领用审批",
      title: `${chemical?.chemicalName || "危化品"}高频领用复核`,
      meta: `${chemical?.labName || "A203"} · ${chemical?.custodian || "管理员"}`,
      status: "待审批"
    },
    {
      type: "异常整改",
      title: warnings[0] ? `${warnings[0].location}整改确认` : "防爆柜巡检复核",
      meta: warnings[0] ? warnings[0].note : "等待现场照片存证",
      status: warnings.length ? "高优先级" : "普通"
    },
    {
      type: "资质复审",
      title: `${institutions[0]?.orgName || "实验室"}年度资质复核`,
      meta: evidence[0] ? `关联 ${evidence[0].evidenceId}` : "待上传资质文件",
      status: "待复核"
    }
  ];
  $("#approval-list").innerHTML = approvals.map((item, index) => `
    <div class="approval-item">
      <div>
        <span>${item.type}</span>
        <strong>${item.title}</strong>
        <small>${item.meta}</small>
      </div>
      <button class="approval-action" data-approval="${index}">${item.status}</button>
    </div>
  `).join("");
}

function renderEmergencyPanel(insights, warnings) {
  const active = warnings.length > 0;
  const steps = [
    ["锁定现场", active],
    ["上传照片哈希", active],
    ["通知管理员", active],
    ["整改复验", false]
  ];
  $("#emergency-panel").innerHTML = `
    <div class="emergency-status ${active ? "active" : ""}">
      <strong>${active ? "异常处置中" : "常规待命"}</strong>
      <span>${active ? "已触发 warning 记录，建议走整改闭环" : "当前无新增异常事件"}</span>
    </div>
    <div class="emergency-steps">
      ${steps.map(([label, done]) => `<span class="${done ? "done" : ""}">${label}</span>`).join("")}
    </div>
    <button id="incident-ticket-btn" class="wide">生成处置单</button>
  `;
}

function renderContracts(contracts) {
  $("#contract-grid").innerHTML = Object.entries(contracts).map(([key, item]) => `
    <div class="contract-card">
      <strong>${item.label}</strong>
      <span>${item.contractName}</span>
      <span>${item.contractAddress || "未部署"}</span>
      <span>contractId: ${item.contractId || "--"}</span>
    </div>
  `).join("");
}

function syncNote(dataset) {
  if (!dataset?.error) return "";
  const message = dataset.loading ? dataset.error : `WeBASE 读取失败：${dataset.error}`;
  return `<div class="sync-note">${message}</div>`;
}

function renderInstitutions(rows, error) {
  if (error && !rows.length) {
    $("#institution-list").innerHTML = `<div class="empty">${error}</div>`;
    return;
  }
  const note = syncNote(state.overview?.institutions);
  $("#institution-list").innerHTML = note + (rows.length ? rows.map((item) => `
    <div class="data-item">
      <div>
        <strong>${item.orgName}</strong>
        <span>${item.orgId} · ${item.licenseNo}</span>
        <span>资质哈希：${shortHash(item.qualificationHash)}</span>
        <span>${formatTime(item.updatedAt)} · ${item.reason}</span>
      </div>
      ${statusBadge(item.status)}
    </div>
  `).join("") : '<div class="empty">暂无机构准入记录</div>');
}

function renderUsers(rows, error) {
  if (error && !rows.length) {
    $("#user-list").innerHTML = `<div class="empty">${error}</div>`;
    return;
  }
  const note = syncNote(state.overview?.users);
  $("#user-list").innerHTML = note + (rows.length ? rows.map((item) => `
    <div class="data-item">
      <div>
        <strong>${item.userName}</strong>
        <span>${item.userId} · ${item.role} · ${item.orgId}</span>
        <span>${item.account}</span>
      </div>
      ${statusBadge(item.status)}
    </div>
  `).join("") : '<div class="empty">暂无身份确权记录</div>');
}

function auditModuleName(module) {
  return { institution: "机构准入", identity: "用户身份", lab: "危化品台账", evidence: "文件存证" }[module] || "链上操作";
}

function renderOperationLog(selector, rows, predicate, emptyText) {
  const el = $(selector);
  if (!el) return;
  const selected = rows.filter(predicate).slice(0, 4);
  if (!selected.length) {
    el.innerHTML = `<div class="empty small">${emptyText}</div>`;
    return;
  }
  el.innerHTML = selected.map((row) => {
    const receipt = row.receipt || {};
    const tx = receipt.transactionHash || "等待回执";
    const block = receipt.blockNumber || "--";
    const name = row.subjectName || row.title || row.subjectId || auditModuleName(row.module);
    return `
      <div class="op-row">
        <span class="op-dot"></span>
        <div>
          <strong>${row.action || auditModuleName(row.module)}</strong>
          <small>${row.subjectId || "--"} · ${name}</small>
          <small>tx ${shortHash(tx, 12, 10)} · block ${block}</small>
        </div>
        <em>${formatTime(row.createdAt)}</em>
      </div>
    `;
  }).join("");
}

function renderAuditLists(audit) {
  renderOperationLog("#overview-audit-log", audit, () => true, "还没有新的交易操作，提交表单后会立刻出现回执。");
  renderOperationLog("#institution-audit-log", audit, (row) => row.module === "institution", "企业入驻、资质上链或权限变更后会在这里显示。");
  renderOperationLog("#user-audit-log", audit, (row) => row.module === "identity", "身份确权或角色变更后会在这里显示。");
  renderOperationLog("#chemical-audit-log", audit, (row) => row.module === "lab", "危化品登记、领用、巡检和整改记录会在这里显示。");
  renderOperationLog("#warehouse-audit-log", audit, (row) => row.module === "lab" && /入库|领用|发放|余量|归还|仓管/.test(`${row.action || ""}${row.subjectName || ""}`), "仓管提交入库、领用或余量复核后会在这里显示。");
  renderOperationLog("#evidence-audit-log", audit, (row) => row.module === "evidence", "文件哈希存证后会在这里显示。");
}

function renderWarehouse(chemicals, audit) {
  const el = $("#warehouse-list");
  if (!el) return;
  const records = chemicals.flatMap((item) => (item.records || []).map((record) => ({ ...record, chemical: item })));
  const warehouseRecords = records.filter((record) => /入库|领用|发放|余量|归还/.test(record.action) || /赵|仓管|warehouse/.test(`${record.operatorName || ""}${record.reporter || ""}`));
  const chemical = chemicals[0] || {};
  const latest = warehouseRecords.slice(-4).reverse();
  el.innerHTML = `
    <div class="warehouse-kpis">
      <div><span>在库对象</span><strong>${chemical.chemicalId || "待登记"}</strong><small>${chemical.chemicalName || "暂无危化品"}</small></div>
      <div><span>责任仓管</span><strong>${chemical.custodian || "赵老师"}</strong><small>${chemical.labName || "A203 防爆柜"}</small></div>
      <div><span>复核次数</span><strong>${warehouseRecords.length}</strong><small>入库 / 领用 / 归还</small></div>
    </div>
    <div class="warehouse-records">
      ${latest.length ? latest.map((record) => `
        <div class="warehouse-record ${record.warning ? "warn" : ""}">
          <strong>${record.action} · ${record.chemical.chemicalName || record.chemical.chemicalId}</strong>
          <span>${record.location} · ${record.quantity}</span>
          <small>${formatTime(record.timestamp)} · ${record.operatorName}</small>
        </div>
      `).join("") : '<div class="empty small">暂无仓管复核记录</div>'}
    </div>
  `;
  const form = $("#warehouse-record-form");
  if (form && chemical.chemicalId) form.chemicalId.value = chemical.chemicalId;
}

function renderChemicals(rows, error, audit = []) {
  if (error && !rows.length) {
    $("#chemical-list").innerHTML = `<div class="empty">${error}</div>`;
    renderWarningReview([], audit);
    return;
  }
  const note = syncNote(state.overview?.chemicals);
  $("#chemical-list").innerHTML = note + (rows.length ? rows.map((item) => {
    const openWarnings = (item.records || []).filter((record) => record.warning
      && !hasLaterReviewRecord(item, record)
      && !hasReviewAudit({ ...record, chemicalId: item.chemicalId }, audit));
    const hasClosedWarning = (item.records || []).some((record) => record.warning) && !openWarnings.length;
    const records = item.records.map((record) => {
      const reviewed = record.warning && !openWarnings.some((warning) => warning.index === record.index);
      return `
      <div class="record-line ${record.warning ? "warn" : ""} ${reviewed ? "reviewed" : ""}">
        <strong>${record.action} · ${record.location}</strong>
        <span>${formatTime(record.timestamp)} · ${record.operatorName} · ${record.quantity}</span>
        <span>${record.note}</span>
        <span>${shortHash(record.dataHash, 14, 12)}</span>
        ${record.warning ? `<button type="button" class="inline-review-btn" ${reviewed ? "disabled" : `data-review-warning data-chemical-id="${item.chemicalId}" data-record-index="${record.index}"`}>${reviewed ? "已追加复核" : "审视异常"}</button>` : ""}
      </div>
    `;
    }).join("");
    return `
      <div class="chemical-row">
        <div class="chemical-head">
          <div>
            <strong>${item.chemicalId}</strong>
            <span>${item.chemicalName} · ${item.hazardLevel} · ${item.labName}</span>
            <span>责任人：${item.custodian}</span>
          </div>
          ${statusBadge(openWarnings.length ? "异常待审" : hasClosedWarning ? "已复核" : item.status)}
        </div>
        ${records || '<div class="empty">暂无安全记录</div>'}
      </div>
    `;
  }).join("") : '<div class="empty">暂无危化品台账</div>');
  renderWarningReview(rows, audit);
}

function renderWarningReview(chemicals, audit = []) {
  const el = $("#warning-review-list");
  if (!el) return;
  const warnings = collectOpenWarnings(chemicals, audit);
  if (!warnings.length) {
    el.innerHTML = '<div class="empty small">暂无待审异常。新的 warning 记录会在这里生成复核入口。</div>';
    return;
  }
  el.innerHTML = warnings.map((record) => `
    <div class="warning-review-card">
      <div>
        <strong>${record.chemicalName || record.chemicalId} · ${record.location}</strong>
        <span>${record.note}</span>
        <small>${formatTime(record.timestamp)} · ${record.operatorName} · ${record.quantity}</small>
      </div>
      <button type="button" class="primary" data-review-warning data-chemical-id="${record.chemicalId}" data-record-index="${record.index}">追加复核记录</button>
    </div>
  `).join("");
}

function renderEvidence(rows, error) {
  const list = $("#evidence-list");
  if (error && !rows.length) {
    list.innerHTML = `<div class="empty">${error}</div>`;
    return;
  }
  const query = ($("#evidence-query")?.value || "").trim().toLowerCase();
  const filteredRows = query ? rows.filter((item) => [
    item.evidenceId, item.fileName, item.fileHash, item.bizType, item.relatedId, item.uploaderName
  ].some((value) => String(value || "").toLowerCase().includes(query))) : rows;
  const note = syncNote(state.overview?.evidence);
  list.innerHTML = note + (filteredRows.length ? filteredRows.map((item) => `
    <div class="data-item evidence-item">
      <div>
        <strong>${item.fileName}</strong>
        <span>${item.evidenceId} · ${item.bizType} · ${item.relatedId}</span>
        <span>${shortHash(item.fileHash, 14, 12)}</span>
        <small>${formatTime(item.timestamp)} · ${item.uploaderName || item.uploader || "--"}</small>
      </div>
      <span class="badge info">已存证</span>
    </div>
  `).join("") : `<div class="empty">${query ? "没有匹配的存证记录" : "暂无文件存证"}</div>`);
  if (rows[0]) {
    if ($("#verify-form")) $("#verify-form").fileHash.value = rows[0].fileHash;
    if ($("#evidence-verify-form")) $("#evidence-verify-form").fileHash.value = rows[0].fileHash;
  }
}

async function verifyEvidenceHash(form, resultSelector, meta = "哈希校验") {
  const button = form.querySelector('button[type="submit"]');
  const originalText = button?.textContent;
  if (button) {
    button.disabled = true;
    button.textContent = "校验中...";
  }
  try {
    const result = await api("/api/evidence/verify", { method: "POST", body: JSON.stringify(formJson(form)) });
    const target = $(resultSelector);
    if (target) target.textContent = result.matched ? `校验通过：${result.evidenceId}` : "未找到匹配存证";
    showActionFeedback({
      title: result.matched ? "哈希校验通过" : "哈希未匹配",
      detail: result.matched ? `${result.evidenceId} 已在 EvidenceArchive 合约中找到。` : "当前哈希没有对应的链上存证记录。",
      meta,
      status: result.matched ? "success" : "warn"
    });
    return result;
  } finally {
    if (button) {
      button.disabled = false;
      button.textContent = originalText;
    }
  }
}
function successfulReceipt(receipt = {}) {
  return receipt.statusOK === true || receipt.statusOK === "true";
}

function timelineSourceLabel(source) {
  const labels = {
    "mobile-task": "今日任务",
    "mobile-overview": "现场看板",
    "mobile-submit": "巡检上报",
    "pc-record": "PC 台账",
    "warehouse-record": "仓管复核"
  };
  return labels[source] || "提交存档";
}

function recordIdentity(record) {
  return [
    record.chemicalId || "",
    record.action || "",
    record.location || "",
    record.quantity || "",
    record.note || ""
  ].join("|");
}

function normalizeStoredRecord(entry) {
  const payload = entry.payload || {};
  const links = entry.links || {};
  const receipt = entry.receipt || {};
  const chemicalId = links.chemicalId || payload.chemicalId || entry.subjectId || "";
  if (!chemicalId) return null;
  return {
    chemicalId,
    taskId: links.taskId || payload.taskId || "",
    source: links.source || payload.source || "",
    action: payload.action || entry.action || "安全记录",
    operatorName: links.operatorName || payload.operatorName || entry.operator || "",
    location: payload.location || entry.subjectName || "",
    quantity: payload.quantity || "",
    note: payload.note || "",
    warning: payload.warning === true || payload.warning === "true",
    dataHash: payload.dataHash || "",
    timestamp: Date.parse(entry.createdAt) || Date.now(),
    tx: receipt.transactionHash || "",
    receipt,
    sourceLabel: timelineSourceLabel(links.source || payload.source)
  };
}

function collectStoredRecords(audit = [], submissions = []) {
  const rows = [];
  const seen = new Set();
  const push = (entry) => {
    if (!entry || entry.funcName !== "addSafetyRecord") return;
    const record = normalizeStoredRecord(entry);
    if (!record || !successfulReceipt(record.receipt)) return;
    const key = entry.auditId || entry.id || record.tx || recordIdentity(record);
    if (seen.has(key)) return;
    seen.add(key);
    rows.push(record);
  };
  submissions.forEach(push);
  audit.forEach(push);
  return rows.sort((a, b) => Number(b.timestamp) - Number(a.timestamp));
}

function collectChainRecords(chemicals = []) {
  return chemicals.flatMap((item) => (item.records || []).map((record) => ({
    ...record,
    chemicalId: item.chemicalId,
    source: "chain",
    sourceLabel: "链上读取",
    timestamp: Number(record.timestamp) || 0
  })));
}

function collectMobileTimelineRecords(chemicals, audit, submissions) {
  const storedRecords = collectStoredRecords(audit, submissions);
  const storedKeys = new Set(storedRecords.map(recordIdentity));
  const chainRecords = collectChainRecords(chemicals)
    .filter((record) => !storedKeys.has(recordIdentity(record)));
  return [...storedRecords, ...chainRecords]
    .sort((a, b) => Number(b.timestamp) - Number(a.timestamp));
}

function renderMobileTasks(audit = [], submissions = []) {
  const completedTaskIds = completedMobileTaskIds(audit, submissions);
  $$("[data-complete-task]").forEach((button) => {
    if (button.disabled && button.textContent === "正在提交...") return;
    const done = completedTaskIds.has(button.dataset.taskId);
    button.textContent = done ? "已完成" : "完成并上链";
    button.disabled = done;
    button.classList.toggle("done", done);
    button.setAttribute("aria-pressed", done ? "true" : "false");
    button.closest(".task-lane")?.classList.toggle("done", done);
  });
  const overviewTasks = $$("[data-overview-task]");
  overviewTasks.forEach((card) => {
    const done = completedTaskIds.has(card.dataset.overviewTask);
    card.classList.toggle("done", done);
    let status = card.querySelector(".task-status");
    if (!status) {
      status = document.createElement("small");
      status.className = "task-status";
      card.append(status);
    }
    status.textContent = done ? "已完成上链" : "待完成";
  });
  const doneCount = overviewTasks.filter((card) => completedTaskIds.has(card.dataset.overviewTask)).length;
  const summary = $("#mobile-task-summary");
  const hint = $("#mobile-task-hint");
  if (summary) summary.textContent = `${doneCount}/${overviewTasks.length || 3} 已完成`;
  if (hint) hint.textContent = doneCount === overviewTasks.length && overviewTasks.length ? "今日任务已全部上链" : "异常项优先复核";
}

function completedMobileTaskIds(audit = [], submissions = []) {
  return new Set(
    collectStoredRecords(audit, submissions)
      .filter((record) => record.taskId && record.action === "今日任务完成")
      .map((record) => record.taskId)
  );
}

function activeMobileChemicalId(chemicals = []) {
  const taskChemicalId = $("[data-complete-task]")?.dataset.chemicalId;
  if (taskChemicalId) return taskChemicalId;
  const formChemicalId = $("#mobile-record-form")?.chemicalId?.value;
  if (formChemicalId) return formChemicalId;
  return chemicals[0]?.chemicalId || "CHEM-20260618-001";
}

function syncMobileChemicalContext(chemicals = []) {
  const chemicalId = activeMobileChemicalId(chemicals);
  const chemical = chemicals.find((item) => item.chemicalId === chemicalId);
  $$(".scan-ticket strong, [data-mobile-section=\"mobile-scan\"] .scan-large strong").forEach((el) => {
    el.textContent = chemicalId;
  });
  [$("#mobile-record-form"), $("#mobile-submit-form")].forEach((form) => {
    if (!form?.chemicalId) return;
    form.chemicalId.value = chemicalId;
    if (form.location && chemical?.records?.length) {
      const latest = chemical.records[chemical.records.length - 1];
      form.location.value = latest.location || form.location.value;
    }
  });
}

function renderMobileSubmitStatus(audit = [], submissions = []) {
  const title = $("#mobile-submit-status-title");
  const detail = $("#mobile-submit-status-detail");
  if (!title || !detail) return;
  const latest = collectStoredRecords(audit, submissions)
    .find((record) => ["mobile-submit", "mobile-overview", "mobile-task"].includes(record.source));
  if (!latest) {
    title.textContent = "待提交";
    detail.textContent = "填写巡检上报表单并提交后，会生成交易回执并进入移动端时间线。";
    return;
  }
  title.textContent = latest.source === "mobile-task" ? "最近任务已上链" : "最近上报已上链";
  detail.textContent = `${latest.action} · ${latest.chemicalId} · ${latest.location}，交易 ${shortHash(latest.tx, 12, 10)}。`;
}

function renderMobileTimeline(chemicals, audit = [], submissions = []) {
  const records = collectMobileTimelineRecords(chemicals, audit, submissions);
  const pageCount = Math.max(1, Math.ceil(records.length / MOBILE_TIMELINE_PAGE_SIZE));
  state.mobileTimelinePage = Math.min(Math.max(0, state.mobileTimelinePage), pageCount - 1);
  const start = state.mobileTimelinePage * MOBILE_TIMELINE_PAGE_SIZE;
  const pageRows = records.slice(start, start + MOBILE_TIMELINE_PAGE_SIZE);
  $("#mobile-timeline").innerHTML = pageRows.length ? pageRows.map((record) => `
    <div class="timeline-item ${record.warning ? "warn" : ""}">
      <strong>${record.action} · ${record.chemicalId}</strong>
      <span>${record.location} · ${record.quantity}</span>
      <span>${formatTime(record.timestamp)} · ${record.operatorName}</span>
      <small>${record.sourceLabel}${record.tx ? ` · ${shortHash(record.tx, 10, 8)}` : ""}</small>
    </div>
  `).join("") : '<div class="empty">暂无巡检记录</div>';
  const pager = $("#mobile-timeline-pager");
  if (pager) {
    pager.hidden = records.length <= MOBILE_TIMELINE_PAGE_SIZE;
    pager.innerHTML = `
      <button type="button" data-mobile-timeline-page="prev" ${state.mobileTimelinePage === 0 ? "disabled" : ""}>上一页</button>
      <span>第 ${state.mobileTimelinePage + 1}/${pageCount} 页 · 共 ${records.length} 条</span>
      <button type="button" data-mobile-timeline-page="next" ${state.mobileTimelinePage >= pageCount - 1 ? "disabled" : ""}>下一页</button>
    `;
  }
  $("#mobile-clock").textContent = new Date().toLocaleTimeString("zh-CN", { hour12: false });
}

function renderMobileChecklist() {
  const checks = $$("#mobile-checklist input[type=\"checkbox\"]");
  const done = checks.filter((item) => item.checked).length;
  const progress = $("#check-progress");
  if (progress) {
    progress.textContent = `${done}/${checks.length}`;
  }
}

function renderRegulator(chemicals, institutions, users, evidence, warnings, insights, audit) {
  $("#regulator-board").innerHTML = [
    ["准入机构", institutions.length, "ENABLED / QUALIFIED"],
    ["确权人员", users.length, "ADMIN / WAREHOUSE / INSPECTOR"],
    ["存证文件", evidence.length, "哈希可校验"],
    ["异常闭环", warnings.length, "warning 记录"]
  ].map(([label, value, desc]) => `
    <div class="board-card">
      <span>${label}</span>
      <strong>${value}</strong>
      <span>${desc}</span>
    </div>
  `).join("");

  const chainAuditRows = [
    ...institutions.map((item) => ({ type: "机构准入", name: item.orgName, status: item.status, meta: item.orgId })),
    ...users.map((item) => ({ type: "身份确权", name: item.userName, status: item.role, meta: item.userId })),
    ...evidence.map((item) => ({ type: "文件存证", name: item.fileName, status: item.bizType, meta: item.evidenceId })),
    ...warnings.map((item) => ({ type: "异常记录", name: `${item.action} · ${item.location}`, status: "warning", meta: item.note }))
  ];
  const receiptRows = audit.map((item) => ({
    type: item.action || auditModuleName(item.module),
    name: item.subjectName || item.title || item.subjectId,
    status: item.receipt?.statusOK ? "链上成功" : "已提交",
    meta: `${item.subjectId || "--"} · ${shortHash(item.receipt?.transactionHash || "", 10, 8)}`
  }));
  const auditRows = [...receiptRows, ...chainAuditRows];
  $("#audit-table").innerHTML = auditRows.length ? auditRows.slice(0, 18).map((item) => `
    <div class="audit-row">
      <strong>${item.type}</strong>
      <span>${item.name}</span>
      <small>${item.meta || "--"}</small>
      ${statusBadge(item.status)}
    </div>
  `).join("") : '<div class="empty">暂无审计数据</div>';

  renderRiskHeatmap(chemicals, users, warnings, insights);
  renderRegulatorFlow(evidence, chemicals, institutions);
}

function renderRiskHeatmap(chemicals, users, warnings, insights) {
  const chemical = insights.highRiskChemical;
  const rows = [
    ["A203 防爆柜 02", insights.riskScore, warnings.length ? "异常复核" : "正常巡检"],
    [chemical?.chemicalName || "危化品台账", Math.max(28, insights.riskScore - 18), chemical?.hazardLevel || "待登记"],
    [users.find((item) => item.role === "INSPECTOR")?.userName || "巡检人员", 42 + warnings.length * 8, "巡检执行"],
    ["文件哈希覆盖", Math.max(18, 100 - insights.evidenceCoverage), `${insights.evidenceCoverage}% 已覆盖`]
  ];
  $("#risk-heatmap").innerHTML = rows.map(([label, score, desc]) => {
    const level = score >= 70 ? "hot" : score >= 45 ? "warm" : "cool";
    return `
      <div class="heat-item ${level}">
        <strong>${label}</strong>
        <span>${desc}</span>
        <div class="heat-bar"><i style="width:${Math.min(100, score)}%"></i></div>
        <em>${score}</em>
      </div>
    `;
  }).join("");
}

function renderRegulatorFlow(evidence, chemicals, institutions) {
  const rows = evidence.slice(0, 5).map((item) => ({
    title: item.fileName,
    meta: `${item.bizType} · ${item.relatedId}`,
    hash: shortHash(item.fileHash, 10, 8)
  }));
  if (!rows.length && chemicals[0]) {
    rows.push({ title: chemicals[0].chemicalName, meta: institutions[0]?.orgName || "待关联机构", hash: chemicals[0].chemicalId });
  }
  $("#regulator-flow").innerHTML = rows.length ? rows.map((item) => `
    <div class="lineage-item">
      <span></span>
      <div>
        <strong>${item.title}</strong>
        <small>${item.meta}</small>
        <small>${item.hash}</small>
      </div>
    </div>
  `).join("") : '<div class="empty">暂无证据谱系</div>';
}

async function loadSource(module = "lab") {
  const data = await api(`/api/source?module=${module}`);
  $("#source-box").textContent = data.source;
}

const FORM_FEEDBACK = {
  "institution-form": { action: "企业入驻", doneLabel: "已创建", target: "机构链上操作流水 / 监管端审计清单" },
  "qualification-form": { action: "资质文件", doneLabel: "已存证", target: "机构链上操作流水 / 监管端审计清单" },
  "permission-form": { action: "权限变更", doneLabel: "已写入", target: "机构链上操作流水 / 监管端审计清单" },
  "user-form": { action: "用户身份", doneLabel: "已确权", target: "身份链上操作流水 / 监管端审计清单" },
  "user-role-form": { action: "角色权限", doneLabel: "已变更", target: "身份链上操作流水 / 监管端审计清单" },
  "user-deactivate-form": { action: "用户身份", doneLabel: "已注销", target: "身份链上操作流水 / 监管端审计清单" },
  "chemical-form": { action: "危化品", doneLabel: "已登记", target: "台账链上操作流水 / 监管端审计清单" },
  "record-form": { action: "安全记录", doneLabel: "已追加", target: "台账链上操作流水 / 监管端审计清单" },
  "warehouse-record-form": { action: "仓管复核", doneLabel: "已追加", target: "仓管操作流水 / 台账链上操作流水" },
  "mobile-record-form": { action: "巡检记录", doneLabel: "已提交", target: "移动端时间线 / 监管端审计清单" },
  "mobile-submit-form": { action: "巡检上报", doneLabel: "已提交", target: "移动端时间线 / 监管端审计清单" },
  "evidence-form": { action: "文件哈希", doneLabel: "已存证", target: "存证链上操作流水 / 哈希校验" }
};

async function submitPayload(path, data, context = {}, button = null) {
  const originalText = button?.textContent;
  const action = context.action || "链上操作";
  if (button) {
    button.disabled = true;
    button.textContent = "正在提交...";
  }
  showActionFeedback({
    title: `${action}提交中`,
    detail: "正在调用 WeBASE-Front 写入合约，请稍等。",
    meta: "pending",
    status: "pending"
  });
  try {
    const receipt = await api(path, { method: "POST", body: JSON.stringify(data) });
    setReceipt(receipt, { ...context, subjectId: data.orgId || data.userId || data.chemicalId || data.evidenceId || data.relatedId });
    refreshAll({ waitForLive: false });
    return receipt;
  } catch (error) {
    showActionFeedback({
      title: `${action}提交失败`,
      detail: error.message,
      meta: "未写入链上",
      status: "error"
    });
    return null;
  } finally {
    if (button) {
      button.disabled = false;
      button.textContent = originalText;
    }
  }
}

async function submitForm(form, path, successMessage, transform = (data) => data, context = FORM_FEEDBACK[form.id] || {}) {
  const data = transform(formJson(form));
  return submitPayload(path, data, context, form.querySelector('button[type="submit"]'));
}

function findWarningRecord(chemicalId, index) {
  const chemical = state.overview?.chemicals?.data?.find((item) => item.chemicalId === chemicalId);
  const record = chemical?.records?.find((item) => String(item.index) === String(index));
  return chemical && record ? { chemical, record } : null;
}

function updateMobileSubmitStatus(receipt) {
  const title = $("#mobile-submit-status-title");
  const detail = $("#mobile-submit-status-detail");
  if (!title || !detail || !receipt) return;
  const tx = receipt.transactionHash || receipt.hash || receipt.audit?.receipt?.transactionHash || "--";
  title.textContent = receipt.statusOK ? "已提交上链" : "提交未确认";
  detail.textContent = receipt.statusOK
    ? `已写入 LabSafetyLedger，交易 ${shortHash(tx, 12, 10)}。`
    : (receipt.message || "WeBASE 已返回，但交易状态未确认。");
}

async function submitTaskCompletion(button) {
  const taskId = button.dataset.taskId || "";
  const receipt = await submitPayload("/api/records", {
    taskId,
    source: "mobile-task",
    chemicalId: button.dataset.chemicalId,
    action: button.dataset.action || "今日任务完成",
    operatorName: state.user?.name || "李同学",
    location: button.dataset.location,
    quantity: button.dataset.quantity || "已完成",
    note: `${button.dataset.note || "今日任务已完成"}${taskId ? ` 任务编号：${taskId}` : ""}`,
    warning: button.dataset.warning === "true"
  }, { action: "今日任务", doneLabel: "已完成", target: "移动端时间线 / 监管端审计清单" }, button);
  if (receipt?.statusOK) {
    button.textContent = "已完成";
    button.disabled = true;
    button.classList.add("done");
    button.closest(".task-lane")?.classList.add("done");
    updateMobileSubmitStatus(receipt);
  }
}

async function submitWarningReview(button) {
  const found = findWarningRecord(button.dataset.chemicalId, button.dataset.recordIndex);
  if (!found) {
    showActionFeedback({ title: "未找到异常记录", detail: "请先刷新链上数据后再审视。", status: "error" });
    return;
  }
  const { chemical, record } = found;
  await submitPayload("/api/records", {
    chemicalId: chemical.chemicalId,
    action: "异常复核",
    operatorName: state.user?.name || "陈老师",
    location: record.location,
    quantity: "复核通过",
    note: `已审视原异常：${record.note}；处理意见：整改复核通过`,
    warning: false
  }, { action: "异常复核", doneLabel: "已追加", target: "台账链上操作流水 / 监管端审计清单" }, button);
}

function exportRegulatorReport() {
  const overview = state.overview;
  if (!overview) {
    toast("暂无可导出的监管数据");
    return;
  }
  const chemicals = overview.chemicals.data || [];
  const institutions = overview.institutions.data || [];
  const users = overview.users.data || [];
  const evidence = overview.evidence.data || [];
  const audit = overview.audit?.data || [];
  const warnings = collectOpenWarnings(chemicals, audit);
  const contracts = Object.values(overview.health.contracts || {});
  const insights = buildInsights({ chemicals, institutions, users, evidence, warnings, contracts });
  const report = [
    "高校实验室危化品链上监管报告",
    `生成时间：${new Date().toLocaleString("zh-CN", { hour12: false })}`,
    `群组：${overview.health.groupId}`,
    `区块高度：${overview.health.blockNumber}`,
    `启用合约：${insights.activeContracts}`,
    `风险指数：${insights.riskScore}（${insights.riskLabel}）`,
    `待办审批：${insights.pendingApprovals}`,
    "",
    "一、机构准入",
    ...institutions.map((item) => `- ${item.orgId} ${item.orgName} ${item.status}`),
    "",
    "二、用户身份",
    ...users.map((item) => `- ${item.userId} ${item.userName} ${item.role} ${item.status}`),
    "",
    "三、文件存证",
    ...evidence.map((item) => `- ${item.evidenceId} ${item.fileName} ${shortHash(item.fileHash, 16, 12)}`),
    "",
    "四、异常记录",
    ...(warnings.length ? warnings.map((item) => `- ${item.action} ${item.location} ${formatTime(item.timestamp)} ${item.note}`) : ["- 暂无异常记录"])
  ].join("\n");
  const blob = new Blob([report], { type: "text/plain;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = `危化品链上监管报告-${Date.now()}.txt`;
  link.click();
  URL.revokeObjectURL(url);
  toast("监管报告已生成");
}

function bindForms() {
  const openLoginPanel = () => document.body.classList.add("login-open");
  const closeLoginPanel = () => {
    $("#login-error").textContent = "";
    document.body.classList.remove("login-open");
  };
  $("#login-open-btn")?.addEventListener("click", openLoginPanel);
  $("#login-hero-btn")?.addEventListener("click", openLoginPanel);
  $("#login-close-btn")?.addEventListener("click", closeLoginPanel);
  document.addEventListener("keydown", (event) => {
    if (event.key === "Escape") closeLoginPanel();
  });

  $("#login-form").addEventListener("submit", (event) => {
    event.preventDefault();
    const data = formJson(event.currentTarget);
    const account = ACCOUNTS[data.username];
    if (!account || account.password !== data.password) {
      openLoginPanel();
      $("#login-error").textContent = "账号或密码不正确";
      return;
    }
    const portal = portalFromRole(data.role);
    if (account.view !== portal.key) {
      openLoginPanel();
      $("#login-error").textContent = `当前是${portal.title}入口，请使用 ${portal.accountHint} 账号登录`;
      return;
    }
    login({ username: data.username, ...account, view: portal.key, portal });
  });
  $("#logout-btn").addEventListener("click", logout);
  $("#export-report-btn").addEventListener("click", exportRegulatorReport);
  $("#refresh-btn").addEventListener("click", async (event) => {
    const button = event.currentTarget;
    const originalText = button.textContent;
    button.disabled = true;
    button.textContent = "刷新中...";
    try {
      await refreshAll({ waitForLive: true, currentOnly: true });
      toast("链上数据已刷新");
    } finally {
      button.disabled = false;
      button.textContent = originalText;
    }
  });
  $$(".nav-item").forEach((btn) => btn.addEventListener("click", () => {
    if (btn.disabled || btn.hidden) return;
    if (btn.dataset.section) {
      if (btn.dataset.portalOnly === "mobile") {
        switchMobileSection(btn.dataset.section);
      } else if (btn.dataset.portalOnly === "regulator") {
        switchRegulatorSection(btn.dataset.section);
      } else {
        switchPcSection(btn.dataset.section);
      }
      return;
    }
    switchView(btn.dataset.view);
  }));
  $("#role-select").addEventListener("change", (event) => configurePortal(portalFromRole(event.target.value)));
  $("#source-module").addEventListener("change", (event) => loadSource(event.target.value));
  $("#mobile-checklist").addEventListener("change", renderMobileChecklist);
  document.addEventListener("click", async (event) => {
    const reviewButton = event.target.closest("[data-review-warning]");
    if (reviewButton && !reviewButton.disabled) {
      await submitWarningReview(reviewButton);
      return;
    }
    const taskButton = event.target.closest("[data-complete-task]");
    if (taskButton && !taskButton.disabled) {
      await submitTaskCompletion(taskButton);
      return;
    }
    const timelinePageButton = event.target.closest("[data-mobile-timeline-page]");
    if (timelinePageButton && !timelinePageButton.disabled) {
      state.mobileTimelinePage += timelinePageButton.dataset.mobileTimelinePage === "next" ? 1 : -1;
      renderMobileTimeline(
        state.overview?.chemicals?.data || [],
        state.overview?.audit?.data || [],
        state.overview?.submissions?.data || []
      );
      return;
    }
    const approvalButton = event.target.closest(".approval-action");
    if (approvalButton) {
      approvalButton.textContent = "已处理";
      approvalButton.classList.add("done");
      showActionFeedback({ title: "审批状态已处理", detail: "这是 PC 管理端的本地演示状态，未写入链上。需要追责时请追加安全记录或文件存证。", meta: "本地状态", status: "info" });
      return;
    }
    if (event.target.closest("#incident-ticket-btn")) {
      setReceipt({
        statusOK: true,
        transactionHash: `local-${cryptoRandom().slice(0, 20)}`,
        blockNumber: state.overview?.health?.blockNumber || "--",
        gasUsed: "--",
        message: "已生成本地应急处置单，等待上链存证"
      }, { action: "应急处置单", doneLabel: "已生成", target: "文件存证页面补充回执哈希" });
    }
  });

  $("#institution-form").addEventListener("submit", (event) => {
    event.preventDefault();
    submitForm(event.currentTarget, "/api/institutions", "企业入驻交易已提交");
  });
  $("#qualification-form").addEventListener("submit", (event) => {
    event.preventDefault();
    submitForm(event.currentTarget, "/api/institutions/qualification", "资质哈希已上链");
  });
  $("#permission-form").addEventListener("submit", (event) => {
    event.preventDefault();
    submitForm(event.currentTarget, "/api/institutions/permission", "权限状态已变更");
  });
  $("#user-form").addEventListener("submit", (event) => {
    event.preventDefault();
    submitForm(event.currentTarget, "/api/users", "用户身份已确权");
  });
  $("#user-role-form")?.addEventListener("submit", (event) => {
    event.preventDefault();
    submitForm(event.currentTarget, "/api/users/role", "角色权限已变更");
  });
  $("#user-deactivate-form")?.addEventListener("submit", (event) => {
    event.preventDefault();
    submitForm(event.currentTarget, "/api/users/deactivate", "用户身份已注销");
  });
  $("#chemical-form").addEventListener("submit", (event) => {
    event.preventDefault();
    submitForm(event.currentTarget, "/api/chemicals", "危化品登记已上链");
  });
  $("#record-form").addEventListener("submit", (event) => {
    event.preventDefault();
    submitForm(event.currentTarget, "/api/records", "安全记录已上链");
  });
  $("#mobile-record-form").addEventListener("submit", (event) => {
    event.preventDefault();
    submitForm(event.currentTarget, "/api/records", "移动端巡检记录已提交", (data) => ({ ...data, source: "mobile-overview" }))
      .then(updateMobileSubmitStatus);
  });
  $("#mobile-submit-form").addEventListener("submit", (event) => {
    event.preventDefault();
    submitForm(event.currentTarget, "/api/records", "巡检上报已提交", (data) => ({ ...data, source: "mobile-submit" }))
      .then(updateMobileSubmitStatus);
  });
  $("#warehouse-record-form")?.addEventListener("submit", (event) => {
    event.preventDefault();
    submitForm(event.currentTarget, "/api/records", "仓管复核记录已上链");
  });
  $("#evidence-form").addEventListener("submit", (event) => {
    event.preventDefault();
    submitForm(event.currentTarget, "/api/evidence", "文件哈希已存证");
  });
  $("#verify-form").addEventListener("submit", async (event) => {
    event.preventDefault();
    await verifyEvidenceHash(event.currentTarget, "#verify-result", "监管端校验");
  });
  $("#evidence-verify-form")?.addEventListener("submit", async (event) => {
    event.preventDefault();
    await verifyEvidenceHash(event.currentTarget, "#evidence-verify-result", "PC 存证校验");
  });
  $("#evidence-query")?.addEventListener("input", () => {
    const evidence = state.overview?.evidence?.data || [];
    renderEvidence(evidence, state.overview?.evidence?.error);
  });
}

function fillDefaults() {
  $("#institution-form").orgId.value = nextId("ORG");
  $("#user-form").userId.value = nextId("U");
  $("#chemical-form").chemicalId.value = nextId("CHEM");
  $("#evidence-form").evidenceId.value = nextId("EVI");
  $("#qualification-form").qualificationHash.value = `0x${cryptoRandom()}`;
}

function cryptoRandom() {
  const bytes = new Uint8Array(32);
  crypto.getRandomValues(bytes);
  return Array.from(bytes).map((item) => item.toString(16).padStart(2, "0")).join("");
}

function switchPcSection(section) {
  section = normalizePcSection(section);
  state.pcSection = section;
  $$("[data-pc-section]").forEach((el) => {
    const active = el.dataset.pcSection === section;
    el.hidden = !active;
    el.classList.toggle("active", active);
  });
  $$(".nav-item[data-portal-only=\"pc\"][data-section]").forEach((btn) => {
    const visible = pcSectionsForRole().includes(btn.dataset.section);
    btn.hidden = !visible;
    btn.disabled = !visible;
    btn.classList.toggle("active", visible && btn.dataset.section === section);
  });
  const labels = { overview: "总览工作台", institution: "机构准入", user: "用户身份", warehouse: "仓管复核", chemical: "危化品台账", evidence: "文件存证", intelligence: "智能研判", source: "合约源码" };
  if (state.view === "pc") {
    $("#view-title").textContent = currentRoleKey() === "warehouse" ? "仓管工作台" : (labels[section] || "PC 管理端");
  }
}

function switchMobileSection(section) {
  state.mobileSection = section;
  $("[data-mobile-section=\"mobile-overview\"]")?.classList.toggle("active", section === "mobile-overview");
  $$("[data-mobile-section]").forEach((el) => {
    const active = el.dataset.mobileSection === section;
    el.hidden = !active;
    el.classList.toggle("active", active);
  });
  $$(".nav-item[data-portal-only=\"mobile\"][data-section]").forEach((btn) => btn.classList.toggle("active", btn.dataset.section === section));
  const labels = {
    "mobile-overview": "现场看板",
    "mobile-tasks": "今日任务",
    "mobile-scan": "扫码核验",
    "mobile-submit": "巡检上报",
    "mobile-offline": "离线回执"
  };
  if (state.view === "mobile") $("#view-title").textContent = labels[section] || "巡检移动端";
}

function switchRegulatorSection(section) {
  state.regulatorSection = section;
  $$("[data-regulator-section]").forEach((el) => {
    const active = el.dataset.regulatorSection === section;
    el.hidden = !active;
    el.classList.toggle("active", active);
  });
  $$(".nav-item[data-portal-only=\"regulator\"][data-section]").forEach((btn) => btn.classList.toggle("active", btn.dataset.section === section));
  const labels = {
    "reg-overview": "监管总览",
    "reg-audit": "审计清单",
    "reg-verify": "哈希校验",
    "reg-risk": "风险热力图",
    "reg-lineage": "证据谱系",
    "reg-report": "报告目录"
  };
  if (state.view === "regulator") $("#view-title").textContent = labels[section] || "监管端";
}

async function init() {
  const portal = configurePortal(portalFromUrl());
  bindForms();
  initLoginParticles();
  fillDefaults();
  await loadSource("lab");
  const cached = sessionStorage.getItem("labSafetyUser");
  if (cached) {
    const user = JSON.parse(cached);
    if (user.view === portal.key) {
      login({ ...user, portal });
    } else {
      sessionStorage.removeItem("labSafetyUser");
    }
  }
}

init().catch((error) => {
  toast(error.message);
});
