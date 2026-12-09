/* ============================================================
   SOC Assistant — Dashboard JavaScript
   ============================================================ */

const API = "/api";

// ── Global state ─────────────────────────────────────────────
let allThreats  = [];
let allLogs     = [];
let charts      = {};
let threatMap   = null;
let mapMarkers  = [];

// ── Sample log descriptions ───────────────────────────────────
const SAMPLE_META = {
  "auth.log":           { icon: "🔐", desc: "SSH/Auth log with brute force & privilege escalation" },
  "apache_access.log":  { icon: "🌐", desc: "Web access log with SQLi, XSS, path traversal" },
  "firewall.log":       { icon: "🛡️",  desc: "Firewall/iptables log with suspicious port blocks" },
};

// ── On load ───────────────────────────────────────────────────
document.addEventListener("DOMContentLoaded", () => {
  isAnalyzing = false;   // always reset on fresh page load
  checkAuth();
  initMap();
  loadDashboard();
  loadSamples();
  setupDragDrop();
  setStatus("online", "Ready");
});

// ── Threat Map ────────────────────────────────────────────────
function initMap() {
  threatMap = L.map('threat-map').setView([20, 0], 2);
  
  // Using Esri Dark Gray Base (100% Free, No API Key Required)
  L.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/Canvas/World_Dark_Gray_Base/MapServer/tile/{z}/{y}/{x}', {
    attribution: 'Tiles &copy; Esri &mdash; Esri, DeLorme, NAVTEQ',
    maxZoom: 16
  }).addTo(threatMap);
}

function updateMap() {
  // Clear existing markers
  mapMarkers.forEach(m => threatMap.removeLayer(m));
  mapMarkers = [];

  allThreats.forEach(t => {
    if (!t.latitude || !t.longitude) return;

    const color = t.severity === 'Critical' ? '#ff3b6b' :
                  t.severity === 'High'     ? '#ff8c38' :
                  t.severity === 'Medium'   ? '#ffd234' : '#3bff9a';

    // Custom pulsing HTML icon
    const pulseIcon = L.divIcon({
      className: '',
      html: `
        <div style="position:relative; width:20px; height:20px;">
          <!-- Outer pulsing ring -->
          <div style="
            position:absolute; top:0; left:0;
            width:20px; height:20px;
            border-radius:50%;
            background:${color}33;
            border: 2px solid ${color};
            animation: socPulse 1.8s ease-out infinite;
          "></div>
          <!-- Inner solid dot -->
          <div style="
            position:absolute; top:6px; left:6px;
            width:8px; height:8px;
            border-radius:50%;
            background:${color};
            box-shadow: 0 0 8px ${color}, 0 0 16px ${color}99;
          "></div>
        </div>
      `,
      iconSize: [20, 20],
      iconAnchor: [10, 10],
    });

    const marker = L.marker([t.latitude, t.longitude], { icon: pulseIcon }).addTo(threatMap);

    marker.bindPopup(`
      <div style="font-family: Inter, sans-serif; font-size: 13px; min-width: 180px; color: #1a1a2e; background: #fff; border-radius: 8px;">
        <div style="font-weight: 700; font-size: 14px; color: ${color}; margin-bottom: 6px;">
          ⚠ ${t.severity} Threat
        </div>
        <div><b>IP:</b> ${t.source_ip}</div>
        <div><b>Type:</b> ${t.threat_type.replace(/_/g,' ')}</div>
        <div><b>Location:</b> ${t.city ? t.city + ', ' : ''}${t.country || 'Unknown'}</div>
        <div style="margin-top:6px; font-size:11px; color:#888;">Click to view details in Threats tab</div>
      </div>
    `);

    mapMarkers.push(marker);
  });
}

// ── Tab switching ─────────────────────────────────────────────
function switchTab(tab) {
  document.querySelectorAll(".tab-content").forEach(el => el.classList.remove("active"));
  document.querySelectorAll(".nav-item").forEach(el => el.classList.remove("active"));

  document.getElementById(`tab-${tab}`).classList.add("active");
  document.getElementById(`nav-${tab}`).classList.add("active");

  const titles = {
    dashboard: ["Security Dashboard",      "Overview of detected threats"],
    threats:   ["Threat Intelligence",     "All detected threats"],
    logs:      ["Log Events",              "Parsed log entries"],
    analyze:   ["Analyze Log File",        "Upload or select a sample log"],
  };

  document.getElementById("page-title").textContent    = titles[tab][0];
  document.getElementById("page-subtitle").textContent = titles[tab][1];

  if (tab === "dashboard" && threatMap) {
    setTimeout(() => {
      threatMap.invalidateSize();
      updateMap();
    }, 100);
  }
  if (tab === "threats") renderThreatsTable();
  if (tab === "logs")    renderLogsTable();
}

document.querySelectorAll(".nav-item").forEach(el => {
  el.addEventListener("click", e => {
    e.preventDefault();
    switchTab(el.dataset.tab);
  });
});

// ── Status indicator ──────────────────────────────────────────
function setStatus(state, text) {
  const dot  = document.getElementById("status-dot");
  const span = document.getElementById("status-text");
  dot.className = `status-dot ${state}`;
  span.textContent = text;
}

// ── Load dashboard data ───────────────────────────────────────
async function loadDashboard() {
  try {
    const [statsRes, threatsRes, logsRes] = await Promise.all([
      fetch(`${API}/stats`),
      fetch(`${API}/threats`),
      fetch(`${API}/logs`),
    ]);

    const stats  = await statsRes.json();
    allThreats   = await threatsRes.json();
    allLogs      = await logsRes.json();

    updateStatCards(stats.severity_counts);
    updateCharts(stats.severity_counts, stats.top_ips);
    updateMap();
    renderRecentThreats();

  } catch (err) {
    console.error("Dashboard load error:", err);
  }
}

// ── Stat cards ────────────────────────────────────────────────
function updateStatCards(counts) {
  animateNumber("stat-critical", counts["Critical"] || 0);
  animateNumber("stat-high",     counts["High"]     || 0);
  animateNumber("stat-medium",   counts["Medium"]   || 0);
  animateNumber("stat-low",      counts["Low"]      || 0);
}

function animateNumber(id, target) {
  const el   = document.getElementById(id);
  const start = parseInt(el.textContent) || 0;
  const duration = 600;
  const startTime = performance.now();

  const step = (now) => {
    const elapsed  = now - startTime;
    const progress = Math.min(elapsed / duration, 1);
    const ease     = 1 - Math.pow(1 - progress, 3);
    el.textContent = Math.round(start + (target - start) * ease);
    if (progress < 1) requestAnimationFrame(step);
  };
  requestAnimationFrame(step);
}

// ── Charts ────────────────────────────────────────────────────
function updateCharts(severityCounts, topIps) {
  // Severity donut chart
  const sevCtx = document.getElementById("severityChart").getContext("2d");
  if (charts.severity) charts.severity.destroy();

  const sevLabels = ["Critical", "High", "Medium", "Low"];
  const sevColors = ["#ff3b6b", "#ff8c38", "#ffd234", "#3bff9a"];
  const sevData   = sevLabels.map(s => severityCounts[s] || 0);
  const hasData   = sevData.some(v => v > 0);

  charts.severity = new Chart(sevCtx, {
    type: "doughnut",
    data: {
      labels: sevLabels,
      datasets: [{
        data: hasData ? sevData : [1],
        backgroundColor: hasData ? sevColors.map(c => c + "cc") : ["#1e2d4a"],
        borderColor:     hasData ? sevColors : ["#253555"],
        borderWidth: 2,
        hoverOffset: 6,
      }],
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      cutout: "65%",
      plugins: {
        legend: {
          position: "right",
          labels: { color: "#7a91b8", font: { size: 12, family: "Inter" }, padding: 14, boxWidth: 12 }
        },
        tooltip: {
          backgroundColor: "#131929",
          borderColor: "#1e2d4a",
          borderWidth: 1,
          titleColor: "#e8edf8",
          bodyColor: "#7a91b8",
        }
      },
    }
  });

  // Top IPs bar chart
  const ipCtx = document.getElementById("ipChart").getContext("2d");
  if (charts.ip) charts.ip.destroy();

  const ipLabels = (topIps || []).map(e => e.source_ip || "Unknown");
  const ipData   = (topIps || []).map(e => e.total);

  charts.ip = new Chart(ipCtx, {
    type: "bar",
    data: {
      labels: ipLabels.length ? ipLabels : ["No data"],
      datasets: [{
        label: "Threat Events",
        data: ipData.length ? ipData : [0],
        backgroundColor: "rgba(59,127,255,0.5)",
        borderColor: "#3b7fff",
        borderWidth: 1.5,
        borderRadius: 6,
        borderSkipped: false,
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      indexAxis: "y",
      plugins: {
        legend: { display: false },
        tooltip: {
          backgroundColor: "#131929",
          borderColor: "#1e2d4a",
          borderWidth: 1,
          titleColor: "#e8edf8",
          bodyColor: "#7a91b8",
        }
      },
      scales: {
        x: {
          grid: { color: "rgba(30,45,74,0.6)" },
          ticks: { color: "#7a91b8", font: { size: 11 } },
        },
        y: {
          grid: { display: false },
          ticks: { color: "#7a91b8", font: { size: 11, family: "JetBrains Mono" } },
        }
      }
    }
  });
}

// ── Recent Threats Table (Dashboard) ──────────────────────────
function renderRecentThreats() {
  const tbody = document.getElementById("recent-threats-body");
  const recent = allThreats.slice(0, 8);

  if (!recent.length) {
    tbody.innerHTML = `<tr><td colspan="5" class="empty-row">No data — analyze a log file first.</td></tr>`;
    return;
  }

  tbody.innerHTML = recent.map(t => `
    <tr>
      <td>${severityBadge(t.severity)}</td>
      <td><span class="tag">${t.threat_type}</span></td>
      <td><span class="ip-mono">${t.source_ip || "—"}</span></td>
      <td>${t.event_count}</td>
      <td>${t.first_seen || "—"}</td>
    </tr>
  `).join("");
}

// ── Threats Table ─────────────────────────────────────────────
function renderThreatsTable() {
  const sevFilter  = document.getElementById("sev-filter").value;
  const searchTerm = document.getElementById("threat-search").value.toLowerCase();

  let filtered = allThreats.filter(t => {
    const matchSev  = !sevFilter || t.severity === sevFilter;
    const matchText = !searchTerm || t.threat_type.toLowerCase().includes(searchTerm) ||
                      (t.source_ip || "").includes(searchTerm) ||
                      (t.username  || "").toLowerCase().includes(searchTerm);
    return matchSev && matchText;
  });

  const tbody = document.getElementById("threats-body");

  if (!filtered.length) {
    tbody.innerHTML = `<tr><td colspan="7" class="empty-row">No threats match the current filter.</td></tr>`;
    return;
  }

  tbody.innerHTML = filtered.map(t => `
    <tr>
      <td>${severityBadge(t.severity)}</td>
      <td><span class="tag">${t.threat_type}</span></td>
      <td><span class="ip-mono">${t.source_ip || "—"}</span></td>
      <td>${t.username || "—"}</td>
      <td>${t.event_count}</td>
      <td title="${escHtml(t.description)}" style="max-width:200px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">
        ${escHtml(t.description.substring(0, 60))}${t.description.length > 60 ? "…" : ""}
      </td>
      <td>
        <button class="btn btn-sm btn-outline" onclick='showThreatDetail(${JSON.stringify(t).replace(/'/g, "&#39;")})'>
          🔍 Details
        </button>
      </td>
    </tr>
  `).join("");
}

// ── Auto Refresh Timer for Realtime Monitoring ───────────────
setInterval(() => {
  if (isAnalyzing) return; // don't fire while analysis is running
  const activeTab = document.querySelector(".tab-content.active");
  if (activeTab && (activeTab.id === "tab-dashboard" || activeTab.id === "tab-logs")) {
    loadDashboard();
  }
}, 5000);

// ── Logs Table ────────────────────────────────────────────────
function renderLogsTable() {
  const typeFilter = document.getElementById("log-type-filter").value;
  const search     = document.getElementById("log-search").value.toLowerCase();

  let filtered = allLogs.filter(l => {
    const matchType = !typeFilter || l.log_type === typeFilter;
    const matchText = !search    || (l.source_ip || "").includes(search) ||
                      (l.event_type || "").toLowerCase().includes(search) ||
                      (l.username || "").toLowerCase().includes(search);
    return matchType && matchText;
  });

  const tbody = document.getElementById("logs-body");

  if (!filtered.length) {
    tbody.innerHTML = `<tr><td colspan="6" class="empty-row">No log events match the filter.</td></tr>`;
    return;
  }

  tbody.innerHTML = filtered.slice(0, 200).map(l => `
    <tr>
      <td style="font-family:JetBrains Mono,monospace;font-size:0.78rem;color:var(--accent-cyan);">
        ${l.timestamp || "—"}
      </td>
      <td><span class="tag">${l.log_type}</span></td>
      <td><span class="ip-mono">${l.source_ip || "—"}</span></td>
      <td>${l.username || "—"}</td>
      <td><span class="tag">${l.event_type}</span></td>
      <td title="${escHtml(l.raw_line)}" style="font-family:JetBrains Mono,monospace;font-size:0.75rem;max-width:320px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">
        ${escHtml((l.raw_line || "").substring(0, 80))}
      </td>
    </tr>
  `).join("");
}

// ── Threat Detail Modal ───────────────────────────────────────
function showThreatDetail(t) {
  const modal = document.getElementById("modal-overlay");
  document.getElementById("modal-title").textContent = t.threat_type.replace(/_/g, " ");

  document.getElementById("modal-body").innerHTML = `
    <div class="detail-row">
      <span class="detail-label">Severity</span>
      <span class="detail-value">${severityBadge(t.severity)}</span>
    </div>
    ${t.source_ip ? `<div class="detail-row">
      <span class="detail-label">Source IP</span>
      <span class="detail-value ip-mono">${t.source_ip}</span>
    </div>` : ""}
    ${t.username ? `<div class="detail-row">
      <span class="detail-label">Username</span>
      <span class="detail-value">${t.username}</span>
    </div>` : ""}
    <div class="detail-row">
      <span class="detail-label">Events</span>
      <span class="detail-value">${t.event_count}</span>
    </div>
    ${t.first_seen ? `<div class="detail-row">
      <span class="detail-label">First Seen</span>
      <span class="detail-value">${t.first_seen}</span>
    </div>` : ""}
    ${t.last_seen ? `<div class="detail-row">
      <span class="detail-label">Last Seen</span>
      <span class="detail-value">${t.last_seen}</span>
    </div>` : ""}
    <div class="detail-row">
      <span class="detail-label">Description</span>
      <span class="detail-value">${escHtml(t.description)}</span>
    </div>
    ${t.ai_explanation ? `
    <div class="ai-box">
      <div class="ai-label">🤖 AI Analysis</div>
      ${escHtml(t.ai_explanation)}
    </div>` : ""}
  `;

  modal.classList.add("open");
}

function closeModal() {
  document.getElementById("modal-overlay").classList.remove("open");
}

// ── File Upload ───────────────────────────────────────────────
let selectedFile = null;

function handleFileSelect(input) {
  selectedFile = input.files[0] || null;
  const display = document.getElementById("selected-file");
  const btn     = document.getElementById("btn-upload");
  if (selectedFile) {
    display.textContent = `📎 ${selectedFile.name} (${formatBytes(selectedFile.size)})`;
    btn.disabled = false;
  } else {
    display.textContent = "";
    btn.disabled = true;
  }
}

async function uploadFile() {
  if (!selectedFile) return;

  const formData = new FormData();
  formData.append("file", selectedFile);
  await runAnalysis(() =>
    fetch(`${API}/analyze`, { method: "POST", body: formData })
  , selectedFile.name);
}

// ── Live Online URL Fetch ────────────────────────────────────
// These demo URLs point to real online attack logs containing SQLi, XSS, and SSH Brute Force attacks!
const DEMO_URLS = {
  auth:   "https://raw.githubusercontent.com/log2timeline/plaso/main/test_data/auth.log",
  apache: "https://raw.githubusercontent.com/Elastic/examples/master/Common%20Data%20Formats/apache_logs/apache_logs",
};

function setDemoUrl(type) {
  const input = document.getElementById("url-input");
  const origin = window.location.origin;

  if (type === "auth")     input.value = `${origin}/api/live_log/auth.log`;
  if (type === "apache")   input.value = `${origin}/api/live_log/apache_access.log`;
  if (type === "firewall") input.value = `${origin}/api/live_log/firewall.log`;

  analyzeUrl();
}

async function analyzeUrl() {
  const urlInput = document.getElementById("url-input");
  const url = urlInput.value.trim();

  if (!url) {
    alert("Please enter or select a valid log file URL.");
    return;
  }

  const shortName = url.split("/").pop() || url;
  await runAnalysis(() =>
    fetch(`${API}/analyze`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ url }),
    })
  , shortName);
}

// ── Sample Logs ───────────────────────────────────────────────
async function loadSamples() {
  try {
    const res   = await fetch(`${API}/samples`);
    const files = await res.json();
    const list  = document.getElementById("sample-list");

    if (!files.length) {
      list.innerHTML = `<div class="loading-text">No sample files found.</div>`;
      return;
    }

    list.innerHTML = files.map(f => {
      const meta = SAMPLE_META[f] || { icon: "📄", desc: "Log file" };
      return `
        <button class="sample-btn" onclick="analyzeSample('${f}')">
          <span class="sample-btn-icon">${meta.icon}</span>
          <span class="sample-btn-info">
            <div class="sample-btn-name">${f}</div>
            <div class="sample-btn-desc">${meta.desc}</div>
          </span>
          <span>→</span>
        </button>
      `;
    }).join("");
  } catch {
    document.getElementById("sample-list").innerHTML = `<div class="loading-text">Could not load samples.</div>`;
  }
}

async function analyzeSample(name) {
  await runAnalysis(() =>
    fetch(`${API}/analyze`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ sample: name }),
    })
  , name);
}

// ── Helper to show results / errors ───────────────────────────
function showResult(msg, isSuccess = true) {
  const resultCard = document.getElementById("result-card");
  const info = document.getElementById("result-info");
  if (resultCard && info) {
    info.innerHTML = msg;
    resultCard.style.display = "flex";
  }
}

// ── Core analysis runner ──────────────────────────────────────
let isAnalyzing = false;

async function runAnalysis(fetchFn, filename) {
  if (isAnalyzing) return; // prevent double-clicks
  isAnalyzing = true;

  const progressArea = document.getElementById("progress-area");
  const resultCard   = document.getElementById("result-card");
  const progressText = document.getElementById("progress-text");

  progressArea.style.display = "block";
  resultCard.style.display   = "none";
  progressText.textContent   = `Parsing ${filename}...`;
  setStatus("busy", "Analyzing...");

  // Safeguard: auto-timeout after 12 seconds so UI never hangs
  const timeoutTimer = setTimeout(() => {
    if (isAnalyzing) {
      progressArea.style.display = "none";
      showResult(`⚠️ Analysis is processing in the background. Check Dashboard to see updated events!`, false);
      setStatus("online", "Ready");
      isAnalyzing = false;
      loadDashboard();
    }
  }, 12000);

  try {
    const res  = await fetchFn();
    clearTimeout(timeoutTimer);
    const data = await res.json();

    progressArea.style.display = "none";

    if (!res.ok) {
      showResult(`❌ Error: ${data.error || "Failed to analyze"}`, false);
      setStatus("error", "Failed");
      isAnalyzing = false;
      return;
    }

    const info = document.getElementById("result-info");
    info.innerHTML = `
      <strong>✅ Analysis complete!</strong><br/>
      File: <strong>${data.filename}</strong> &nbsp;|&nbsp;
      Format: <strong>${data.log_format}</strong><br/>
      Events parsed: <strong>${data.events_parsed}</strong> &nbsp;|&nbsp;
      <span style="color:${data.threats_found > 0 ? 'var(--critical)' : 'var(--low)'}">
        Threats detected: <strong>${data.threats_found}</strong>
      </span>
    `;
    resultCard.style.display = "flex";
    setStatus("online", "Analysis complete");

    // Refresh dashboard and switch to it so map pins are visible immediately
    await loadDashboard();
    switchTab("dashboard");

  } catch (err) {
    clearTimeout(timeoutTimer);
    progressArea.style.display = "none";
    showResult(`❌ Connection error: ${err.message}. Please try again.`, false);
    setStatus("error", "Server error");
  } finally {
    isAnalyzing = false;
  }
}

// ── Auth Check & Logout ───────────────────────────────────────
async function checkAuth() {
  try {
    const res = await fetch(`${API}/auth/check`, { credentials: "same-origin" });
    if (!res.ok) {
      window.location.href = "/login";
      return;
    }
    const data = await res.json();
    if (data.username) {
      const uEl = document.getElementById("user-name-display");
      if (uEl) uEl.textContent = data.username;
    }
  } catch (err) {
    console.error("Auth check failed:", err);
  }
}

async function logout() {
  if (!confirm("Are you sure you want to logout?")) return;
  try {
    await fetch(`${API}/auth/logout`, { method: "POST", credentials: "same-origin" });
  } catch (err) {
    console.error("Logout request error:", err);
  }
  window.location.href = "/login";
}

// ── Clear History ─────────────────────────────────────────────
async function clearHistory() {
  if (!confirm("Are you sure you want to clear all accumulated log events and threats from history?")) return;
  try {
    const res = await fetch(`${API}/clear`, { method: "POST" });
    const data = await res.json();
    alert(data.message || "History cleared.");
    loadDashboard();
  } catch (err) {
    alert("Failed to clear history: " + err.message);
  }
}

// ── Download Report ───────────────────────────────────────────
async function downloadReport() {
  try {
    const res = await fetch(`${API}/report`);
    if (!res.ok) {
      const d = await res.json();
      alert(d.error || "Could not generate report.");
      return;
    }
    const blob = await res.blob();
    const url  = URL.createObjectURL(blob);
    const a    = document.createElement("a");
    a.href = url; a.download = "soc_incident_report.txt";
    a.click(); URL.revokeObjectURL(url);
  } catch (err) {
    alert("Failed to download report: " + err.message);
  }
}

// ── Drag & Drop ───────────────────────────────────────────────
function setupDragDrop() {
  const zone = document.getElementById("upload-zone");
  if (!zone) return;

  zone.addEventListener("dragover", e => { e.preventDefault(); zone.classList.add("drag-over"); });
  zone.addEventListener("dragleave", () => zone.classList.remove("drag-over"));
  zone.addEventListener("drop", e => {
    e.preventDefault();
    zone.classList.remove("drag-over");
    const file = e.dataTransfer.files[0];
    if (file) {
      selectedFile = file;
      document.getElementById("selected-file").textContent = `📎 ${file.name}`;
      document.getElementById("btn-upload").disabled = false;
    }
  });
}

// ── Utility helpers ───────────────────────────────────────────
function severityBadge(sev) {
  const map = {
    Critical: "badge-critical",
    High:     "badge-high",
    Medium:   "badge-medium",
    Low:      "badge-low",
  };
  const emoji = { Critical: "🔴", High: "🟠", Medium: "🟡", Low: "🟢" };
  return `<span class="badge ${map[sev] || ''}">${emoji[sev] || ''} ${sev}</span>`;
}

function escHtml(str) {
  if (!str) return "";
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function formatBytes(bytes) {
  if (bytes < 1024) return bytes + " B";
  if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + " KB";
  return (bytes / 1024 / 1024).toFixed(1) + " MB";
}
