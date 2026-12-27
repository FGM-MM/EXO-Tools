/**
 * EXO Tools – Frontend JavaScript
 * Handles the People Picker, permission search, filtering, and CSV export.
 */

"use strict";

// ---------------------------------------------------------------------------
// State
// ---------------------------------------------------------------------------
let selectedUser   = null;   // { id, displayName, upn }
let checkedUser    = null;   // the user the displayed results belong to
let allPermissions = [];     // raw results from the API
let allWarnings    = [];     // lookups that failed, i.e. why the results are incomplete
let currentCheck   = 0;      // number of the latest check; older ones are discarded
let runningJobId   = null;   // server job of the latest check while it runs
let activeType     = "all";  // current permission-type filter
let activeText     = "";     // current text filter

// ---------------------------------------------------------------------------
// DOM ready
// ---------------------------------------------------------------------------
document.addEventListener("DOMContentLoaded", () => {
  initPeoplePicker();
  initPermissionCheck();
  initFilters();
  initExport();
});

// ---------------------------------------------------------------------------
// People Picker
// ---------------------------------------------------------------------------
function initPeoplePicker() {
  const input    = document.getElementById("userSearch");
  const dropdown = document.getElementById("searchDropdown");
  const spinner  = document.getElementById("searchSpinner");

  let debounceTimer = null;

  input.addEventListener("input", () => {
    const q = input.value.trim();
    clearTimeout(debounceTimer);

    if (q.length < 2) {
      hideDropdown();
      return;
    }

    debounceTimer = setTimeout(async () => {
      spinner.classList.remove("d-none");
      try {
        const res  = await fetch(`/api/search-users?q=${encodeURIComponent(q)}`);
        const data = await res.json();
        if (!res.ok) {
          // Do not report a failed search as "no users found".
          renderDropdownMessage(data.error || "User search failed. Please try again.");
          return;
        }
        renderDropdown(data.users || []);
      } catch {
        renderDropdownMessage("User search failed. Please try again.");
      } finally {
        spinner.classList.add("d-none");
      }
    }, 300);
  });

  // Keyboard navigation inside dropdown
  input.addEventListener("keydown", (e) => {
    const items = [...dropdown.querySelectorAll(".ac-item")];
    const idx   = items.indexOf(document.activeElement);

    if (e.key === "ArrowDown") {
      e.preventDefault();
      (items[idx + 1] || items[0])?.focus();
    } else if (e.key === "ArrowUp") {
      e.preventDefault();
      (items[idx - 1] || items[items.length - 1])?.focus();
    } else if (e.key === "Escape") {
      hideDropdown();
      input.focus();
    }
  });

  // Close on outside click
  document.addEventListener("click", (e) => {
    if (!input.contains(e.target) && !dropdown.contains(e.target)) {
      hideDropdown();
    }
  });
}

function renderDropdownMessage(message) {
  const dropdown = document.getElementById("searchDropdown");
  dropdown.innerHTML = `
    <li>
      <div class="ac-item text-muted py-3 justify-content-center">
        <i class="bi bi-search me-2"></i>${escHtml(message)}
      </div>
    </li>`;
  dropdown.classList.remove("d-none");
}

function renderDropdown(users) {
  const dropdown = document.getElementById("searchDropdown");

  if (!users.length) {
    renderDropdownMessage("No users found");
    return;
  }

  dropdown.innerHTML = users.map((u) => `
    <li>
      <button
        class="ac-item"
        role="option"
        data-id="${escHtml(u.id)}"
        data-name="${escHtml(u.displayName)}"
        data-upn="${escHtml(u.userPrincipalName)}"
      >
        <div class="avatar">${escHtml(u.displayName.charAt(0).toUpperCase())}</div>
        <div class="flex-grow-1 overflow-hidden">
          <div class="fw-semibold text-truncate">${escHtml(u.displayName)}</div>
          <div class="text-muted small text-truncate">${escHtml(u.userPrincipalName)}</div>
          ${u.jobTitle ? `<div class="text-muted small text-truncate">${escHtml(u.jobTitle)}${u.department ? " · " + escHtml(u.department) : ""}</div>` : ""}
        </div>
      </button>
    </li>
  `).join("");

  // Attach click listeners
  dropdown.querySelectorAll(".ac-item").forEach((btn) => {
    btn.addEventListener("click", () => {
      selectUser(btn.dataset.id, btn.dataset.name, btn.dataset.upn);
    });
    btn.addEventListener("keydown", (e) => {
      if (e.key === "Enter" || e.key === " ") {
        e.preventDefault();
        selectUser(btn.dataset.id, btn.dataset.name, btn.dataset.upn);
      }
    });
  });

  dropdown.classList.remove("d-none");
}

function hideDropdown() {
  document.getElementById("searchDropdown").classList.add("d-none");
}

function selectUser(id, displayName, upn) {
  selectedUser = { id, displayName, upn };

  document.getElementById("userSearch").value = displayName;
  hideDropdown();

  document.getElementById("pillName").textContent = displayName;
  document.getElementById("pillUpn").textContent  = `<${upn}>`;
  document.getElementById("selectedPill").classList.remove("d-none");
  document.getElementById("checkBtn").disabled = false;

  // Reset results
  resetResults();
}

// ---------------------------------------------------------------------------
// Permission Check
// ---------------------------------------------------------------------------
function initPermissionCheck() {
  document.getElementById("checkBtn").addEventListener("click", runPermissionCheck);

  document.getElementById("clearBtn").addEventListener("click", () => {
    selectedUser = null;
    document.getElementById("userSearch").value = "";
    document.getElementById("selectedPill").classList.add("d-none");
    document.getElementById("checkBtn").disabled = true;
    resetResults();
  });
}

async function runPermissionCheck() {
  if (!selectedUser) return;

  // The selection can change while the check runs. Remember who it is for, and stop as
  // soon as resetResults() or another check has superseded it.
  const user = selectedUser;
  const check = ++currentCheck;
  const superseded = () => check !== currentCheck;

  showLoading();

  // Step 1: start the job – returns immediately with a jobId (HTTP 202).
  let jobId;
  try {
    const res  = await fetch("/api/get-permissions", {
      method:  "POST",
      headers: { "Content-Type": "application/json" },
      body:    JSON.stringify({ userPrincipalName: user.upn }),
    });
    const data = await res.json();
    if (superseded()) {
      // Clicking "Check" again reuses the job, so cancel it only if the user has changed.
      if (data.jobId && selectedUser !== user) cancelJob(data.jobId);
      return;
    }

    if (!res.ok || data.error) {
      showError(data.error || "Failed to start permission check. Please try again.");
      return;
    }

    jobId = runningJobId = data.jobId;
  } catch {
    if (superseded()) return;
    showError("A network error occurred. Please try again.");
    return;
  }

  // Step 2: poll the job status every 3 seconds until done or failed.
  // Allow up to ~15 minutes (300 polls × 3 s) before giving up client-side.
  const maxPolls = 300;
  for (let i = 0; i < maxPolls; i++) {
    await new Promise((resolve) => setTimeout(resolve, 3000));
    if (superseded()) return;

    try {
      const res  = await fetch(`/api/get-permissions/${encodeURIComponent(jobId)}`);
      const data = await res.json();
      if (superseded()) return;

      if (data.status === "done") {
        runningJobId   = null;
        checkedUser    = user;
        allPermissions = data.permissions || [];
        allWarnings    = data.warnings || [];
        showResults();
        return;
      }

      // Rate limited (several admins can share one IP address) or access could not be
      // verified right now: the check itself is still running, so keep polling.
      if (res.status === 429 || res.status === 503) continue;

      if (data.status === "error" || !res.ok) {
        runningJobId = null;
        showError(data.error || "Permission check failed. Please try again.");
        return;
      }

      // status === "pending" → update elapsed time and keep polling
      updateLoadingElapsed(i);
    } catch {
      if (superseded()) return;
      showError("A network error occurred. Please try again.");
      return;
    }
  }

  showError("The permission check is taking unusually long. Please try again later.");
}

/** Stop a check on the server that nobody waits for any more; it occupies a slot. */
function cancelJob(jobId) {
  fetch(`/api/get-permissions/${encodeURIComponent(jobId)}`, {
    method:  "DELETE",
    headers: { "Content-Type": "application/json" },
  }).catch(() => {}); // best effort – the job also ends by itself
}

function updateLoadingElapsed(pollIndex) {
  const el = document.getElementById("loadingElapsed");
  if (!el) return;
  const totalSeconds = (pollIndex + 1) * 3;
  const mins = Math.floor(totalSeconds / 60);
  const secs = totalSeconds % 60;
  el.textContent = mins > 0
    ? `Elapsed: ${mins}m ${secs}s…`
    : `Elapsed: ${secs}s…`;
}

// ---------------------------------------------------------------------------
// Filters
// ---------------------------------------------------------------------------
function initFilters() {
  document.getElementById("textFilter").addEventListener("input", (e) => {
    activeText = e.target.value.toLowerCase();
    renderTable();
  });

  document.getElementById("typeFilter").addEventListener("click", (e) => {
    const btn = e.target.closest("[data-ptype]");
    if (!btn) return;
    activeType = btn.dataset.ptype;
    document
      .querySelectorAll("#typeFilter [data-ptype]")
      .forEach((b) => b.classList.toggle("active", b === btn));
    renderTable();
  });
}

function filterByType(type) {
  activeType = type;
  document
    .querySelectorAll("#typeFilter [data-ptype]")
    .forEach((b) => b.classList.toggle("active", b.dataset.ptype === type));
  renderTable();
}

// ---------------------------------------------------------------------------
// Rendering
// ---------------------------------------------------------------------------
function showLoading() {
  document.getElementById("loadingCard").classList.remove("d-none");
  document.getElementById("errorAlert").classList.add("d-none");
  document.getElementById("resultsCard").classList.add("d-none");
  const el = document.getElementById("loadingElapsed");
  if (el) el.textContent = "";
}

function showError(msg) {
  document.getElementById("loadingCard").classList.add("d-none");
  document.getElementById("errorAlert").classList.remove("d-none");
  document.getElementById("resultsCard").classList.add("d-none");
  document.getElementById("errorMsg").textContent = msg;
}

function resetResults() {
  currentCheck++; // discard a check that is still running
  if (runningJobId) cancelJob(runningJobId);
  runningJobId = null;
  checkedUser = null;
  allWarnings = [];
  document.getElementById("loadingCard").classList.add("d-none");
  document.getElementById("errorAlert").classList.add("d-none");
  document.getElementById("resultsCard").classList.add("d-none");
  allPermissions = [];
}

function showResults() {
  document.getElementById("loadingCard").classList.add("d-none");
  document.getElementById("errorAlert").classList.add("d-none");
  document.getElementById("resultsCard").classList.remove("d-none");

  document.getElementById("resultUserName").textContent = checkedUser.displayName;
  document.getElementById("warningText").textContent = allWarnings.join(" ");
  document.getElementById("warningBar").classList.toggle("d-none", allWarnings.length === 0);
  document.getElementById("totalBadge").textContent =
    `${allPermissions.length} permission${allPermissions.length !== 1 ? "s" : ""}`;

  // Reset filters – for Fluent pivot buttons (class fui-pivot-btn)
  activeType = "all";
  activeText = "";
  document.getElementById("textFilter").value = "";
  document.querySelectorAll("#typeFilter [data-ptype]").forEach((b) => {
    b.classList.toggle("active", b.dataset.ptype === "all");
  });

  renderSummaryStrip();
  renderTable();
}

function renderSummaryStrip() {
  const counts = {
    FullAccess:    allPermissions.filter((p) => p.PermissionType === "FullAccess").length,
    SendAs:        allPermissions.filter((p) => p.PermissionType === "SendAs").length,
    SendOnBehalf:  allPermissions.filter((p) => p.PermissionType === "SendOnBehalf").length,
  };

  // Fluent metric colour tokens per permission type
  const items = [
    { type: "FullAccess",   icon: "bi-folder2-open", label: "Full Access",    iconColor: "var(--fui-danger-fg)",  count: counts.FullAccess   },
    { type: "SendAs",       icon: "bi-send",         label: "Send As",        iconColor: "var(--fui-warning-fg)", count: counts.SendAs       },
    { type: "SendOnBehalf", icon: "bi-send-check",   label: "Send on Behalf", iconColor: "var(--fui-info-fg)",    count: counts.SendOnBehalf },
  ];

  const strip = document.getElementById("summaryStrip");
  strip.innerHTML = items.map((item) => `
    <div
      class="summary-col${item.count > 0 ? "" : " text-muted"}"
      role="${item.count > 0 ? "button" : ""}"
      data-filter-type="${escHtml(item.type)}"
      title="${item.count > 0 ? `Filter to ${escHtml(item.label)}` : ""}"
    >
      <i class="bi ${item.icon}" style="font-size:20px;color:${item.count > 0 ? item.iconColor : "var(--fui-fg-4)"};" aria-hidden="true"></i>
      <span style="font-size:28px;font-weight:700;line-height:1;color:${item.count > 0 ? "var(--fui-fg-1)" : "var(--fui-fg-4)"};margin-top:4px;">${item.count}</span>
      <span style="font-size:12px;color:var(--fui-fg-3);margin-top:2px;">${escHtml(item.label)}</span>
    </div>
  `).join("");

  // Attach click listeners after injection
  strip.querySelectorAll("[data-filter-type]").forEach((el) => {
    if (el.getAttribute("role") === "button") {
      el.addEventListener("click", () => filterByType(el.dataset.filterType));
    }
  });
}

// Fluent badge variant classes (rectangular, status-coloured)
const TYPE_BADGE = {
  FullAccess:   "badge fui-badge--danger",
  SendAs:       "badge fui-badge--warning",
  SendOnBehalf: "badge fui-badge--info",
};

function renderTable() {
  let rows = allPermissions;

  if (activeType !== "all") {
    rows = rows.filter((p) => p.PermissionType === activeType);
  }
  if (activeText) {
    rows = rows.filter(
      (p) =>
        (p.MailboxDisplayName || "").toLowerCase().includes(activeText) ||
        (p.MailboxUPN || "").toLowerCase().includes(activeText)
    );
  }

  const tbody          = document.getElementById("permTableBody");
  const emptyState     = document.getElementById("emptyState");
  const filterEmpty    = document.getElementById("filterEmptyState");
  const tableContainer = tbody.closest(".table-responsive");

  // Hide all conditional sections first
  emptyState.classList.add("d-none");
  filterEmpty.classList.add("d-none");
  tableContainer.classList.remove("d-none");

  if (allPermissions.length === 0) {
    tableContainer.classList.add("d-none");
    // An incomplete check must not claim that there are no permissions.
    document.getElementById("emptyTitle").textContent =
      allWarnings.length ? "Check Incomplete" : "No Permissions Found";
    document.getElementById("emptyText").textContent = allWarnings.length
      ? "No permissions were found, but some lookups failed. This user may still have access."
      : "This user has no directly assigned access to any other mailbox. Access through groups is not checked.";
    emptyState.classList.remove("d-none");
    tbody.innerHTML = "";
    return;
  }

  if (rows.length === 0) {
    tableContainer.classList.add("d-none");
    filterEmpty.classList.remove("d-none");
    tbody.innerHTML = "";
    return;
  }

  tbody.innerHTML = rows.map((p) => `
    <tr>
      <td style="padding-left:20px!important;">
        <div class="fw-semibold">${escHtml(p.MailboxDisplayName || p.MailboxUPN || "—")}</div>
      </td>
      <td class="text-muted" style="font-size:13px;">${escHtml(p.MailboxUPN || "")}</td>
      <td>
        <span class="${TYPE_BADGE[p.PermissionType] || "badge"}">
          ${escHtml(p.PermissionType || "")}
        </span>
      </td>
      <td class="text-muted" style="font-size:13px;">${escHtml(p.MailboxType || "")}</td>
    </tr>
  `).join("");
}

// ---------------------------------------------------------------------------
// CSV Export
// ---------------------------------------------------------------------------
function initExport() {
  document.getElementById("exportBtn").addEventListener("click", () => {
    if (!allPermissions.length) return;

    const headers = ["MailboxDisplayName", "MailboxUPN", "MailboxType", "PermissionType", "AccessRights"];
    const csvRows = [
      headers.join(","),
      ...allPermissions.map((p) =>
        headers.map((h) => csvCell(p[h])).join(",")
      ),
    ];
    const blob = new Blob([csvRows.join("\r\n")], { type: "text/csv;charset=utf-8;" });
    const url  = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href     = url;
    link.download = `mailbox-permissions-${checkedUser?.upn || "export"}-${new Date().toISOString().slice(0, 10)}${allWarnings.length ? "-INCOMPLETE" : ""}.csv`;
    link.click();
    URL.revokeObjectURL(url);
  });
}

// ---------------------------------------------------------------------------
// Utility
// ---------------------------------------------------------------------------
/**
 * Quote a CSV cell. Values that a spreadsheet would run as a formula get a leading
 * apostrophe, because mailbox names can be chosen by users.
 */
function csvCell(value) {
  let text = String(value ?? "");
  if (/^\s*[=+\-@]/.test(text)) text = `'${text}`;
  return `"${text.replace(/"/g, '""')}"`;
}

function escHtml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}
