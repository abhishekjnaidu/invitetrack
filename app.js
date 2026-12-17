import { initializeApp } from "https://www.gstatic.com/firebasejs/10.12.2/firebase-app.js";
import {
  getAuth,
  signInWithEmailAndPassword,
  createUserWithEmailAndPassword,
  updatePassword,
  signOut,
  onAuthStateChanged
} from "https://www.gstatic.com/firebasejs/10.12.2/firebase-auth.js";
import {
  getFirestore,
  collection,
  doc,
  getDoc,
  getDocs,
  setDoc,
  addDoc,
  updateDoc,
  query,
  where,
  orderBy,
  onSnapshot,
  serverTimestamp,
  writeBatch
} from "https://www.gstatic.com/firebasejs/10.12.2/firebase-firestore.js";

import { firebaseConfig, WORKSPACE_NOPIN_KEY } from "./firebase-config.js";

// Initialize primary Firebase app & secondary app (allows Admin to create users without signing out)
const app = initializeApp(firebaseConfig);
const auth = getAuth(app);
const db = getFirestore(app);

const secondaryApp = initializeApp(firebaseConfig, "AdminUserCreator");
const secondaryAuth = getAuth(secondaryApp);

// Safe DOM helpers to prevent null reference errors
function byId(id) {
  return document.getElementById(id);
}

function on(id, event, handler) {
  const el = byId(id);
  if (el) {
    el.addEventListener(event, handler);
  }
}

// Application State
const state = {
  appConfig: null,
  currentUser: null,
  users: [],
  events: [],
  activeEventId: localStorage.getItem("invitetrack_active_event") || null,
  contacts: [],
  invitations: [],
  logs: [],
  unsubInvitations: null,
  unsubLogs: null,
  unsubContacts: null,
  unsubEvents: null,
  pendingPinUser: null,
  parsedExcelRows: [],
  inFlightUpdates: new Set()
};

// Bootstrap Modals & Toast (initialized safely when DOM is ready)
let bsToast = null;
let statusModal = null;
let createUserModal = null;
let eventModal = null;

function initBootstrapWidgets() {
  const toastEl = byId("appToast");
  if (toastEl && window.bootstrap) {
    bsToast = new bootstrap.Toast(toastEl, { delay: 3200 });
  }
  const statusEl = byId("statusModal");
  if (statusEl && window.bootstrap) {
    statusModal = new bootstrap.Modal(statusEl);
  }
  const createUserEl = byId("createUserModal");
  if (createUserEl && window.bootstrap) {
    createUserModal = new bootstrap.Modal(createUserEl);
  }
  const eventEl = byId("eventModal");
  if (eventEl && window.bootstrap) {
    eventModal = new bootstrap.Modal(eventEl);
  }
}

function showToast(msg, type = "success") {
  const toastEl = byId("appToast");
  const toastBody = byId("appToastBody");
  if (!toastEl || !toastBody) return;
  toastEl.className = `toast align-items-center text-white border-0 bg-${
    type === "error" ? "danger" : type === "warning" ? "warning text-dark" : "success"
  }`;
  toastBody.textContent = msg;
  if (bsToast) bsToast.show();
}

function setLoading(isLoading, text = "Loading...") {
  const overlay = byId("loadingOverlay");
  const label = byId("loadingText");
  if (label) label.textContent = text;
  if (overlay) overlay.classList.toggle("d-none-important", !isLoading);
}

window.addEventListener("online", () => updateConnDot(true));
window.addEventListener("offline", () => updateConnDot(false));

function updateConnDot(online) {
  const dot = byId("connDot");
  if (!dot) return;
  dot.className = `conn-dot ${online ? "conn-online" : "conn-offline"}`;
  dot.title = online ? "Connected to Cloud" : "Offline – Changes will sync when reconnected";
}

function buildAuthEmail(slug) {
  const clean = slug.toLowerCase().replace(/[^a-z0-9]/g, "") || "member";
  return `${clean}_${Math.floor(1000 + Math.random() * 9000)}@invitetrack.family`;
}

function buildAuthPassword(pin) {
  return pin && /^\d{4}$/.test(pin) ? `IT_PIN_${pin}_SEC` : WORKSPACE_NOPIN_KEY;
}

function escapeHtml(str) {
  if (str === null || str === undefined) return "";
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function formatDateTime(ts) {
  if (!ts) return "—";
  const d = ts.toDate ? ts.toDate() : new Date(ts);
  return (
    d.toLocaleDateString("en-IN", { day: "2-digit", month: "short" }) +
    " " +
    d.toLocaleTimeString("en-IN", { hour: "2-digit", minute: "2-digit" })
  );
}

// ============================================================================
// 1. BOOTSTRAP & AUTHENTICATION FLOW
// ============================================================================

async function bootApp() {
  setLoading(true, "Checking workspace...");
  try {
    const configSnap = await getDoc(doc(db, "config", "app"));
    await loadUsersList();

    // If workspace isn't initialized or has zero users, show initial setup screen
    if (!configSnap.exists() || state.users.length === 0) {
      setLoading(false);
      showScreen("setupScreen");
      return;
    }

    state.appConfig = configSnap.data();
    const titleEl = byId("loginFamilyTitle");
    if (titleEl) {
      titleEl.textContent = state.appConfig.familyTitle || "Family Invitation Tracker";
    }

    onAuthStateChanged(auth, async (fbUser) => {
      if (fbUser) {
        const userDoc = await getDoc(doc(db, "users", fbUser.uid));
        if (userDoc.exists() && userDoc.data().active) {
          state.currentUser = { uid: fbUser.uid, ...userDoc.data() };
          await enterMainApp();
          return;
        }
      }
      setLoading(false);
      showScreen("loginScreen");
    });
  } catch (err) {
    console.error(err);
    setLoading(false);
    alert("Firebase connection error. Check firebase-config.js and Firestore Rules.\n\n" + err.message);
  }
}

function showScreen(screenId) {
  ["setupScreen", "loginScreen", "mainApp"].forEach((id) => {
    const el = byId(id);
    if (el) el.classList.toggle("d-none", id !== screenId);
  });
}

async function loadUsersList() {
  const snap = await getDocs(collection(db, "users"));
  state.users = [];
  snap.forEach((d) => {
    if (d.data().active) state.users.push({ uid: d.id, ...d.data() });
  });
  state.users.sort((a, b) => a.displayName.localeCompare(b.displayName));
  renderLoginCards();
}

function renderLoginCards() {
  const grid = byId("userCardsGrid");
  if (!grid) return;
  grid.innerHTML = state.users
    .map(
      (u) => `
    <div class="col-6 col-sm-4 col-md-3">
      <div class="user-select-card p-3 text-center h-100" data-uid="${u.uid}">
        <div class="avatar-circle">${escapeHtml(u.displayName.charAt(0).toUpperCase())}</div>
        <div class="fw-bold text-dark">${escapeHtml(u.displayName)}</div>
        <div class="small text-muted">${escapeHtml(u.relationship || (u.role === "admin" ? "Admin" : "Family"))}</div>
        <div class="mt-2">
          ${
            u.pinEnabled
              ? `<span class="badge bg-light text-secondary border"><i class="bi bi-lock-fill me-1"></i>PIN</span>`
              : `<span class="badge bg-success-subtle text-success"><i class="bi bi-unlock-fill me-1"></i>Tap to Enter</span>`
          }
        </div>
      </div>
    </div>
  `
    )
    .join("");

  grid.querySelectorAll(".user-select-card").forEach((card) => {
    card.addEventListener("click", () => handleUserCardClick(card.dataset.uid));
  });
}

async function handleUserCardClick(uid) {
  const user = state.users.find((u) => u.uid === uid);
  if (!user) return;

  if (user.pinEnabled && !user.pinResetPending) {
    state.pendingPinUser = user;
    byId("userCardsGrid")?.classList.add("d-none");
    byId("pinPromptBox")?.classList.remove("d-none");
    const promptTitle = byId("pinPromptUserName");
    if (promptTitle) promptTitle.textContent = `Enter PIN for ${user.displayName}`;
    byId("pinLoginError")?.classList.add("d-none");
    const input = byId("pinLoginInput");
    if (input) {
      input.value = "";
      input.focus();
    }
  } else {
    setLoading(true, `Signing in as ${user.displayName}...`);
    try {
      await signInWithEmailAndPassword(auth, user.authEmail, WORKSPACE_NOPIN_KEY);
    } catch (err) {
      setLoading(false);
      showToast("Login failed: " + err.message, "error");
    }
  }
}

// ============================================================================
// 2. MAIN APP INITIALIZATION & REAL-TIME LISTENERS
// ============================================================================

async function enterMainApp() {
  const u = state.currentUser;
  const headerName = byId("headerUserName");
  const headerRole = byId("headerUserRole");
  if (headerName) headerName.textContent = u.displayName;
  if (headerRole) headerRole.textContent = u.role === "admin" ? "Administrator" : "Family Member";

  document.querySelectorAll(".admin-only").forEach((el) => {
    el.classList.toggle("d-none", u.role !== "admin");
  });

  const pinToggle = byId("myPinToggle");
  if (pinToggle) pinToggle.checked = Boolean(u.pinEnabled);

  showScreen("mainApp");
  subscribeEventsAndContacts();
  setLoading(false);
}

function cleanupListeners() {
  if (state.unsubInvitations) state.unsubInvitations();
  if (state.unsubLogs) state.unsubLogs();
  if (state.unsubContacts) state.unsubContacts();
  if (state.unsubEvents) state.unsubEvents();
}

function subscribeEventsAndContacts() {
  cleanupListeners();

  state.unsubEvents = onSnapshot(query(collection(db, "events"), orderBy("createdAt", "desc")), (snap) => {
    state.events = [];
    snap.forEach((d) => state.events.push({ id: d.id, ...d.data() }));

    const activeEvents = state.events.filter((e) => e.status === "active");
    if (!state.events.some((e) => e.id === state.activeEventId)) {
      state.activeEventId = (activeEvents[0] || state.events[0])?.id || null;
      if (state.activeEventId) localStorage.setItem("invitetrack_active_event", state.activeEventId);
    }

    renderEventSelector();
    renderEventsManager();
    subscribeEventData(state.activeEventId);
  });

  state.unsubContacts = onSnapshot(collection(db, "contacts"), (snap) => {
    state.contacts = [];
    snap.forEach((d) => state.contacts.push({ id: d.id, ...d.data() }));
    populateLocationDatalists();
  });
}

function subscribeEventData(eventId) {
  if (state.unsubInvitations) state.unsubInvitations();
  if (state.unsubLogs) state.unsubLogs();

  if (!eventId) {
    state.invitations = [];
    state.logs = [];
    refreshAllViews();
    return;
  }

  const invQuery = query(collection(db, "invitations"), where("eventId", "==", eventId));
  state.unsubInvitations = onSnapshot(
    invQuery,
    (snap) => {
      state.invitations = [];
      snap.forEach((d) => state.invitations.push({ id: d.id, ...d.data() }));
      refreshAllViews();
    },
    (err) => {
      console.error("Invitations sync error:", err);
      showToast("Sync warning: " + err.message, "warning");
    }
  );

  const logQuery = query(collection(db, "distributionLogs"), where("eventId", "==", eventId));
  state.unsubLogs = onSnapshot(logQuery, (snap) => {
    state.logs = [];
    snap.forEach((d) => state.logs.push({ id: d.id, ...d.data() }));
    state.logs.sort((a, b) => (b.timestamp?.seconds || 0) - (a.timestamp?.seconds || 0));
    renderReports();
  });
}

function refreshAllViews() {
  populateFilterDropdowns();
  renderDashboard();
  renderInvitationsList();
  renderReports();
  renderAdminUsersTable();
}

function navigateTo(sectionName) {
  document.querySelectorAll(".app-section").forEach((sec) => {
    sec.classList.toggle("d-none", sec.id !== `sec-${sectionName}`);
  });

  document.querySelectorAll("[data-nav]").forEach((btn) => {
    if (btn.classList.contains("nav-link") || btn.classList.contains("mobile-nav-btn")) {
      btn.classList.toggle("active", btn.dataset.nav === sectionName);
    }
  });

  const navCollapse = byId("desktopNavbar");
  if (navCollapse && navCollapse.classList.contains("show") && window.bootstrap) {
    bootstrap.Collapse.getInstance(navCollapse)?.hide();
  }
  window.scrollTo({ top: 0, behavior: "instant" });
}

// ============================================================================
// 3. MULTIPLE EVENTS MANAGEMENT
// ============================================================================

function renderEventSelector() {
  const sel = byId("activeEventSelector");
  if (!sel) return;
  sel.innerHTML = state.events
    .map(
      (ev) => `
    <option value="${ev.id}" ${ev.id === state.activeEventId ? "selected" : ""}>
      ${escapeHtml(ev.name)} ${ev.status === "archived" ? "(Archived)" : ""}
    </option>
  `
    )
    .join("");
}

function renderEventsManager() {
  const container = byId("eventsListContainer");
  if (!container) return;
  const isAdmin = state.currentUser?.role === "admin";

  container.innerHTML = state.events
    .map((ev) => {
      const isSelected = ev.id === state.activeEventId;
      return `
      <div class="col-md-6">
        <div class="card border-0 shadow-sm rounded-4 p-3 h-100 ${isSelected ? "border border-2 border-primary" : ""}">
          <div class="d-flex justify-content-between align-items-start mb-2">
            <div>
              <span class="badge ${ev.status === "active" ? "bg-success-subtle text-success" : "bg-secondary-subtle text-secondary"} mb-1">
                ${ev.status.toUpperCase()}
              </span>
              <h5 class="fw-bold mb-0">${escapeHtml(ev.name)}</h5>
              <small class="text-muted">${escapeHtml(ev.type)} • ${ev.eventDate || "Date TBD"}</small>
            </div>
            ${isSelected ? `<span class="badge bg-primary">Current</span>` : ""}
          </div>
          <div class="d-flex flex-wrap gap-2 mt-3 pt-2 border-top">
            ${!isSelected ? `<button class="btn btn-sm btn-outline-primary fw-semibold switch-ev-btn" data-id="${ev.id}">Switch to Event</button>` : ""}
            ${
              isAdmin
                ? `
              <button class="btn btn-sm btn-outline-secondary edit-ev-btn" data-id="${ev.id}">Edit</button>
              <button class="btn btn-sm btn-outline-dark toggle-ev-status-btn" data-id="${ev.id}" data-status="${ev.status}">
                ${ev.status === "active" ? "Archive" : "Activate"}
              </button>
            `
                : ""
            }
          </div>
        </div>
      </div>
    `;
    })
    .join("");

  container.querySelectorAll(".switch-ev-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.activeEventId = btn.dataset.id;
      localStorage.setItem("invitetrack_active_event", state.activeEventId);
      renderEventSelector();
      renderEventsManager();
      subscribeEventData(state.activeEventId);
      navigateTo("dashboard");
    });
  });

  container.querySelectorAll(".edit-ev-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      const ev = state.events.find((x) => x.id === btn.dataset.id);
      if (!ev) return;
      byId("editEventId").value = ev.id;
      byId("eventModalTitle").textContent = "Edit Event";
      byId("eventNameInput").value = ev.name;
      byId("eventTypeInput").value = ev.type || "Wedding";
      byId("eventDateInput").value = ev.eventDate || "";
      byId("copyContactsOptionBox")?.classList.add("d-none");
      eventModal?.show();
    });
  });

  container.querySelectorAll(".toggle-ev-status-btn").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const nextStatus = btn.dataset.status === "active" ? "archived" : "active";
      await updateDoc(doc(db, "events", btn.dataset.id), { status: nextStatus });
      showToast(`Event marked as ${nextStatus}`);
    });
  });
}

// ============================================================================
// 4. INDIVIDUAL INVITEE ADD / EDIT & GEOLOCATION
// ============================================================================

function populateLocationDatalists() {
  const areas = [...new Set(state.contacts.map((c) => c.area).filter(Boolean))].sort();
  const districts = [...new Set(state.contacts.map((c) => c.district).filter(Boolean))].sort();
  const areaList = byId("areaDatalist");
  const distList = byId("districtDatalist");
  if (areaList) areaList.innerHTML = areas.map((a) => `<option value="${escapeHtml(a)}">`).join("");
  if (distList) distList.innerHTML = districts.map((d) => `<option value="${escapeHtml(d)}">`).join("");
}

function resetInviteeForm() {
  byId("inviteeForm")?.reset();
  if (byId("editInvitationId")) byId("editInvitationId").value = "";
  if (byId("editContactId")) byId("editContactId").value = "";
  if (byId("invHeadCount")) byId("invHeadCount").value = 1;
  if (byId("invLat")) byId("invLat").value = "";
  if (byId("invLng")) byId("invLng").value = "";
  if (byId("capturedGpsLabel")) byId("capturedGpsLabel").textContent = "No GPS coordinates saved";
  byId("clearGpsBtn")?.classList.add("d-none");
  if (byId("inviteeFormTitle")) byId("inviteeFormTitle").textContent = "Add New Invitee";
}

function openEditInvitee(invId) {
  const inv = state.invitations.find((i) => i.id === invId);
  if (!inv) return;

  byId("inviteeFormTitle").textContent = "Edit Invitee Details";
  byId("editInvitationId").value = inv.id;
  byId("editContactId").value = inv.contactId || "";
  byId("invName").value = inv.name || "";
  byId("invHeadCount").value = inv.headCount || 1;
  byId("invPhone").value = inv.phone || "";
  byId("invArea").value = inv.area || "";
  byId("invDistrict").value = inv.district || "";
  byId("invAddress").value = inv.address || "";
  byId("invMapsUrl").value = inv.mapsUrl || "";
  byId("invNotes").value = inv.notes || "";

  if (inv.lat != null && inv.lng != null) {
    byId("invLat").value = inv.lat;
    byId("invLng").value = inv.lng;
    byId("capturedGpsLabel").textContent = `Saved: ${inv.lat}, ${inv.lng}`;
    byId("clearGpsBtn")?.classList.remove("d-none");
  } else {
    byId("invLat").value = "";
    byId("invLng").value = "";
    byId("capturedGpsLabel").textContent = "No GPS coordinates saved";
    byId("clearGpsBtn")?.classList.add("d-none");
  }

  navigateTo("add");
}

// ============================================================================
// 5. EXCEL / CSV UPLOAD (SHEETJS - 5 POSITIONAL COLUMNS)
// ============================================================================

function handleExcelSelect(e) {
  const file = e.target?.files?.[0];
  if (!file) return;

  const reader = new FileReader();
  reader.onload = (evt) => {
    try {
      const workbook = XLSX.read(evt.target.result, { type: "array" });
      const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(firstSheet, { header: 1, defval: "" });
      const skipHeader = byId("excelSkipHeader")?.checked ?? true;

      state.parsedExcelRows = [];
      const invalidRows = [];

      rows.forEach((row, idx) => {
        if (skipHeader && idx === 0) return;
        const isEmpty = row.slice(0, 5).every((cell) => String(cell ?? "").trim() === "");
        if (isEmpty) return;

        const name = String(row[0] ?? "").trim();
        const area = String(row[1] ?? "").trim();
        const district = String(row[2] ?? "").trim();
        const headCountRaw = String(row[3] ?? "").trim();
        const phone = String(row[4] ?? "").trim();

        const rowNum = idx + 1;
        if (!name) {
          invalidRows.push(`Row ${rowNum}: Missing mandatory Name in Column 1`);
          return;
        }

        const headCount = headCountRaw ? parseInt(headCountRaw, 10) : 1;
        if (headCountRaw && (isNaN(headCount) || headCount < 1)) {
          invalidRows.push(`Row ${rowNum} (${name}): Invalid HeadCount "${headCountRaw}"`);
          return;
        }

        const isDup = state.invitations.some(
          (inv) => inv.nameLower === name.toLowerCase() || (phone && inv.phone && inv.phone === phone)
        );

        state.parsedExcelRows.push({
          rowNum,
          name,
          area,
          district,
          headCount: headCount || 1,
          phone,
          isDup
        });
      });

      renderExcelPreview(invalidRows);
    } catch (err) {
      showToast("Error reading file: " + err.message, "error");
    }
  };
  reader.readAsArrayBuffer(file);
}

function renderExcelPreview(invalidRows) {
  const card = byId("excelPreviewCard");
  if (!card) return;
  card.classList.remove("d-none");

  const dupCount = state.parsedExcelRows.filter((r) => r.isDup).length;
  const statsEl = byId("excelSummaryStats");
  if (statsEl) {
    statsEl.textContent = `${state.parsedExcelRows.length} valid rows ready (${dupCount} duplicates detected), ${invalidRows.length} invalid rows skipped.`;
  }

  const alertBox = byId("excelInvalidAlert");
  if (alertBox) {
    if (invalidRows.length > 0) {
      alertBox.classList.remove("d-none");
      alertBox.innerHTML = `<strong>Invalid Rows Ignored:</strong><ul class="mb-0 mt-1 small">${invalidRows
        .map((x) => `<li>${escapeHtml(x)}</li>`)
        .join("")}</ul>`;
    } else {
      alertBox.classList.add("d-none");
    }
  }

  const tbody = byId("excelPreviewBody");
  if (tbody) {
    tbody.innerHTML = state.parsedExcelRows
      .map(
        (r) => `
      <tr class="${r.isDup ? "table-warning" : ""}">
        <td>${r.rowNum}</td>
        <td>${
          r.isDup
            ? `<span class="badge bg-warning text-dark">Duplicate</span>`
            : `<span class="badge bg-success-subtle text-success">New</span>`
        }</td>
        <td class="fw-semibold">${escapeHtml(r.name)}</td>
        <td>${escapeHtml(r.area)}</td>
        <td>${escapeHtml(r.district)}</td>
        <td>${r.headCount}</td>
        <td>${escapeHtml(r.phone)}</td>
      </tr>
    `
      )
      .join("");
  }
}

// ============================================================================
// 6. DISTRIBUTION MANAGEMENT, SEARCH & FILTERING
// ============================================================================

function populateFilterDropdowns() {
  const areas = [...new Set(state.invitations.map((i) => i.area).filter(Boolean))].sort();
  const districts = [...new Set(state.invitations.map((i) => i.district).filter(Boolean))].sort();
  const distributors = [...new Set(state.invitations.map((i) => i.distributedBy).filter(Boolean))].sort();

  const areaSel = byId("filterArea");
  if (areaSel) {
    const curArea = areaSel.value;
    areaSel.innerHTML =
      `<option value="ALL">All Areas</option>` +
      areas.map((a) => `<option value="${escapeHtml(a)}">${escapeHtml(a)}</option>`).join("");
    if (areas.includes(curArea)) areaSel.value = curArea;
  }

  const distSel = byId("filterDistrict");
  if (distSel) {
    const curDist = distSel.value;
    distSel.innerHTML =
      `<option value="ALL">All Districts</option>` +
      districts.map((d) => `<option value="${escapeHtml(d)}">${escapeHtml(d)}</option>`).join("");
    if (districts.includes(curDist)) distSel.value = curDist;
  }

  const userSel = byId("filterUser");
  if (userSel) {
    const curUser = userSel.value;
    userSel.innerHTML =
      `<option value="ALL">Distributed By: Any</option>` +
      distributors.map((u) => `<option value="${escapeHtml(u)}">${escapeHtml(u)}</option>`).join("");
    if (distributors.includes(curUser)) userSel.value = curUser;
  }
}

function buildGoogleMapsHref(inv) {
  if (inv.mapsUrl) return inv.mapsUrl;
  if (inv.lat != null && inv.lng != null) return `https://www.google.com/maps?q=${inv.lat},${inv.lng}`;
  return null;
}

function renderInvitationsList() {
  const term = (byId("searchInput")?.value || "").trim().toLowerCase();
  const statusF = byId("filterStatus")?.value || "ALL";
  const areaF = byId("filterArea")?.value || "ALL";
  const districtF = byId("filterDistrict")?.value || "ALL";
  const userF = byId("filterUser")?.value || "ALL";
  const sortBy = byId("sortBy")?.value || "name";

  let list = state.invitations.filter((inv) => {
    if (statusF !== "ALL" && inv.status !== statusF) return false;
    if (areaF !== "ALL" && inv.area !== areaF) return false;
    if (districtF !== "ALL" && inv.district !== districtF) return false;
    if (userF !== "ALL" && inv.distributedBy !== userF) return false;
    if (term) {
      const hay = `${inv.name} ${inv.area} ${inv.district} ${inv.phone}`.toLowerCase();
      if (!hay.includes(term)) return false;
    }
    return true;
  });

  list.sort((a, b) => {
    if (sortBy === "area") return (a.area || "zzz").localeCompare(b.area || "zzz") || a.name.localeCompare(b.name);
    if (sortBy === "updated") return (b.lastUpdatedAt?.seconds || 0) - (a.lastUpdatedAt?.seconds || 0);
    return a.name.localeCompare(b.name);
  });

  const countLabel = byId("filteredCountLabel");
  if (countLabel) countLabel.textContent = list.length;

  const container = byId("invitationsListContainer");
  if (!container) return;

  if (list.length === 0) {
    container.innerHTML = `<div class="text-center py-5 text-muted bg-white rounded-4 border">No matching invitations found.</div>`;
    return;
  }

  container.innerHTML = list
    .map((inv) => {
      const mapsHref = buildGoogleMapsHref(inv);
      const statusClass = inv.status.replace(/\s+/g, "-");
      const cardStateClass =
        inv.status === "Distributed"
          ? "is-distributed"
          : inv.status === "Revisit Required"
          ? "is-revisit"
          : inv.status === "Cancelled"
          ? "is-cancelled"
          : "is-pending";

      return `
      <div class="invitee-card ${cardStateClass}">
        <div class="d-flex justify-content-between align-items-start gap-2">
          <div>
            <h5 class="fw-bold mb-1">${escapeHtml(inv.name)}</h5>
            <div class="small text-muted d-flex flex-wrap gap-2">
              ${
                inv.area
                  ? `<span><i class="bi bi-geo-alt text-danger"></i> ${escapeHtml(inv.area)}${
                      inv.district ? `, ${escapeHtml(inv.district)}` : ""
                    }</span>`
                  : ""
              }
              <span><i class="bi bi-people"></i> ${inv.headCount || 1} Guests</span>
              ${
                inv.phone
                  ? `<a href="tel:${escapeHtml(inv.phone)}" class="text-decoration-none"><i class="bi bi-telephone"></i> ${escapeHtml(
                      inv.phone
                    )}</a>`
                  : ""
              }
            </div>
          </div>
          <span class="status-badge status-${statusClass}">${escapeHtml(inv.status)}</span>
        </div>

        ${inv.address ? `<div class="small text-secondary mt-2"><i class="bi bi-house me-1"></i>${escapeHtml(inv.address)}</div>` : ""}
        ${inv.notes ? `<div class="small text-primary mt-1"><i class="bi bi-sticky me-1"></i>${escapeHtml(inv.notes)}</div>` : ""}
        ${inv.remarks ? `<div class="small text-dark bg-light px-2 py-1 rounded mt-2"><strong>Remark:</strong> ${escapeHtml(inv.remarks)}</div>` : ""}

        ${
          inv.status === "Distributed" && inv.distributedBy
            ? `
          <div class="small text-success fw-semibold mt-2">
            <i class="bi bi-check2-circle me-1"></i>Delivered by ${escapeHtml(inv.distributedBy)} • ${formatDateTime(inv.distributedAt)}
          </div>
        `
            : ""
        }

        <div class="d-flex flex-wrap align-items-center justify-content-between gap-2 mt-3 pt-2 border-top">
          <div class="d-flex gap-2">
            ${
              mapsHref
                ? `<a href="${escapeHtml(
                    mapsHref
                  )}" target="_blank" rel="noopener" class="btn btn-outline-danger btn-sm fw-semibold"><i class="bi bi-map me-1"></i>Open Maps</a>`
                : ""
            }
            <button class="btn btn-outline-secondary btn-sm edit-inv-btn" data-id="${inv.id}"><i class="bi bi-pencil"></i> Edit</button>
          </div>

          <div class="d-flex gap-2">
            ${
              inv.status !== "Distributed"
                ? `
              <button class="btn btn-success btn-distribute px-3 quick-dist-btn" data-id="${inv.id}">
                <i class="bi bi-check-lg me-1"></i>Mark Distributed
              </button>
            `
                : `
              <button class="btn btn-outline-warning btn-sm fw-semibold undo-dist-btn" data-id="${inv.id}">
                <i class="bi bi-arrow-counterclockwise me-1"></i>Undo
              </button>
            `
            }
            <button class="btn btn-outline-dark btn-sm open-status-btn" data-id="${inv.id}" title="More Status Options">
              <i class="bi bi-three-dots-vertical"></i>
            </button>
          </div>
        </div>
      </div>
    `;
    })
    .join("");

  container.querySelectorAll(".quick-dist-btn").forEach((btn) => {
    btn.addEventListener("click", () => updateInvitationStatus(btn.dataset.id, "Distributed", ""));
  });
  container.querySelectorAll(".undo-dist-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      if (confirm("Revert this invitation back to Pending?")) {
        updateInvitationStatus(btn.dataset.id, "Pending", "Reverted status");
      }
    });
  });
  container.querySelectorAll(".open-status-btn").forEach((btn) => {
    btn.addEventListener("click", () => openStatusModal(btn.dataset.id));
  });
  container.querySelectorAll(".edit-inv-btn").forEach((btn) => {
    btn.addEventListener("click", () => openEditInvitee(btn.dataset.id));
  });
}

function openStatusModal(invId) {
  const inv = state.invitations.find((i) => i.id === invId);
  if (!inv) return;
  byId("statusInvId").value = inv.id;
  byId("statusModalTitle").textContent = inv.name;
  byId("statusSelect").value = inv.status;
  byId("statusRemarks").value = inv.remarks || "";
  statusModal?.show();
}

async function updateInvitationStatus(invId, newStatus, remarks) {
  if (state.inFlightUpdates.has(invId)) return;
  const inv = state.invitations.find((i) => i.id === invId);
  if (!inv) return;

  state.inFlightUpdates.add(invId);
  const actor = state.currentUser.displayName;
  const prevStatus = inv.status;

  try {
    const updatePayload = {
      status: newStatus,
      remarks: remarks !== undefined ? remarks : inv.remarks,
      lastUpdatedBy: actor,
      lastUpdatedAt: serverTimestamp()
    };

    if (newStatus === "Distributed") {
      updatePayload.distributedBy = actor;
      updatePayload.distributedAt = serverTimestamp();
    } else if (prevStatus === "Distributed" && newStatus !== "Distributed") {
      updatePayload.distributedBy = null;
      updatePayload.distributedAt = null;
    }

    await updateDoc(doc(db, "invitations", invId), updatePayload);

    await addDoc(collection(db, "distributionLogs"), {
      eventId: state.activeEventId,
      invitationId: invId,
      contactName: inv.name,
      area: inv.area || "",
      previousStatus: prevStatus,
      newStatus,
      remarks: remarks || "",
      updatedBy: actor,
      timestamp: serverTimestamp()
    });

    showToast(`${inv.name} → ${newStatus}`);
  } catch (err) {
    console.error(err);
    showToast("Update failed: " + err.message, "error");
  } finally {
    state.inFlightUpdates.delete(invId);
  }
}

// ============================================================================
// 7. DASHBOARD & REPORTS
// ============================================================================

function computeEventMetrics() {
  const activeInv = state.invitations.filter((i) => i.status !== "Cancelled");
  const total = activeInv.length;
  const distributed = activeInv.filter((i) => i.status === "Distributed").length;
  const pending = activeInv.filter((i) => i.status === "Pending").length;
  const revisit = activeInv.filter((i) => i.status === "Revisit Required").length;
  const headCount = activeInv.reduce((sum, i) => sum + (Number(i.headCount) || 1), 0);
  const pct = total > 0 ? Math.round((distributed / total) * 100) : 0;

  return { total, distributed, pending, revisit, headCount, pct };
}

function renderDashboard() {
  const ev = state.events.find((e) => e.id === state.activeEventId);
  if (byId("dashEventTitle")) byId("dashEventTitle").textContent = ev ? ev.name : "No Event Selected";
  if (byId("dashEventMeta")) byId("dashEventMeta").textContent = ev ? `${ev.type} • ${ev.eventDate || "Date TBD"}` : "Create an event to start";

  const m = computeEventMetrics();
  if (byId("kpiTotal")) byId("kpiTotal").textContent = m.total;
  if (byId("kpiDistributed")) byId("kpiDistributed").textContent = m.distributed;
  if (byId("kpiPending")) byId("kpiPending").textContent = m.pending;
  if (byId("kpiRevisit")) byId("kpiRevisit").textContent = m.revisit;
  if (byId("kpiHeadCount")) byId("kpiHeadCount").textContent = m.headCount;
  if (byId("kpiPercent")) byId("kpiPercent").textContent = `${m.pct}%`;

  if (byId("dashProgressLabel")) byId("dashProgressLabel").textContent = `${m.distributed} of ${m.total} active invitations delivered`;
  if (byId("dashProgressBar")) byId("dashProgressBar").style.width = `${m.pct}%`;

  const userStats = buildUserReportData();
  const dashUserEl = byId("dashUserSummary");
  if (dashUserEl) {
    dashUserEl.innerHTML = userStats.length
      ? `<table class="table table-sm mb-0"><thead><tr><th>Family Member</th><th class="text-end">Delivered</th><th class="text-end">Guests</th></tr></thead><tbody>` +
        userStats
          .map(
            (u) =>
              `<tr><td class="fw-semibold">${escapeHtml(u.user)}</td><td class="text-end text-success fw-bold">${u.count}</td><td class="text-end">${
                u.guests
              }</td></tr>`
          )
          .join("") +
        `</tbody></table>`
      : `<p class="text-muted small mb-0">No invitations marked distributed yet.</p>`;
  }

  const areaStats = buildGroupReportData("area").slice(0, 5);
  const dashAreaEl = byId("dashAreaSummary");
  if (dashAreaEl) {
    dashAreaEl.innerHTML = areaStats.length
      ? `<table class="table table-sm mb-0"><thead><tr><th>Area</th><th class="text-end">Done / Total</th><th class="text-end">Pending</th></tr></thead><tbody>` +
        areaStats
          .map(
            (a) =>
              `<tr><td class="fw-semibold">${escapeHtml(a.label)}</td><td class="text-end">${a.distributed} / ${
                a.total
              }</td><td class="text-end text-warning fw-bold">${a.pending}</td></tr>`
          )
          .join("") +
        `</tbody></table>`
      : `<p class="text-muted small mb-0">No area data available yet.</p>`;
  }
}

function buildUserReportData() {
  const map = {};
  state.invitations.forEach((inv) => {
    if (inv.status === "Distributed" && inv.distributedBy) {
      if (!map[inv.distributedBy]) map[inv.distributedBy] = { user: inv.distributedBy, count: 0, guests: 0 };
      map[inv.distributedBy].count++;
      map[inv.distributedBy].guests += Number(inv.headCount) || 1;
    }
  });
  return Object.values(map).sort((a, b) => b.count - a.count);
}

function buildGroupReportData(field) {
  const map = {};
  state.invitations
    .filter((i) => i.status !== "Cancelled")
    .forEach((inv) => {
      const key = inv[field] || "Unspecified";
      if (!map[key]) map[key] = { label: key, total: 0, distributed: 0, pending: 0, revisit: 0, guests: 0 };
      map[key].total++;
      map[key].guests += Number(inv.headCount) || 1;
      if (inv.status === "Distributed") map[key].distributed++;
      else if (inv.status === "Revisit Required") map[key].revisit++;
      else map[key].pending++;
    });
  return Object.values(map).sort((a, b) => b.total - a.total);
}

function buildDailyReportData() {
  const map = {};
  state.invitations.forEach((inv) => {
    if (inv.status === "Distributed" && inv.distributedAt) {
      const d = inv.distributedAt.toDate ? inv.distributedAt.toDate() : new Date(inv.distributedAt);
      const dayKey = d.toISOString().slice(0, 10);
      if (!map[dayKey]) map[dayKey] = { date: dayKey, count: 0, guests: 0 };
      map[dayKey].count++;
      map[dayKey].guests += Number(inv.headCount) || 1;
    }
  });
  return Object.values(map).sort((a, b) => b.date.localeCompare(a.date));
}

function renderReports() {
  const uData = buildUserReportData();
  if (byId("reportUserTable")) {
    byId("reportUserTable").innerHTML = uData.length
      ? `<table class="table table-sm table-striped mb-0"><thead><tr><th>User</th><th>Delivered</th><th>Guests Covered</th></tr></thead><tbody>` +
        uData.map((r) => `<tr><td class="fw-semibold">${escapeHtml(r.user)}</td><td>${r.count}</td><td>${r.guests}</td></tr>`).join("") +
        `</tbody></table>`
      : `<div class="text-muted small">No distributions recorded yet.</div>`;
  }

  const dData = buildDailyReportData();
  if (byId("reportDailyTable")) {
    byId("reportDailyTable").innerHTML = dData.length
      ? `<table class="table table-sm table-striped mb-0"><thead><tr><th>Date</th><th>Delivered</th><th>Guests</th></tr></thead><tbody>` +
        dData.map((r) => `<tr><td class="fw-semibold">${r.date}</td><td>${r.count}</td><td>${r.guests}</td></tr>`).join("") +
        `</tbody></table>`
      : `<div class="text-muted small">No daily activity yet.</div>`;
  }

  const aData = buildGroupReportData("area");
  if (byId("reportAreaTable")) {
    byId("reportAreaTable").innerHTML = aData.length
      ? `<table class="table table-sm table-striped mb-0"><thead><tr><th>Area</th><th>Total</th><th>Done</th><th>Pending</th><th>Revisit</th></tr></thead><tbody>` +
        aData
          .map(
            (r) =>
              `<tr><td class="fw-semibold">${escapeHtml(r.label)}</td><td>${r.total}</td><td class="text-success">${
                r.distributed
              }</td><td class="text-warning">${r.pending}</td><td class="text-danger">${r.revisit}</td></tr>`
          )
          .join("") +
        `</tbody></table>`
      : `<div class="text-muted small">No area records.</div>`;
  }

  const distData = buildGroupReportData("district");
  if (byId("reportDistrictTable")) {
    byId("reportDistrictTable").innerHTML = distData.length
      ? `<table class="table table-sm table-striped mb-0"><thead><tr><th>District</th><th>Total</th><th>Done</th><th>Pending</th></tr></thead><tbody>` +
        distData
          .map(
            (r) =>
              `<tr><td class="fw-semibold">${escapeHtml(r.label)}</td><td>${r.total}</td><td class="text-success">${
                r.distributed
              }</td><td class="text-warning">${r.pending}</td></tr>`
          )
          .join("") +
        `</tbody></table>`
      : `<div class="text-muted small">No district records.</div>`;
  }

  if (byId("reportHistoryTable")) {
    byId("reportHistoryTable").innerHTML = state.logs.length
      ? `<table class="table table-sm align-middle mb-0"><thead><tr><th>Time</th><th>Invitee</th><th>Change</th><th>By</th><th>Remarks</th></tr></thead><tbody>` +
        state.logs
          .slice(0, 50)
          .map(
            (l) => `
        <tr>
          <td class="small text-muted">${formatDateTime(l.timestamp)}</td>
          <td class="fw-semibold">${escapeHtml(l.contactName)}</td>
          <td><span class="badge bg-light text-dark border">${escapeHtml(l.previousStatus)} → ${escapeHtml(l.newStatus)}</span></td>
          <td>${escapeHtml(l.updatedBy)}</td>
          <td class="small">${escapeHtml(l.remarks)}</td>
        </tr>
      `
          )
          .join("") +
        `</tbody></table>`
      : `<div class="text-muted small">No status changes logged yet.</div>`;
  }
}

// ============================================================================
// 8. EXCEL EXPORTS & ADMIN USERS TABLE
// ============================================================================

function downloadExcelSheet(rows, sheetName, fileNamePrefix) {
  if (!rows || rows.length === 0) {
    showToast("No records available to export.", "warning");
    return;
  }
  const ev = state.events.find((e) => e.id === state.activeEventId);
  const evSlug = (ev?.name || "event").replace(/[^a-z0-9]/gi, "_");
  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, sheetName);
  XLSX.writeFile(wb, `${fileNamePrefix}_${evSlug}_${new Date().toISOString().slice(0, 10)}.xlsx`);
  showToast("Excel exported!");
}

function mapInvitationsForExport(list) {
  return list.map((i) => ({
    Name: i.name,
    Area: i.area || "",
    District: i.district || "",
    HeadCount: i.headCount || 1,
    Phone: i.phone || "",
    Status: i.status,
    DistributedBy: i.distributedBy || "",
    DistributedAt: formatDateTime(i.distributedAt),
    Address: i.address || "",
    GoogleMapsLink: buildGoogleMapsHref(i) || "",
    Remarks: i.remarks || "",
    Notes: i.notes || ""
  }));
}

async function applyPersonalPinChange(pin, enabled) {
  setLoading(true, "Updating security PIN...");
  try {
    await updatePassword(auth.currentUser, buildAuthPassword(enabled ? pin : null));
    await updateDoc(doc(db, "users", state.currentUser.uid), {
      pinEnabled: enabled,
      pinResetPending: false
    });
    state.currentUser.pinEnabled = enabled;
    await loadUsersList();
    renderAdminUsersTable();
    showToast(enabled ? "4-digit PIN updated & enabled!" : "PIN disabled for your profile.");
  } catch (err) {
    console.error(err);
    showToast("Could not update PIN (try signing out and back in first): " + err.message, "error");
  } finally {
    setLoading(false);
  }
}

function renderAdminUsersTable() {
  const container = byId("adminUsersTable");
  if (!container || state.currentUser?.role !== "admin") return;

  container.innerHTML = `
    <table class="table align-middle mb-0">
      <thead>
        <tr>
          <th>Name</th>
          <th>Relationship</th>
          <th>Role</th>
          <th>PIN Status</th>
          <th class="text-end">Admin Actions</th>
        </tr>
      </thead>
      <tbody>
        ${state.users
          .map(
            (u) => `
          <tr>
            <td class="fw-semibold">${escapeHtml(u.displayName)}</td>
            <td>${escapeHtml(u.relationship || "—")}</td>
            <td><span class="badge ${u.role === "admin" ? "bg-primary" : "bg-secondary"}">${u.role}</span></td>
            <td>${u.pinEnabled ? `<span class="text-success fw-semibold">Enabled</span>` : `<span class="text-muted">Disabled</span>`}</td>
            <td class="text-end">
              ${
                u.pinEnabled
                  ? `<button class="btn btn-outline-warning btn-sm reset-user-pin-btn" data-uid="${u.uid}" data-name="${escapeHtml(
                      u.displayName
                    )}">Reset / Disable PIN</button>`
                  : `<span class="small text-muted">No PIN</span>`
              }
            </td>
          </tr>
        `
          )
          .join("")}
      </tbody>
    </table>
  `;

  container.querySelectorAll(".reset-user-pin-btn").forEach((btn) => {
    btn.addEventListener("click", async () => {
      if (!confirm(`Disable/reset PIN for ${btn.dataset.name}? They will be able to sign in directly and set a new PIN.`)) return;
      await updateDoc(doc(db, "users", btn.dataset.uid), {
        pinEnabled: false,
        pinResetPending: true
      });
      await loadUsersList();
      renderAdminUsersTable();
      showToast(`PIN disabled for ${btn.dataset.name}`);
    });
  });
}

// ============================================================================
// 9. BIND ALL UI EVENTS SAFELY & START APP
// ============================================================================

function bindAllEvents() {
  // Navigation links
  document.querySelectorAll("[data-nav]").forEach((el) => {
    el.addEventListener("click", (e) => {
      e.preventDefault();
      navigateTo(el.dataset.nav);
    });
  });

  // Initial Setup Form
  on("setupForm", "submit", async (e) => {
    e.preventDefault();
    const familyTitle = byId("setupFamilyName").value.trim();
    const adminName = byId("setupAdminName").value.trim();
    const phone = byId("setupAdminPhone").value.trim();
    const relationship = byId("setupAdminRel").value.trim();
    const pin = byId("setupAdminPin").value.trim();
    const firstEventName = byId("setupFirstEvent").value.trim();

    if (pin && !/^\d{4}$/.test(pin)) {
      showToast("PIN must be exactly 4 digits or left blank.", "error");
      return;
    }

    setLoading(true, "Creating family workspace...");
    try {
      const email = buildAuthEmail(adminName);
      const password = buildAuthPassword(pin);
      const cred = await createUserWithEmailAndPassword(auth, email, password);
      const uid = cred.user.uid;

      await setDoc(doc(db, "config", "app"), {
        initialized: true,
        familyTitle,
        createdAt: serverTimestamp()
      });

      await setDoc(doc(db, "users", uid), {
        displayName: adminName,
        phone,
        relationship,
        role: "admin",
        pinEnabled: Boolean(pin),
        pinResetPending: false,
        active: true,
        authEmail: email,
        createdAt: serverTimestamp()
      });

      const eventRef = await addDoc(collection(db, "events"), {
        name: firstEventName,
        type: "Wedding",
        eventDate: new Date().toISOString().slice(0, 10),
        status: "active",
        createdBy: adminName,
        createdAt: serverTimestamp()
      });

      localStorage.setItem("invitetrack_active_event", eventRef.id);
      state.appConfig = { initialized: true, familyTitle };
      await loadUsersList();
      state.currentUser = {
        uid,
        displayName: adminName,
        phone,
        relationship,
        role: "admin",
        pinEnabled: Boolean(pin),
        active: true,
        authEmail: email
      };
      await enterMainApp();
      showToast("Workspace ready!");
    } catch (err) {
      console.error(err);
      setLoading(false);
      showToast("Setup failed: " + err.message, "error");
    }
  });

  // PIN Login
  on("cancelPinBtn", "click", () => {
    state.pendingPinUser = null;
    byId("pinPromptBox")?.classList.add("d-none");
    byId("userCardsGrid")?.classList.remove("d-none");
  });

  on("pinLoginForm", "submit", async (e) => {
    e.preventDefault();
    if (!state.pendingPinUser) return;
    const pin = byId("pinLoginInput").value.trim();
    setLoading(true, "Verifying PIN...");
    try {
      await signInWithEmailAndPassword(auth, state.pendingPinUser.authEmail, buildAuthPassword(pin));
      byId("pinPromptBox")?.classList.add("d-none");
      byId("userCardsGrid")?.classList.remove("d-none");
    } catch (err) {
      setLoading(false);
      byId("pinLoginError")?.classList.remove("d-none");
      byId("pinLoginInput").value = "";
      byId("pinLoginInput").focus();
    }
  });

  on("switchUserBtn", "click", async () => {
    cleanupListeners();
    await signOut(auth);
    state.currentUser = null;
    await loadUsersList();
    showScreen("loginScreen");
  });

  // Event Management
  on("activeEventSelector", "change", (e) => {
    state.activeEventId = e.target.value;
    localStorage.setItem("invitetrack_active_event", state.activeEventId);
    subscribeEventData(state.activeEventId);
    showToast("Switched event");
  });

  on("openCreateEventModalBtn", "click", () => {
    byId("editEventId").value = "";
    byId("eventModalTitle").textContent = "Create New Family Event";
    byId("eventNameInput").value = "";
    byId("eventTypeInput").value = "Wedding";
    byId("eventDateInput").value = "";
    byId("copyContactsOptionBox")?.classList.remove("d-none");
    if (byId("importExistingContactsCheck")) byId("importExistingContactsCheck").checked = false;
    eventModal?.show();
  });

  on("eventForm", "submit", async (e) => {
    e.preventDefault();
    const editId = byId("editEventId").value;
    const name = byId("eventNameInput").value.trim();
    const type = byId("eventTypeInput").value;
    const eventDate = byId("eventDateInput").value;
    const copyContacts = byId("importExistingContactsCheck")?.checked || false;

    setLoading(true, "Saving event...");
    try {
      if (editId) {
        await updateDoc(doc(db, "events", editId), { name, type, eventDate });
        showToast("Event updated");
      } else {
        const ref = await addDoc(collection(db, "events"), {
          name,
          type,
          eventDate,
          status: "active",
          createdBy: state.currentUser.displayName,
          createdAt: serverTimestamp()
        });

        if (copyContacts && state.contacts.length > 0) {
          const batch = writeBatch(db);
          state.contacts.forEach((c) => {
            const invRef = doc(db, "invitations", `${ref.id}_${c.id}`);
            batch.set(invRef, {
              eventId: ref.id,
              contactId: c.id,
              name: c.name,
              nameLower: c.nameLower || c.name.toLowerCase(),
              area: c.area || "",
              district: c.district || "",
              phone: c.phone || "",
              headCount: Number(c.defaultHeadCount) || 1,
              address: c.address || "",
              mapsUrl: c.mapsUrl || "",
              lat: c.lat ?? null,
              lng: c.lng ?? null,
              notes: c.notes || "",
              status: "Pending",
              distributedBy: null,
              distributedAt: null,
              remarks: "",
              createdBy: state.currentUser.displayName,
              createdAt: serverTimestamp(),
              lastUpdatedBy: state.currentUser.displayName,
              lastUpdatedAt: serverTimestamp()
            });
          });
          await batch.commit();
        }

        state.activeEventId = ref.id;
        localStorage.setItem("invitetrack_active_event", ref.id);
        showToast("Event created!");
      }
      eventModal?.hide();
    } catch (err) {
      showToast("Error saving event: " + err.message, "error");
    } finally {
      setLoading(false);
    }
  });

  // Invitee Form & Geolocation
  on("previewMapsUrlBtn", "click", () => {
    const url = byId("invMapsUrl").value.trim();
    if (!url) return showToast("Paste a Google Maps link first", "warning");
    window.open(url, "_blank", "noopener");
  });

  on("captureGpsBtn", "click", () => {
    if (!navigator.geolocation) {
      showToast("Geolocation is not supported by your browser.", "error");
      return;
    }
    const btn = byId("captureGpsBtn");
    btn.disabled = true;
    btn.innerHTML = `<span class="spinner-border spinner-border-sm me-1"></span>Capturing GPS...`;

    navigator.geolocation.getCurrentPosition(
      (pos) => {
        const lat = Number(pos.coords.latitude.toFixed(6));
        const lng = Number(pos.coords.longitude.toFixed(6));
        byId("invLat").value = lat;
        byId("invLng").value = lng;
        byId("capturedGpsLabel").textContent = `Saved: ${lat}, ${lng} (by ${state.currentUser.displayName})`;
        byId("clearGpsBtn")?.classList.remove("d-none");
        btn.disabled = false;
        btn.innerHTML = `<i class="bi bi-check-circle me-1"></i>Location Captured`;
        showToast("Current GPS location captured!");
      },
      (err) => {
        btn.disabled = false;
        btn.innerHTML = `<i class="bi bi-crosshair me-1"></i>Capture My Current Location`;
        showToast("Could not get location: " + err.message, "error");
      },
      { enableHighAccuracy: true, timeout: 12000, maximumAge: 0 }
    );
  });

  on("clearGpsBtn", "click", () => {
    byId("invLat").value = "";
    byId("invLng").value = "";
    byId("capturedGpsLabel").textContent = "No GPS coordinates saved";
    byId("clearGpsBtn")?.classList.add("d-none");
  });

  on("resetInviteeFormBtn", "click", resetInviteeForm);

  on("inviteeForm", "submit", async (e) => {
    e.preventDefault();
    if (!state.activeEventId) {
      showToast("Please create or select an event first.", "error");
      return;
    }

    const editInvId = byId("editInvitationId").value;
    const editContactId = byId("editContactId").value;
    const name = byId("invName").value.trim();
    const nameLower = name.toLowerCase();
    const headCount = Math.max(1, parseInt(byId("invHeadCount").value, 10) || 1);
    const phone = byId("invPhone").value.trim();
    const area = byId("invArea").value.trim();
    const district = byId("invDistrict").value.trim();
    const address = byId("invAddress").value.trim();
    const mapsUrl = byId("invMapsUrl").value.trim();
    const notes = byId("invNotes").value.trim();
    const latRaw = byId("invLat").value;
    const lngRaw = byId("invLng").value;
    const lat = latRaw !== "" ? parseFloat(latRaw) : null;
    const lng = lngRaw !== "" ? parseFloat(lngRaw) : null;

    if (!editInvId) {
      const duplicate = state.invitations.find(
        (inv) => inv.nameLower === nameLower || (phone && inv.phone && inv.phone === phone)
      );
      if (duplicate) {
        const proceed = confirm(
          `Possible duplicate found in this event:\n\n` +
            `Name: ${duplicate.name}\nArea: ${duplicate.area || "N/A"}\nPhone: ${duplicate.phone || "N/A"}\n\n` +
            `Click OK to add anyway as a separate household, or Cancel to go back.`
        );
        if (!proceed) return;
      }
    }

    setLoading(true, "Saving invitee...");
    try {
      const actor = state.currentUser.displayName;
      const locationMeta =
        lat !== null
          ? {
              lat,
              lng,
              locationCapturedBy: actor,
              locationCapturedAt: serverTimestamp()
            }
          : { lat: null, lng: null };

      if (editInvId) {
        await updateDoc(doc(db, "invitations", editInvId), {
          name,
          nameLower,
          headCount,
          phone,
          area,
          district,
          address,
          mapsUrl,
          notes,
          ...locationMeta,
          lastUpdatedBy: actor,
          lastUpdatedAt: serverTimestamp()
        });

        if (editContactId) {
          await updateDoc(doc(db, "contacts", editContactId), {
            name,
            nameLower,
            defaultHeadCount: headCount,
            phone,
            area,
            district,
            address,
            mapsUrl,
            notes,
            ...locationMeta,
            updatedAt: serverTimestamp()
          });
        }
        showToast("Invitee updated!");
      } else {
        const contactRef = await addDoc(collection(db, "contacts"), {
          name,
          nameLower,
          defaultHeadCount: headCount,
          phone,
          area,
          district,
          address,
          mapsUrl,
          notes,
          ...locationMeta,
          createdBy: actor,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp()
        });

        const invRef = doc(db, "invitations", `${state.activeEventId}_${contactRef.id}`);
        await setDoc(invRef, {
          eventId: state.activeEventId,
          contactId: contactRef.id,
          name,
          nameLower,
          headCount,
          phone,
          area,
          district,
          address,
          mapsUrl,
          notes,
          ...locationMeta,
          status: "Pending",
          distributedBy: null,
          distributedAt: null,
          remarks: "",
          createdBy: actor,
          createdAt: serverTimestamp(),
          lastUpdatedBy: actor,
          lastUpdatedAt: serverTimestamp()
        });
        showToast(`${name} added to event!`);
      }

      resetInviteeForm();
      navigateTo("invitations");
    } catch (err) {
      console.error(err);
      showToast("Failed to save: " + err.message, "error");
    } finally {
      setLoading(false);
    }
  });

  // Sample Excel Template Download
  on("downloadSampleExcelBtn", "click", () => {
    const sampleRows = [
      {
        Name: "Ramesh Kumar & Family",
        Area: "Indiranagar",
        District: "Bengaluru",
        HeadCount: 4,
        PhoneNumber: "9876543210"
      },
      {
        Name: "Suresh Sharma",
        Area: "Jayanagar",
        District: "Bengaluru",
        HeadCount: 2,
        PhoneNumber: "9123456780"
      }
    ];
    const ws = XLSX.utils.json_to_sheet(sampleRows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Invitees");
    XLSX.writeFile(wb, "InviteTrack_Sample_Template.xlsx");
    showToast("Sample template downloaded!");
  });

  // Excel / CSV Upload
  on("excelFileInput", "change", handleExcelSelect);
  on("previewExcelBtn", "click", () => {
  const input = byId("excelFileInput");
  if (!input?.files?.length) return showToast("Please choose an Excel or CSV file first.", "warning");
  handleExcelSelect({ target: input });
});
  on("excelSkipHeader", "change", () => {
    const input = byId("excelFileInput");
    if (input?.files?.length) handleExcelSelect({ target: input });
  });

  on("confirmExcelImportBtn", "click", async () => {
    if (!state.activeEventId) return showToast("Select an active event first.", "error");
    if (state.parsedExcelRows.length === 0) return showToast("No valid rows to import.", "warning");

    const strategy = byId("duplicateStrategy")?.value || "skip";
    const fileName = byId("excelFileInput")?.files?.[0]?.name || "upload.xlsx";
    const actor = state.currentUser.displayName;

    setLoading(true, "Importing invitees...");
    try {
      let importedCount = 0;
      let updatedCount = 0;
      let skippedCount = 0;

      const chunks = [];
      for (let i = 0; i < state.parsedExcelRows.length; i += 200) {
        chunks.push(state.parsedExcelRows.slice(i, i + 200));
      }

      for (const chunk of chunks) {
        const batch = writeBatch(db);
        for (const row of chunk) {
          const existingInv = state.invitations.find(
            (inv) => inv.nameLower === row.name.toLowerCase() || (row.phone && inv.phone && inv.phone === row.phone)
          );

          if (existingInv) {
            if (strategy === "skip") {
              skippedCount++;
              continue;
            }
            if (strategy === "update") {
              batch.update(doc(db, "invitations", existingInv.id), {
                area: row.area || existingInv.area,
                district: row.district || existingInv.district,
                headCount: row.headCount || existingInv.headCount,
                phone: row.phone || existingInv.phone,
                lastUpdatedBy: actor,
                lastUpdatedAt: serverTimestamp()
              });
              if (existingInv.contactId) {
                batch.update(doc(db, "contacts", existingInv.contactId), {
                  area: row.area || existingInv.area,
                  district: row.district || existingInv.district,
                  defaultHeadCount: row.headCount || existingInv.headCount,
                  phone: row.phone || existingInv.phone,
                  updatedAt: serverTimestamp()
                });
              }
              updatedCount++;
              continue;
            }
          }

          const contactRef = doc(collection(db, "contacts"));
          batch.set(contactRef, {
            name: row.name,
            nameLower: row.name.toLowerCase(),
            area: row.area,
            district: row.district,
            defaultHeadCount: row.headCount,
            phone: row.phone,
            address: "",
            mapsUrl: "",
            lat: null,
            lng: null,
            notes: "",
            createdBy: actor,
            createdAt: serverTimestamp(),
            updatedAt: serverTimestamp()
          });

          const invRef = doc(db, "invitations", `${state.activeEventId}_${contactRef.id}`);
          batch.set(invRef, {
            eventId: state.activeEventId,
            contactId: contactRef.id,
            name: row.name,
            nameLower: row.name.toLowerCase(),
            area: row.area,
            district: row.district,
            headCount: row.headCount,
            phone: row.phone,
            address: "",
            mapsUrl: "",
            lat: null,
            lng: null,
            notes: "",
            status: "Pending",
            distributedBy: null,
            distributedAt: null,
            remarks: "",
            createdBy: actor,
            createdAt: serverTimestamp(),
            lastUpdatedBy: actor,
            lastUpdatedAt: serverTimestamp()
          });
          importedCount++;
        }
        await batch.commit();
      }

      await addDoc(collection(db, "importBatches"), {
        eventId: state.activeEventId,
        fileName,
        importedCount,
        updatedCount,
        skippedCount,
        uploadedBy: actor,
        uploadedAt: serverTimestamp()
      });

      byId("excelPreviewCard")?.classList.add("d-none");
      if (byId("excelFileInput")) byId("excelFileInput").value = "";
      state.parsedExcelRows = [];
      showToast(`Imported: ${importedCount}, Updated: ${updatedCount}, Skipped: ${skippedCount}`);
      navigateTo("invitations");
    } catch (err) {
      console.error(err);
      showToast("Import failed: " + err.message, "error");
    } finally {
      setLoading(false);
    }
  });

  // Search & Filters
  ["searchInput", "filterStatus", "filterArea", "filterDistrict", "filterUser", "sortBy"].forEach((id) => {
    on(id, "input", renderInvitationsList);
    on(id, "change", renderInvitationsList);
  });

  on("clearSearchBtn", "click", () => {
    if (byId("searchInput")) byId("searchInput").value = "";
    renderInvitationsList();
  });

  // Status Modal Save
  on("saveStatusBtn", "click", async () => {
    const invId = byId("statusInvId").value;
    const newStatus = byId("statusSelect").value;
    const remarks = byId("statusRemarks").value.trim();
    statusModal?.hide();
    await updateInvitationStatus(invId, newStatus, remarks);
  });

  // Excel Exports
  on("exportAllBtn", "click", () => {
    downloadExcelSheet(mapInvitationsForExport(state.invitations), "All Invitations", "InviteTrack_All");
  });

  on("exportPendingBtn", "click", () => {
    const pending = state.invitations.filter((i) => i.status === "Pending" || i.status === "Revisit Required");
    downloadExcelSheet(mapInvitationsForExport(pending), "Pending Invitations", "InviteTrack_Pending");
  });

  on("exportDistributedBtn", "click", () => {
    const dist = state.invitations.filter((i) => i.status === "Distributed");
    downloadExcelSheet(mapInvitationsForExport(dist), "Distributed", "InviteTrack_Distributed");
  });

  on("exportAreaBtn", "click", () => {
    const areaRows = buildGroupReportData("area").map((a) => ({
      Area: a.label,
      TotalInvitations: a.total,
      Distributed: a.distributed,
      Pending: a.pending,
      RevisitRequired: a.revisit,
      TotalGuests: a.guests
    }));
    downloadExcelSheet(areaRows, "Area Report", "InviteTrack_AreaReport");
  });

  on("exportHistoryBtn", "click", () => {
    const logRows = state.logs.map((l) => ({
      Timestamp: formatDateTime(l.timestamp),
      Invitee: l.contactName,
      Area: l.area || "",
      FromStatus: l.previousStatus,
      ToStatus: l.newStatus,
      UpdatedBy: l.updatedBy,
      Remarks: l.remarks || ""
    }));
    downloadExcelSheet(logRows, "Distribution History", "InviteTrack_History");
  });

  // Admin JSON Backup & Restore
  on("downloadJsonBackupBtn", "click", async () => {
    setLoading(true, "Preparing full backup...");
    try {
      const [usersSnap, eventsSnap, contactsSnap, invSnap] = await Promise.all([
        getDocs(collection(db, "users")),
        getDocs(collection(db, "events")),
        getDocs(collection(db, "contacts")),
        getDocs(collection(db, "invitations"))
      ]);

      const backup = {
        exportedAt: new Date().toISOString(),
        users: usersSnap.docs.map((d) => ({ id: d.id, ...d.data() })),
        events: eventsSnap.docs.map((d) => ({ id: d.id, ...d.data() })),
        contacts: contactsSnap.docs.map((d) => ({ id: d.id, ...d.data() })),
        invitations: invSnap.docs.map((d) => ({ id: d.id, ...d.data() }))
      };

      const blob = new Blob([JSON.stringify(backup, null, 2)], { type: "application/json" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `InviteTrack_Backup_${new Date().toISOString().slice(0, 10)}.json`;
      a.click();
      URL.revokeObjectURL(url);
      showToast("Backup downloaded!");
    } catch (err) {
      showToast("Backup error: " + err.message, "error");
    } finally {
      setLoading(false);
    }
  });

  on("restoreJsonInput", "change", async (e) => {
    const file = e.target?.files?.[0];
    if (!file) return;
    if (!confirm("Restore records from this backup file? Existing records with matching IDs will be merged.")) return;

    setLoading(true, "Restoring backup...");
    try {
      const text = await file.text();
      const data = JSON.parse(text);
      const ops = [];

      (data.events || []).forEach((ev) => {
        const { id, ...rest } = ev;
        ops.push({ ref: doc(db, "events", id), data: rest });
      });
      (data.contacts || []).forEach((c) => {
        const { id, ...rest } = c;
        ops.push({ ref: doc(db, "contacts", id), data: rest });
      });
      (data.invitations || []).forEach((inv) => {
        const { id, ...rest } = inv;
        ops.push({ ref: doc(db, "invitations", id), data: rest });
      });

      for (let i = 0; i < ops.length; i += 200) {
        const batch = writeBatch(db);
        ops.slice(i, i + 200).forEach((op) => batch.set(op.ref, op.data, { merge: true }));
        await batch.commit();
      }
      showToast(`Restored ${ops.length} records!`);
    } catch (err) {
      showToast("Restore failed: " + err.message, "error");
    } finally {
      e.target.value = "";
      setLoading(false);
    }
  });

  // Personal PIN Settings
  on("myPinToggle", "change", async (e) => {
    const enable = e.target.checked;
    if (enable) {
      const pin = prompt("Enter a new 4-digit PIN to enable PIN protection:");
      if (!pin || !/^\d{4}$/.test(pin)) {
        e.target.checked = false;
        showToast("Valid 4-digit PIN required to enable.", "warning");
        return;
      }
      await applyPersonalPinChange(pin, true);
    } else {
      if (!confirm("Disable your 4-digit PIN and allow one-tap login?")) {
        e.target.checked = true;
        return;
      }
      await applyPersonalPinChange(null, false);
    }
  });

  on("changeMyPinForm", "submit", async (e) => {
    e.preventDefault();
    const pin = byId("newMyPinInput").value.trim();
    if (!/^\d{4}$/.test(pin)) {
      showToast("Please enter exactly 4 digits.", "error");
      return;
    }
    await applyPersonalPinChange(pin, true);
    byId("newMyPinInput").value = "";
    if (byId("myPinToggle")) byId("myPinToggle").checked = true;
  });

  // Admin: Create Family Member
  on("createUserForm", "submit", async (e) => {
    e.preventDefault();
    const displayName = byId("newUserName").value.trim();
    const phone = byId("newUserPhone").value.trim();
    const relationship = byId("newUserRel").value.trim();
    const role = byId("newUserRole").value;
    const pin = byId("newUserPin").value.trim();

    if (pin && !/^\d{4}$/.test(pin)) {
      showToast("PIN must be 4 digits or left blank.", "error");
      return;
    }

    setLoading(true, "Creating family account...");
    try {
      const email = buildAuthEmail(displayName);
      const cred = await createUserWithEmailAndPassword(secondaryAuth, email, buildAuthPassword(pin));
      const newUid = cred.user.uid;
      await signOut(secondaryAuth);

      await setDoc(doc(db, "users", newUid), {
        displayName,
        phone,
        relationship,
        role,
        pinEnabled: Boolean(pin),
        pinResetPending: false,
        active: true,
        authEmail: email,
        createdAt: serverTimestamp()
      });

      byId("createUserForm")?.reset();
      createUserModal?.hide();
      await loadUsersList();
      renderAdminUsersTable();
      showToast(`${displayName} added to family!`);
    } catch (err) {
      console.error(err);
      showToast("Error creating user: " + err.message, "error");
    } finally {
      setLoading(false);
    }
  });
}

// Start safely after DOM is parsed
if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", () => {
    initBootstrapWidgets();
    bindAllEvents();
    bootApp();
  });
} else {
  initBootstrapWidgets();
  bindAllEvents();
  bootApp();
}
