(function () {
  const token = new URLSearchParams(window.location.search).get("token") || "";
  const apiHeaders = { "Content-Type": "application/json" };
  if (token) apiHeaders["X-Access-Token"] = token;

  let dashboard = null;
  let modalMode = null;
  let modalRoomId = null;

  const $ = (sel) => document.querySelector(sel);
  const toast = $("#toast");

  function apiUrl(path) {
    const sep = path.includes("?") ? "&" : "?";
    return token ? `${path}${sep}token=${encodeURIComponent(token)}` : path;
  }

  function showToast(msg) {
    toast.textContent = msg;
    toast.classList.add("show");
    setTimeout(() => toast.classList.remove("show"), 2200);
  }

  function statusLabel(status) {
    if (status === "ok") return "Up to date";
    if (status === "due") return "Due soon";
    if (status === "overdue") return "Overdue";
    return "No record";
  }

  function badgeClass(status) {
    return `badge ${status || "unknown"}`;
  }

  function formatDays(days) {
    if (days === null || days === undefined) return "Never logged";
    if (days === 0) return "Today";
    if (days === 1) return "Yesterday";
    return `${days} days ago`;
  }

  function todayInput() {
    return new Date().toISOString().slice(0, 10);
  }

  async function fetchDashboard() {
    const res = await fetch(apiUrl("/api/dashboard"), { headers: apiHeaders });
    if (!res.ok) throw new Error("Failed to load dashboard");
    dashboard = await res.json();
    render();
  }

  function renderPriority() {
    const el = $("#priority-cards");
    if (!dashboard) return;
    const items = [];

    if (dashboard.toilet.status !== "ok") {
      items.push({
        icon: "🚽",
        title: "Toilet cleaning",
        meta: `Last: ${formatDays(dashboard.toilet.days_since)} · every ${dashboard.toilet.interval_days}d`,
        status: dashboard.toilet.status,
        panel: "toilet",
      });
    }

    if (dashboard.electricity.status !== "ok") {
      const due = dashboard.electricity.days_until_due;
      let meta = `Last paid: ${formatDays(dashboard.electricity.days_since)}`;
      if (due !== null && due !== undefined) {
        meta += due < 0 ? ` · ${Math.abs(due)}d overdue` : ` · due in ${due}d`;
      }
      items.push({
        icon: "⚡",
        title: "Electricity",
        meta,
        status: dashboard.electricity.status,
        panel: "electricity",
      });
    }

    const overdueRooms = dashboard.rooms.filter((r) => r.status === "overdue" || r.status === "due");
    overdueRooms.slice(0, 2).forEach((room) => {
      items.push({
        icon: room.icon,
        title: room.name,
        meta: `Last activity: ${formatDays(room.days_since)}`,
        status: room.status,
        roomId: room.id,
      });
    });

    if (!items.length) {
      el.innerHTML = `<div class="feature-card"><div class="feature-icon">✅</div><div class="feature-body"><div class="feature-title">All caught up</div><div class="feature-meta">Rooms, toilet, and electricity are on track.</div></div></div>`;
      return;
    }

    el.innerHTML = items
      .map(
        (item) => `
      <div class="feature-card" data-panel="${item.panel || ""}" data-room="${item.roomId || ""}">
        <div class="feature-icon">${item.icon}</div>
        <div class="feature-body">
          <div class="feature-title">${item.title}</div>
          <div class="feature-meta">${item.meta}</div>
          <span class="${badgeClass(item.status)}">${statusLabel(item.status)}</span>
        </div>
      </div>`
      )
      .join("");

    el.querySelectorAll(".feature-card").forEach((card) => {
      card.addEventListener("click", () => {
        if (card.dataset.panel) switchPanel(card.dataset.panel);
        if (card.dataset.room) openRoomModal(Number(card.dataset.room));
      });
    });
  }

  function renderRooms() {
    const grid = $("#room-grid");
    if (!dashboard) return;
    grid.innerHTML = dashboard.rooms
      .map((room) => {
        const last = room.last_activity;
        const meta = last
          ? `${last.type_label || last.type} · ${formatDays(room.days_since)}`
          : "Tap to log first activity";
        return `
        <div class="room-card" data-room-id="${room.id}">
          <div class="room-icon">${room.icon}</div>
          <div class="room-name">${room.name}</div>
          <div class="room-meta">${meta}</div>
          <span class="${badgeClass(room.status)}">${statusLabel(room.status)}</span>
        </div>`;
      })
      .join("");

    grid.querySelectorAll(".room-card").forEach((card) => {
      card.addEventListener("click", () => openRoomModal(Number(card.dataset.roomId)));
    });
  }

  function renderToilet() {
    const detail = $("#toilet-detail");
    const history = $("#toilet-history");
    if (!dashboard) return;
    const t = dashboard.toilet;
    const last = t.last_cleaning;
    detail.innerHTML = `
      <div class="feature-card" style="cursor:default">
        <div class="feature-icon">🚽</div>
        <div class="feature-body">
          <div class="feature-title">Toilet cleaning</div>
          <div class="feature-meta">Clean every ${t.interval_days} days</div>
          <div class="feature-meta" style="margin-top:8px">
            ${last ? `Last: ${last.cleaned_at} by ${last.cleaned_by || "—"}` : "No cleaning logged yet"}
          </div>
          ${t.next_due ? `<div class="feature-meta">Next due: ${t.next_due}</div>` : ""}
          <span class="${badgeClass(t.status)}">${statusLabel(t.status)}</span>
        </div>
      </div>`;

    fetch(apiUrl("/api/toilet/history"), { headers: apiHeaders })
      .then((r) => r.json())
      .then((data) => {
        history.innerHTML = (data.history || [])
          .map(
            (row) => `
          <li>
            <strong>${row.cleaned_at.slice(0, 10)} · ${row.cleaned_by || "Unknown"}</strong>
            <span>${row.notes || "No notes"}</span>
          </li>`
          )
          .join("") || "<li>No history yet</li>";
      });
  }

  function renderElectricity() {
    const detail = $("#electricity-detail");
    const history = $("#electricity-history");
    if (!dashboard) return;
    const e = dashboard.electricity;
    const last = e.last_payment;
    detail.innerHTML = `
      <div class="feature-card" style="cursor:default">
        <div class="feature-icon">⚡</div>
        <div class="feature-body">
          <div class="feature-title">Electricity payments</div>
          ${last ? `<div class="feature-amount">${Number(last.amount).toLocaleString()} TZS</div>` : ""}
          <div class="feature-meta">
            ${last ? `Paid ${last.paid_at} by ${last.paid_by || "—"}` : "No payment logged yet"}
          </div>
          ${e.next_due ? `<div class="feature-meta">Next due: ${e.next_due}</div>` : ""}
          <span class="${badgeClass(e.status)}">${statusLabel(e.status)}</span>
        </div>
      </div>`;

    fetch(apiUrl("/api/electricity/history"), { headers: apiHeaders })
      .then((r) => r.json())
      .then((data) => {
        history.innerHTML = (data.history || [])
          .map(
            (row) => `
          <li>
            <strong>${row.paid_at.slice(0, 10)} · ${Number(row.amount).toLocaleString()} TZS</strong>
            <span>${row.paid_by || "Unknown"}${row.units_kwh ? ` · ${row.units_kwh} kWh` : ""}${row.notes ? ` · ${row.notes}` : ""}</span>
          </li>`
          )
          .join("") || "<li>No history yet</li>";
      });
  }

  function render() {
    $("#today-label").textContent = new Date(dashboard.today).toLocaleDateString(undefined, {
      weekday: "long",
      year: "numeric",
      month: "long",
      day: "numeric",
    });
    renderPriority();
    renderRooms();
    renderToilet();
    renderElectricity();
  }

  function switchPanel(name) {
    document.querySelectorAll(".panel").forEach((p) => p.classList.remove("active"));
    document.querySelectorAll(".nav-btn").forEach((b) => b.classList.remove("active"));
    $(`#panel-${name}`).classList.add("active");
    document.querySelector(`.nav-btn[data-panel="${name}"]`).classList.add("active");
  }

  function openModal(title, fieldsHtml, mode, roomId) {
    modalMode = mode;
    modalRoomId = roomId || null;
    $("#modal-title").textContent = title;
    $("#modal-fields").innerHTML = fieldsHtml;
    $("#modal-backdrop").classList.add("open");
  }

  function closeModal() {
    $("#modal-backdrop").classList.remove("open");
    modalMode = null;
    modalRoomId = null;
  }

  function activityOptions() {
    const types = window.HOUSE_ACTIVITY_TYPES || [];
    return types.map(([code, label]) => `<option value="${code}">${label}</option>`).join("");
  }

  function openRoomModal(roomId) {
    const room = dashboard.rooms.find((r) => r.id === roomId);
    openModal(
      room ? `${room.icon} ${room.name}` : "Log room activity",
      `
      <div class="form-group">
        <label>Activity</label>
        <select name="activity_type" required>${activityOptions()}</select>
      </div>
      <div class="form-group">
        <label>Done by</label>
        <input name="done_by" placeholder="Your name" required>
      </div>
      <div class="form-group">
        <label>Date</label>
        <input name="done_at" type="date" value="${todayInput()}" required>
      </div>
      <div class="form-group">
        <label>Notes (optional)</label>
        <textarea name="notes" placeholder="What was done?"></textarea>
      </div>`,
      "room",
      roomId
    );
  }

  function openToiletModal() {
    openModal(
      "🚽 Log toilet cleaning",
      `
      <div class="form-group">
        <label>Cleaned by</label>
        <input name="cleaned_by" placeholder="Your name" required>
      </div>
      <div class="form-group">
        <label>Date</label>
        <input name="cleaned_at" type="date" value="${todayInput()}" required>
      </div>
      <div class="form-group">
        <label>Notes (optional)</label>
        <textarea name="notes" placeholder="Supplies used, issues, etc."></textarea>
      </div>`,
      "toilet"
    );
  }

  function openElectricityModal() {
    openModal(
      "⚡ Log electricity payment",
      `
      <div class="form-group">
        <label>Amount (TZS)</label>
        <input name="amount" type="number" min="1" step="1" placeholder="50000" required>
      </div>
      <div class="form-group">
        <label>Units kWh (optional)</label>
        <input name="units_kwh" type="number" min="0" step="0.1" placeholder="120">
      </div>
      <div class="form-group">
        <label>Paid by</label>
        <input name="paid_by" placeholder="Your name" required>
      </div>
      <div class="form-group">
        <label>Payment date</label>
        <input name="paid_at" type="date" value="${todayInput()}" required>
      </div>
      <div class="form-group">
        <label>Next due date (optional)</label>
        <input name="due_date" type="date">
      </div>
      <div class="form-group">
        <label>Notes (optional)</label>
        <textarea name="notes" placeholder="Token number, meter reading, etc."></textarea>
      </div>`,
      "electricity"
    );
  }

  async function submitModal(ev) {
    ev.preventDefault();
    const form = new FormData(ev.target);
    const payload = Object.fromEntries(form.entries());

    let url = "";
    if (modalMode === "room") url = `/api/rooms/${modalRoomId}/activities`;
    if (modalMode === "toilet") url = "/api/toilet/cleanings";
    if (modalMode === "electricity") url = "/api/electricity/payments";

    const res = await fetch(apiUrl(url), {
      method: "POST",
      headers: apiHeaders,
      body: JSON.stringify(payload),
    });
    const data = await res.json();
    if (!res.ok || !data.ok) {
      showToast(data.error || "Save failed");
      return;
    }
    closeModal();
    showToast("Saved ✓");
    await fetchDashboard();
  }

  document.querySelectorAll(".nav-btn").forEach((btn) => {
    btn.addEventListener("click", () => switchPanel(btn.dataset.panel));
  });

  $("#btn-log-toilet").addEventListener("click", openToiletModal);
  $("#btn-log-electricity").addEventListener("click", openElectricityModal);
  $("#modal-cancel").addEventListener("click", closeModal);
  $("#modal-form").addEventListener("submit", submitModal);
  $("#modal-backdrop").addEventListener("click", (e) => {
    if (e.target.id === "modal-backdrop") closeModal();
  });

  fetchDashboard().catch(() => showToast("Could not load dashboard"));
})();
