(() => {
  "use strict";

  const cfg = window.APP_CONFIG;
  const STAGES = [
    ["new_lead", "New Lead"],
    ["quoted", "Quoted"],
    ["follow_up", "Follow-up"],
    ["booked", "Booked"],
    ["won", "Won"],
    ["lost", "Lost"],
  ];
  const STAGE_LABEL = Object.fromEntries(STAGES);
  const SEGMENT_LABEL = { residential: "Residential", commercial: "Commercial" };
  const GRAPH_SCOPES = ["Calendars.ReadWrite"];
  // Asked for only when making a schedule email draft. It saves drafts; nothing is ever sent by the app.
  const MAIL_DRAFT_SCOPES = ["Mail.ReadWrite"];
  const OUTLOOK_COMMERCIAL_CATEGORY = "Orange category"; // commercial jobs show orange in Outlook
  const SIGNATURE = "Juan";
  const XLSX_URL = "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js";

  const state = {
    user: null,
    segment: "residential",
    stage: null, // null = show all stages
    search: "",
    customers: [],
    currentId: null,
    screen: "home",
    vendorId: null,
    photoMonth: null, // "YYYY-MM" shown on a vendor's screen
    todayItems: [],
    vendorData: null,
  };

  const $ = (id) => document.getElementById(id);
  const esc = (s) =>
    String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));

  function toast(msg) {
    const t = $("toast");
    t.textContent = msg;
    t.hidden = false;
    clearTimeout(toast.timer);
    toast.timer = setTimeout(() => (t.hidden = true), 3500);
  }

  function showView(name) {
    $("login-view").classList.toggle("hidden", name !== "login");
    $("app-view").classList.toggle("hidden", name !== "app");
  }

  // Local time as "YYYY-MM-DDTHH:mm:00" (what Microsoft Graph expects with a timeZone)
  function localIso(d) {
    const p = (n) => String(n).padStart(2, "0");
    return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}T${p(d.getHours())}:${p(d.getMinutes())}:00`;
  }

  // ---------- Dates (local, as YYYY-MM-DD) ----------
  const pad2 = (n) => String(n).padStart(2, "0");
  const ymd = (d) => `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
  function parseYmd(s) {
    const [y, m, d] = s.split("-").map(Number);
    return new Date(y, m - 1, d);
  }
  const todayYmd = () => ymd(new Date());
  const fmtDay = (s) => parseYmd(s).toLocaleDateString([], { weekday: "short", month: "short", day: "numeric" });
  const monthLabel = (ym) => parseYmd(ym + "-01").toLocaleDateString([], { month: "long", year: "numeric" });
  function monthRange(ym) {
    const start = parseYmd(ym + "-01");
    return [ymd(start), ymd(new Date(start.getFullYear(), start.getMonth() + 1, 0))];
  }
  function shiftMonth(ym, n) {
    const d = parseYmd(ym + "-01");
    d.setMonth(d.getMonth() + n);
    return ymd(d).slice(0, 7);
  }
  function startOfDay(offsetDays = 0) {
    const d = new Date();
    d.setHours(0, 0, 0, 0);
    d.setDate(d.getDate() + offsetDays);
    return d;
  }

  function fmt(iso) {
    return new Date(iso).toLocaleString([], { dateStyle: "medium", timeStyle: "short" });
  }

  // ---------- Setup ----------
  const configured =
    !cfg.SUPABASE_URL.startsWith("PASTE") && !cfg.SUPABASE_ANON_KEY.startsWith("PASTE");
  const sb = configured ? window.supabase.createClient(cfg.SUPABASE_URL, cfg.SUPABASE_ANON_KEY) : null;

  // Microsoft sign-in. Resolves to the MSAL app, or null if Azure is not set up yet.
  const msalReady = (async () => {
    if (cfg.MS_CLIENT_ID.startsWith("PASTE")) return null;
    const redirectUri = window.location.origin + window.location.pathname.replace(/index\.html$/, "");
    const app = new msal.PublicClientApplication({
      auth: { clientId: cfg.MS_CLIENT_ID, authority: cfg.MS_AUTHORITY, redirectUri },
      cache: { cacheLocation: "localStorage" },
    });
    await app.initialize();
    const result = await app.handleRedirectPromise();
    if (result && result.account) app.setActiveAccount(result.account);
    return app;
  })().catch((err) => {
    console.error("Microsoft sign-in setup failed", err);
    return null;
  });

  async function getActiveAccount() {
    const app = await msalReady;
    if (!app) return null;
    return app.getActiveAccount() || app.getAllAccounts()[0] || null;
  }

  async function getGraphToken(scopes = GRAPH_SCOPES) {
    const app = await msalReady;
    const account = await getActiveAccount();
    if (!app || !account) throw new Error("Connect Outlook first (top right button).");
    try {
      const r = await app.acquireTokenSilent({ scopes, account });
      return r.accessToken;
    } catch (err) {
      if (err instanceof msal.InteractionRequiredAuthError) {
        await app.acquireTokenRedirect({ scopes, account });
      }
      throw err;
    }
  }

  async function createOutlookEvent({ subject, start, body }) {
    const token = await getGraphToken();
    const end = new Date(start.getTime() + 30 * 60 * 1000);
    const timeZone = Intl.DateTimeFormat().resolvedOptions().timeZone;
    const res = await fetch("https://graph.microsoft.com/v1.0/me/events", {
      method: "POST",
      headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
      body: JSON.stringify({
        subject,
        body: { contentType: "text", content: body },
        start: { dateTime: localIso(start), timeZone },
        end: { dateTime: localIso(end), timeZone },
        isReminderOn: true,
        reminderMinutesBeforeStart: 15,
      }),
    });
    if (!res.ok) throw new Error(`Outlook returned ${res.status}: ${await res.text()}`);
    return (await res.json()).id;
  }

  async function deleteOutlookEvent(eventId) {
    const token = await getGraphToken();
    const res = await fetch(`https://graph.microsoft.com/v1.0/me/events/${encodeURIComponent(eventId)}`, {
      method: "DELETE",
      headers: { Authorization: `Bearer ${token}` },
    });
    if (!res.ok && res.status !== 404) throw new Error(`Outlook returned ${res.status}`);
  }

  // Quote or job appointment. With an attendee, Outlook sends that person the invite as soon as it's created.
  async function createOutlookAppointment({ subject, start, minutes, location, body, attendee, category }) {
    const token = await getGraphToken();
    const end = new Date(start.getTime() + minutes * 60 * 1000);
    const timeZone = Intl.DateTimeFormat().resolvedOptions().timeZone;
    const event = {
      subject,
      body: { contentType: "text", content: body || "" },
      start: { dateTime: localIso(start), timeZone },
      end: { dateTime: localIso(end), timeZone },
      showAs: "busy",
    };
    if (location) event.location = { displayName: location };
    if (attendee) event.attendees = [{ emailAddress: { address: attendee.email, name: attendee.name }, type: "required" }];
    if (category) event.categories = [category];
    const res = await fetch("https://graph.microsoft.com/v1.0/me/events", {
      method: "POST",
      headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
      body: JSON.stringify(event),
    });
    if (!res.ok) throw new Error(`Outlook returned ${res.status}: ${await res.text()}`);
    return res.json();
  }

  // All-day event for a cleaning day, colored with the commercial category.
  async function createOutlookAllDayEvent({ subject, date, body }) {
    const token = await getGraphToken();
    const start = parseYmd(date);
    const end = new Date(start);
    end.setDate(end.getDate() + 1);
    const timeZone = Intl.DateTimeFormat().resolvedOptions().timeZone;
    const res = await fetch("https://graph.microsoft.com/v1.0/me/events", {
      method: "POST",
      headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
      body: JSON.stringify({
        subject,
        body: { contentType: "text", content: body },
        isAllDay: true,
        start: { dateTime: `${ymd(start)}T00:00:00`, timeZone },
        end: { dateTime: `${ymd(end)}T00:00:00`, timeZone },
        showAs: "free",
        isReminderOn: false,
        categories: [OUTLOOK_COMMERCIAL_CATEGORY],
      }),
    });
    if (!res.ok) throw new Error(`Outlook returned ${res.status}: ${await res.text()}`);
    return (await res.json()).id;
  }

  async function refreshOutlookButton() {
    const btn = $("outlook-btn");
    const app = await msalReady;
    if (!app) {
      btn.textContent = "Outlook not set up";
      return;
    }
    const account = await getActiveAccount();
    btn.textContent = account ? "Outlook connected" : "Connect Outlook";
  }

  // ---------- Auth ----------
  function setSession(session) {
    state.user = session?.user ?? null;
    if (!state.user) {
      state.customers = [];
      showView("login");
      return;
    }
    showView("app");
    refreshOutlookButton();
    loadCustomers();
    route();
  }

  $("login-form").addEventListener("submit", async (e) => {
    e.preventDefault();
    const err = $("login-error");
    err.hidden = true;
    const { error } = await sb.auth.signInWithPassword({
      email: $("login-email").value.trim(),
      password: $("login-password").value,
    });
    $("login-password").value = "";
    if (error) {
      err.textContent = "Sign-in failed: " + error.message;
      err.hidden = false;
    }
  });

  $("signout-btn").addEventListener("click", () => sb.auth.signOut());

  $("outlook-btn").addEventListener("click", async () => {
    const app = await msalReady;
    if (!app) return toast("Outlook setup is not finished. See SETUP.md.");
    if (await getActiveAccount()) return toast("Outlook is already connected.");
    await app.loginRedirect({ scopes: GRAPH_SCOPES });
  });

  // ---------- Data ----------
  async function loadCustomers() {
    const { data, error } = await sb
      .from("customers")
      .select("*")
      .order("last_name")
      .order("first_name");
    if (error) return toast("Could not load customers: " + error.message);
    state.customers = data;
    render();
  }

  function render() {
    renderFunnel();
    renderList();
  }

  function inSegment(c) {
    return c.segment === state.segment;
  }

  function renderFunnel() {
    const segCustomers = state.customers.filter(inSegment);
    const chips = [
      { stage: null, label: "All", count: segCustomers.length },
      ...STAGES.map(([key, label]) => ({
        stage: key,
        label,
        count: segCustomers.filter((c) => c.stage === key).length,
      })),
    ];
    $("funnel").innerHTML = chips
      .map(
        (ch) => `
        <button class="stage-chip ${state.stage === ch.stage ? "active" : ""}" data-stage="${ch.stage ?? ""}">
          ${esc(ch.label)} <span class="count">${ch.count}</span>
        </button>`
      )
      .join("");
  }

  function renderList() {
    const q = state.search.trim().toLowerCase();
    const items = state.customers.filter(
      (c) =>
        inSegment(c) &&
        (!state.stage || c.stage === state.stage) &&
        (!q ||
          [c.first_name, c.last_name, c.phone, c.email, c.address].join(" ").toLowerCase().includes(q))
    );
    $("customer-list").innerHTML = items
      .map(
        (c) => `
        <li class="customer-item" data-id="${c.id}">
          <div class="name">${esc(c.first_name)} ${esc(c.last_name)}<span class="badge">${esc(STAGE_LABEL[c.stage])}</span></div>
          <div class="meta">${esc([c.phone, c.address].filter(Boolean).join(" · ") || "No contact details yet")}</div>
        </li>`
      )
      .join("");
    $("empty-state").hidden = items.length > 0;
  }

  function setSegment(seg) {
    state.segment = seg;
    state.stage = null;
    document.querySelectorAll(".segment").forEach((b) => b.classList.toggle("active", b.dataset.segment === seg));
    render();
  }

  document.querySelectorAll(".segment").forEach((btn) =>
    btn.addEventListener("click", () => setSegment(btn.dataset.segment))
  );

  $("funnel").addEventListener("click", (e) => {
    const chip = e.target.closest("[data-stage]");
    if (!chip) return;
    state.stage = chip.dataset.stage || null;
    render();
  });

  $("search").addEventListener("input", (e) => {
    state.search = e.target.value;
    renderList();
  });

  $("customer-list").addEventListener("click", (e) => {
    const li = e.target.closest("[data-id]");
    if (li) openDetail(li.dataset.id);
  });

  // ---------- Add / edit customer ----------
  const form = $("customer-form");
  const FIELDS = ["first_name", "last_name", "phone", "email", "address", "segment", "stage"];
  let editingId = null;

  $("stage-select").innerHTML = STAGES.map(([k, l]) => `<option value="${k}">${l}</option>`).join("");

  function openCustomerDialog(customer = null) {
    editingId = customer?.id ?? null;
    $("customer-dialog-title").textContent = customer ? "Edit customer" : "New customer";
    form.reset();
    const data = customer ?? { segment: state.segment, stage: "new_lead" };
    for (const field of FIELDS) form.elements[field].value = data[field] ?? "";
    $("customer-dialog").showModal();
  }

  $("add-customer-btn").addEventListener("click", () => openCustomerDialog());
  $("customer-cancel").addEventListener("click", () => $("customer-dialog").close());

  form.addEventListener("submit", async (e) => {
    e.preventDefault();
    const f = form.elements;
    if (!f.first_name.value.trim() && !f.last_name.value.trim()) return toast("Add a name or a company.");
    const payload = {
      first_name: f.first_name.value.trim(),
      last_name: f.last_name.value.trim(),
      phone: f.phone.value.trim(),
      email: f.email.value.trim(),
      address: f.address.value.trim(),
      segment: f.segment.value,
      stage: f.stage.value,
    };
    const wasEditing = editingId;
    const request = wasEditing
      ? sb.from("customers").update(payload).eq("id", wasEditing).select().single()
      : sb.from("customers").insert(payload).select().single();
    const { data, error } = await request;
    if (error) return toast("Save failed: " + error.message);

    $("customer-dialog").close();
    toast(wasEditing ? "Customer updated" : "Customer added");
    if (state.segment !== data.segment) setSegment(data.segment);
    await loadCustomers();
    openDetail(data.id);
  });

  // ---------- Customer detail: notes, follow-ups, stage ----------
  async function openDetail(id) {
    const c = state.customers.find((x) => x.id === id);
    if (!c) return;
    state.currentId = id;

    const [notesRes, fuRes] = await Promise.all([
      sb.from("notes").select("*").eq("customer_id", id).order("created_at", { ascending: false }),
      sb.from("follow_ups").select("*").eq("customer_id", id).order("due_at"),
    ]);
    if (notesRes.error || fuRes.error) return toast("Could not load customer details");

    const name = `${c.first_name} ${c.last_name}`.trim();
    const tomorrow9 = new Date();
    tomorrow9.setDate(tomorrow9.getDate() + 1);
    tomorrow9.setHours(9, 0, 0, 0);
    const defaultDue = localIso(tomorrow9).slice(0, 16);

    $("detail-body").innerHTML = `
      <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:8px">
        <div>
          <h2>${esc(name)}</h2>
          <span class="muted">${esc(SEGMENT_LABEL[c.segment])}</span>
        </div>
        <button class="ghost small" data-action="close" aria-label="Close">✕</button>
      </div>

      <div class="kv" style="margin-top:12px">
        <div><b>Phone</b> ${c.phone ? `<a href="tel:${esc(c.phone)}">${esc(c.phone)}</a>` : "-"}</div>
        <div><b>Email</b> ${c.email ? `<a href="mailto:${esc(c.email)}">${esc(c.email)}</a>` : "-"}</div>
        <div><b>Address</b> ${c.address ? esc(c.address) : "-"}</div>
      </div>

      <label style="margin-top:12px">Stage
        <select id="detail-stage">
          ${STAGES.map(([k, l]) => `<option value="${k}" ${k === c.stage ? "selected" : ""}>${l}</option>`).join("")}
        </select>
      </label>

      <div class="inline-actions">
        <button class="small primary" data-action="book">Schedule quote or job</button>
        <button class="small" data-action="edit">Edit details</button>
        <button class="small danger" data-action="delete">Delete customer</button>
      </div>

      <div class="detail-section">
        <h3>Notes</h3>
        <div class="add-row">
          <textarea id="new-note" rows="3" placeholder="Add a note..."></textarea>
          <button class="primary small" data-action="add-note" style="justify-self:start">Add note</button>
        </div>
        <div style="margin-top:10px">
          ${notesRes.data.map((n) => `<div class="note"><span class="stamp">${fmt(n.created_at)}</span>${esc(n.body)}</div>`).join("") ||
            '<p class="muted">No notes yet.</p>'}
        </div>
      </div>

      <div class="detail-section">
        <h3>Follow-ups</h3>
        <div class="add-row">
          <input id="fu-title" value="Follow up with ${esc(name)}" />
          <input id="fu-due" type="datetime-local" value="${defaultDue}" />
          <button class="primary small" data-action="add-followup" style="justify-self:start">Add follow-up and send to Outlook</button>
        </div>
        <div style="margin-top:10px">
          ${fuRes.data.map((f) => `
            <div class="followup ${f.done ? "done" : ""}">
              <span class="stamp">${fmt(f.due_at)} · ${f.outlook_event_id ? "in Outlook" : "not in Outlook"}</span>
              <b>${esc(f.title)}</b>
              <div class="actions">
                <button class="small" data-action="toggle-fu" data-id="${f.id}" data-done="${f.done}">${f.done ? "Mark open" : "Mark done"}</button>
                <button class="small ghost" data-action="delete-fu" data-id="${f.id}" data-outlook="${esc(f.outlook_event_id ?? "")}">Delete</button>
              </div>
            </div>`).join("") || '<p class="muted">No follow-ups yet.</p>'}
        </div>
      </div>

      <div class="detail-section">
        <h3>Upcoming bookings</h3>
        <div id="detail-bookings"><p class="muted small-text">Looking in Outlook...</p></div>
      </div>`;

    if (!$("detail-dialog").open) $("detail-dialog").showModal();
    loadCustomerBookings(c);
  }

  // Outlook token without leaving the page. Opening a customer should never send you to Microsoft.
  async function getGraphTokenQuiet() {
    const app = await msalReady;
    const account = await getActiveAccount();
    if (!app || !account) return null;
    try {
      return (await app.acquireTokenSilent({ scopes: GRAPH_SCOPES, account })).accessToken;
    } catch {
      return null;
    }
  }

  // Quotes and jobs on his Outlook calendar for this customer: subject has " - Name - ", or the customer is invited.
  async function fetchCustomerBookings(c, token) {
    const from = new Date(Date.now() - 60 * 60000);
    const to = new Date(Date.now() + 180 * 86400000);
    const name = `${c.first_name || ""} ${c.last_name || ""}`.trim().toLowerCase();
    const email = (c.email || "").trim().toLowerCase();
    let url =
      "https://graph.microsoft.com/v1.0/me/calendarView" +
      `?startDateTime=${encodeURIComponent(from.toISOString())}&endDateTime=${encodeURIComponent(to.toISOString())}` +
      "&$select=subject,start,end,location,attendees,webLink,isCancelled&$orderby=start/dateTime&$top=200";
    const found = [];
    for (let page = 0; url && page < 10; page += 1) {
      const res = await fetch(url, { headers: { Authorization: `Bearer ${token}` } });
      if (!res.ok) throw new Error(`Outlook returned ${res.status}`);
      const data = await res.json();
      for (const ev of data.value || []) {
        if (ev.isCancelled) continue;
        const subject = (ev.subject || "").toLowerCase();
        const byName = name && subject.includes(` - ${name} - `);
        const byEmail = email && (ev.attendees || []).some((a) => (a.emailAddress?.address || "").toLowerCase() === email);
        if (byName || byEmail) found.push(ev);
      }
      url = data["@odata.nextLink"] || "";
    }
    return found;
  }

  // Graph gives times in UTC unless asked otherwise.
  const graphTime = (t) => new Date(`${String(t?.dateTime || "").slice(0, 19)}Z`);

  async function loadCustomerBookings(c) {
    const box = () => (state.currentId === c.id ? $("detail-bookings") : null);
    if (!box()) return;
    const token = await getGraphTokenQuiet();
    if (!box()) return;
    if (!token) {
      box().innerHTML = '<p class="muted small-text">Connect Outlook on this device to see bookings here.</p>';
      return;
    }
    let events;
    try {
      events = await fetchCustomerBookings(c, token);
    } catch (err) {
      if (box()) box().innerHTML = `<p class="muted small-text">Couldn't load bookings from Outlook (${esc(err.message)}).</p>`;
      return;
    }
    if (!box()) return;
    if (!events.length) {
      box().innerHTML = '<p class="muted small-text">No quotes or jobs on your calendar for the next 6 months.</p>';
      return;
    }
    box().innerHTML = events
      .map((ev) => {
        const start = graphTime(ev.start);
        const where = ev.location?.displayName || c.address || "";
        const type = (ev.subject || "").split(" - ").pop().trim();
        const text = smsLink(c.phone, bookingText(c, type, start, where));
        return `
          <div class="followup">
            <span class="stamp">${esc(start.toLocaleString([], { weekday: "short", month: "short", day: "numeric", hour: "numeric", minute: "2-digit" }))}${where ? ` · ${esc(where)}` : ""}</span>
            <b>${esc(ev.subject || "")}</b>
            <div class="actions">
              ${text ? `<a class="btn small" data-action="text-booking" href="${esc(text)}">Text customer</a>` : ""}
              ${ev.webLink ? `<a class="btn small ghost" href="${esc(ev.webLink)}" target="_blank" rel="noopener">Open in Outlook</a>` : ""}
            </div>
          </div>`;
      })
      .join("");
  }

  $("detail-body").addEventListener("change", async (e) => {
    if (e.target.id !== "detail-stage") return;
    const { error } = await sb.from("customers").update({ stage: e.target.value }).eq("id", state.currentId);
    if (error) return toast("Could not update stage: " + error.message);
    toast("Stage updated");
    await loadCustomers();
  });

  $("detail-body").addEventListener("click", async (e) => {
    const btn = e.target.closest("[data-action]");
    if (!btn) return;
    const id = state.currentId;
    const c = state.customers.find((x) => x.id === id);
    const action = btn.dataset.action;

    if (action === "close") return $("detail-dialog").close();

    if (action === "edit") {
      $("detail-dialog").close();
      return openCustomerDialog(c);
    }

    if (action === "book") {
      $("detail-dialog").close();
      return openBookDialog(c);
    }

    if (action === "delete") {
      if (!confirm("Delete this customer and all their notes and follow-ups? This cannot be undone.")) return;
      const { error } = await sb.from("customers").delete().eq("id", id);
      if (error) return toast("Delete failed: " + error.message);
      state.currentId = null;
      $("detail-dialog").close();
      toast("Customer deleted");
      await loadCustomers();
      return;
    }

    if (action === "add-note") {
      const body = $("new-note").value.trim();
      if (!body) return toast("Write a note first.");
      const { error } = await sb.from("notes").insert({ customer_id: id, body });
      if (error) return toast("Could not save note: " + error.message);
      toast("Note added");
      return openDetail(id);
    }

    if (action === "add-followup") {
      const title = $("fu-title").value.trim();
      const dueValue = $("fu-due").value;
      if (!title || !dueValue) return toast("Add a title and a date and time.");
      const dueAt = new Date(dueValue);
      const name = `${c.first_name} ${c.last_name}`.trim();
      btn.disabled = true;
      try {
        let outlookId = null;
        if (await getActiveAccount()) {
          outlookId = await createOutlookEvent({
            subject: title,
            start: dueAt,
            body: `Customer: ${name}\nPhone: ${c.phone || "-"}\nEmail: ${c.email || "-"}\nAddress: ${c.address || "-"}`,
          });
        }
        const { error } = await sb.from("follow_ups").insert({
          customer_id: id,
          title,
          due_at: dueAt.toISOString(),
          outlook_event_id: outlookId,
        });
        if (error) throw error;
        toast(outlookId ? "Follow-up added to Outlook" : "Follow-up saved. Connect Outlook to add it to your calendar.");
        return openDetail(id);
      } catch (err) {
        toast("Follow-up failed: " + err.message);
      } finally {
        btn.disabled = false;
      }
      return;
    }

    if (action === "toggle-fu") {
      const nowDone = btn.dataset.done !== "true";
      const { error } = await sb.from("follow_ups").update({ done: nowDone }).eq("id", btn.dataset.id);
      if (error) return toast("Could not update follow-up: " + error.message);
      return openDetail(id);
    }

    if (action === "delete-fu") {
      if (!confirm("Delete this follow-up?")) return;
      if (btn.dataset.outlook) {
        try {
          await deleteOutlookEvent(btn.dataset.outlook);
        } catch (err) {
          console.warn("Could not remove the Outlook event", err);
          toast("Follow-up deleted, but the Outlook event could not be removed.");
        }
      }
      const { error } = await sb.from("follow_ups").delete().eq("id", btn.dataset.id);
      if (error) return toast("Delete failed: " + error.message);
      return openDetail(id);
    }
  });

  // ---------- Schedule a quote or job (Outlook event + invite to the customer) ----------
  const BOOK_TYPES = ["Quote", "Pressure Washing", "Soft Washing", "Window Cleaning", "Roof Cleaning"];
  // His Outlook categories. The pick is remembered per customer type and quote/job.
  const BOOK_CATEGORIES = ["Jobs", "Commercial", "Commercial sales", "Residential sales", "Office"];
  const BOOK_LENGTHS = [[30, "30 min"], [60, "1 hour"], [90, "1.5 hours"], [120, "2 hours"], [180, "3 hours"], [240, "4 hours"], [300, "5 hours"], [360, "6 hours"], [480, "8 hours"]];
  const EMAIL_OK = /^[^\s@<>,;]+@[^\s@<>,;]+\.[^\s@<>,;]+$/;
  let bookForm = null;

  const bookName = (c) => `${c.first_name || ""} ${c.last_name || ""}`.trim();
  const bookSubject = (c, type) => `The Nice Guy - ${bookName(c)} - ${type}`;
  const bookKind = (type) => (type === "Quote" ? "quote" : "job");
  const bookCategoryKey = (segment, type) => `ng-book-category-${segment}-${bookKind(type)}`;
  function bookDefaultCategory(segment, type) {
    const saved = localStorage.getItem(bookCategoryKey(segment, type));
    if (saved !== null) return saved;
    if (segment === "commercial") return type === "Quote" ? "Commercial sales" : "Commercial";
    return type === "Quote" ? "Residential sales" : "Jobs";
  }
  function bookLengthLabel(minutes) {
    return (BOOK_LENGTHS.find(([m]) => m === minutes) || [0, `${minutes} min`])[1];
  }
  function bookWhen(f) {
    return new Date(`${f.date}T${f.time}:00`);
  }
  function bookWhenText(f) {
    const start = bookWhen(f);
    const end = new Date(start.getTime() + f.minutes * 60000);
    const day = start.toLocaleDateString([], { weekday: "short", month: "short", day: "numeric", year: "numeric" });
    const t = (d) => d.toLocaleTimeString([], { hour: "numeric", minute: "2-digit" });
    return `${day}, ${t(start)} to ${t(end)} (${bookLengthLabel(f.minutes)})`;
  }

  // Text for the customer, with the booking, for his phone's Messages app. He sends it himself.
  function bookTextBody(c, f) {
    return bookingText(c, f.type, bookWhen(f), c.address);
  }
  function bookingText(c, type, start, address) {
    const day = start.toLocaleDateString([], { weekday: "short", month: "short", day: "numeric" });
    const time = start.toLocaleTimeString([], { hour: "numeric", minute: "2-digit" });
    const what = /quote/i.test(type) ? "a quote" : type;
    const where = (address || "").trim();
    const first = (c.first_name || "").trim();
    return `${first ? `Hi ${first}` : "Hi"}, this is ${SIGNATURE} with The Nice Guy Washing Services. You're booked for ${what} on ${day} at ${time}${where ? ` at ${where}` : ""}. See you then!`;
  }
  function smsLink(phone, body) {
    let digits = String(phone || "").replace(/\D/g, "");
    if (digits.length === 10) digits = "1" + digits;
    if (digits.length < 7) return "";
    return `sms:+${digits}?&body=${encodeURIComponent(body)}`;
  }

  function openBookDialog(c) {
    const tomorrow = new Date();
    tomorrow.setDate(tomorrow.getDate() + 1);
    bookForm = {
      customerId: c.id,
      step: "form",
      type: "Quote",
      date: ymd(tomorrow),
      time: "09:00",
      minutes: 30,
      subject: bookSubject(c, "Quote"),
      subjectEdited: false,
      category: bookDefaultCategory(c.segment, "Quote"),
      note: "",
      sendInvite: true,
    };
    renderBook();
    if (!$("book-dialog").open) $("book-dialog").showModal();
  }

  function bookCustomer() {
    return state.customers.find((x) => x.id === bookForm?.customerId);
  }

  function renderBook() {
    const c = bookCustomer();
    const f = bookForm;
    if (!c || !f) return $("book-dialog").close();
    const email = (c.email || "").trim();
    const emailOk = EMAIL_OK.test(email);
    const inviteOn = emailOk && f.sendInvite;
    const address = (c.address || "").trim();
    const body = $("book-body");

    if (f.step === "form") {
      body.innerHTML = `
        <h2>Schedule for ${esc(bookName(c))}</h2>
        <label>Quote or service
          <select data-bk="type">${BOOK_TYPES.map((t) => `<option ${t === f.type ? "selected" : ""}>${esc(t)}</option>`).join("")}</select>
        </label>
        <div class="row">
          <label>Date<input type="date" data-bk="date" value="${esc(f.date)}" /></label>
          <label>Start time<input type="time" data-bk="time" value="${esc(f.time)}" /></label>
        </div>
        <label>How long
          <select data-bk="minutes">${BOOK_LENGTHS.map(([m, l]) => `<option value="${m}" ${m === f.minutes ? "selected" : ""}>${l}</option>`).join("")}</select>
        </label>
        <label>Subject<input type="text" data-bk="subject" value="${esc(f.subject)}" /></label>
        <label>Outlook category
          <select data-bk="category">
            <option value="" ${f.category === "" ? "selected" : ""}>None</option>
            ${BOOK_CATEGORIES.map((k) => `<option ${k === f.category ? "selected" : ""}>${esc(k)}</option>`).join("")}
          </select>
        </label>
        <label>Message for the customer (optional, they see it in the invite)
          <textarea data-bk="note" rows="2">${esc(f.note)}</textarea>
        </label>
        <div class="kv small-text">
          <div><b>Where</b> ${address ? esc(address) : '<span class="error">No address on file. The event will have no location.</span>'}</div>
          <div><b>Invite</b> ${emailOk ? (inviteOn ? esc(email) : `Off, so the event goes on your calendar only.${c.phone ? " You can text them the details after you book." : ""}`) : `<span class="error">${email ? "The email on file doesn't look right" : "No email on file"}, so no invite will go out. The event goes on your calendar only.</span>${c.phone ? " You can text them the details after you book." : ""}`}</div>
        </div>
        ${emailOk ? `<label class="check-row" style="margin-top:10px"><input type="checkbox" data-bk="sendInvite" style="width:auto;margin:0 8px 0 0" ${f.sendInvite ? "checked" : ""} />Email the invite to ${esc(email)}</label>` : ""}
        ${!emailOk || !address ? '<div class="inline-actions"><button class="small" data-action="edit-customer">Add email or address</button></div>' : ""}
        <div id="book-error"></div>
        <div class="dialog-actions">
          <button class="ghost" data-action="cancel">Cancel</button>
          <button class="primary" data-action="review">Review</button>
        </div>`;
      return;
    }

    if (f.step === "confirm") {
      body.innerHTML = `
        <h2>Check before it goes out</h2>
        <div class="kv">
          <div><b>Subject</b> ${esc(f.subject)}</div>
          <div><b>When</b> ${esc(bookWhenText(f))}</div>
          <div><b>Where</b> ${address ? esc(address) : "No location"}</div>
          <div><b>Category</b> ${f.category ? esc(f.category) : "None"}</div>
          <div><b>Invite</b> ${inviteOn ? esc(email) : "None, calendar only"}</div>
          ${f.note.trim() ? `<div><b>Message</b> ${esc(f.note.trim())}</div>` : ""}
        </div>
        <p class="${inviteOn ? "orange-text" : "muted"} small-text">${
          inviteOn
            ? `Tapping the button puts this on your Outlook calendar and emails the invite to ${esc(email)} right away.`
            : "Tapping the button puts this on your Outlook calendar. Nobody gets an invite."
        }</p>
        <div id="book-error"></div>
        <div class="dialog-actions">
          <button class="ghost" data-action="back">Back</button>
          <button class="primary" data-action="create">${inviteOn ? "Create and send invite" : "Create event"}</button>
        </div>`;
      return;
    }

    // done
    body.innerHTML = `
      <h2>Scheduled</h2>
      <p class="ok-text"><b>On your Outlook calendar.</b> ${f.invited ? `The invite went to ${esc(f.invited)}.` : "No invite was sent."}</p>
      <p class="small-text">${esc(f.subject)}<br />${esc(bookWhenText(f))}</p>
      ${f.noteSaved ? "" : '<p class="muted small-text">The CRM note about it could not be saved.</p>'}
      ${
        smsLink(c.phone, "")
          ? `<p class="muted small-text">Text customer opens your phone's Messages with the details filled in. Check it and send it yourself.</p>`
          : '<p class="muted small-text">No phone number on file, so there\'s nothing to text.</p>'
      }
      <div class="dialog-actions">
        ${smsLink(c.phone, "") ? `<a class="btn" data-action="text" href="${esc(smsLink(c.phone, bookTextBody(c, f)))}">Text customer</a>` : ""}
        ${f.webLink ? `<a class="btn" href="${esc(f.webLink)}" target="_blank" rel="noopener">Open in Outlook</a>` : ""}
        <button class="primary" data-action="done">Done</button>
      </div>`;
  }

  $("book-body").addEventListener("input", (e) => {
    const key = e.target.dataset.bk;
    if (!key || !bookForm) return;
    if (key === "subject") {
      bookForm.subject = e.target.value;
      bookForm.subjectEdited = true;
    } else if (key === "note") bookForm.note = e.target.value;
  });

  $("book-body").addEventListener("change", (e) => {
    const key = e.target.dataset.bk;
    if (!key || !bookForm) return;
    const c = bookCustomer();
    const f = bookForm;
    if (key === "type") {
      const wasQuote = f.type === "Quote";
      f.type = e.target.value;
      if (!f.subjectEdited) f.subject = bookSubject(c, f.type);
      f.category = bookDefaultCategory(c.segment, f.type);
      if (wasQuote && f.type !== "Quote" && f.minutes === 30) f.minutes = 120;
      if (!wasQuote && f.type === "Quote") f.minutes = 30;
      return renderBook();
    }
    if (key === "sendInvite") {
      f.sendInvite = e.target.checked;
      return renderBook();
    }
    if (key === "minutes") f.minutes = Number(e.target.value);
    else if (key === "category") {
      f.category = e.target.value;
      localStorage.setItem(bookCategoryKey(c.segment, f.type), f.category);
    } else if (key === "date" || key === "time") f[key] = e.target.value;
  });

  function bookError(msg) {
    const box = $("book-error");
    if (box) box.innerHTML = `<p class="error small-text">${esc(msg)}</p>`;
  }

  $("book-body").addEventListener("click", async (e) => {
    const btn = e.target.closest("[data-action]");
    if (!btn || !bookForm) return;
    const action = btn.dataset.action;
    const c = bookCustomer();
    const f = bookForm;

    if (action === "cancel") {
      $("book-dialog").close();
      return c ? openDetail(c.id) : undefined;
    }
    if (action === "edit-customer") {
      $("book-dialog").close();
      return openCustomerDialog(c);
    }
    if (action === "back") {
      f.step = "form";
      return renderBook();
    }
    if (action === "done") {
      $("book-dialog").close();
      return openDetail(c.id);
    }
    if (action === "review") {
      f.subject = f.subject.trim();
      if (!f.subject) return bookError("Add a subject.");
      if (!f.date || !f.time) return bookError("Pick a date and a start time.");
      if (isNaN(bookWhen(f))) return bookError("That date or time doesn't look right.");
      if (bookWhen(f) < new Date()) return bookError("That time has already passed. Pick a later one.");
      if (!(await getActiveAccount())) return bookError("Connect Outlook first (top right button).");
      f.step = "confirm";
      return renderBook();
    }
    if (action !== "create") return;

    const email = (c.email || "").trim();
    const invite = EMAIL_OK.test(email) && f.sendInvite;
    const address = (c.address || "").trim();
    const name = bookName(c);
    // Without an invite the event is only his, so his own customer details can go in it.
    const body = invite
      ? f.note.trim()
      : [f.note.trim(), `Customer: ${name}\nPhone: ${c.phone || "-"}\nEmail: ${email || "-"}\nAddress: ${address || "-"}`].filter(Boolean).join("\n\n");
    btn.disabled = true;
    btn.textContent = "Creating...";
    try {
      const event = await createOutlookAppointment({
        subject: f.subject,
        start: bookWhen(f),
        minutes: f.minutes,
        location: address,
        body,
        attendee: invite ? { email, name } : null,
        category: f.category,
      });
      f.webLink = event.webLink || "";
      f.invited = invite ? email : "";
      const { error } = await sb.from("notes").insert({
        customer_id: c.id,
        body: `Scheduled ${f.type}: ${bookWhenText(f)}. ${invite ? `Outlook invite sent to ${email}.` : "On Outlook, no invite sent."}`,
      });
      f.noteSaved = !error;
      f.step = "done";
      renderBook();
    } catch (err) {
      if (err instanceof msal.InteractionRequiredAuthError) return; // going to Microsoft to sign in again
      btn.disabled = false;
      btn.textContent = invite ? "Create and send invite" : "Create event";
      bookError(`Outlook could not create the event (${err.message}). Nothing was sent.`);
    }
  });

  // ---------- Screens (home, today, photos, vendor) ----------
  const SCREENS = ["home", "today", "photos", "vendor", "routes", "route", "knock"];

  function route() {
    const h = decodeURIComponent(location.hash.replace(/^#/, ""));
    let screen = "home";
    let vendorId = null;
    let routeId = null;
    if (h === "today") screen = "today";
    else if (h === "photos") screen = "photos";
    else if (h === "routes" || h.startsWith("routes/")) {
      screen = "routes";
      routeId = h.slice("routes/".length) || null; // week start, YYYY-MM-DD
    } else if (h.startsWith("route/")) {
      screen = "route";
      routeId = h.slice("route/".length);
    } else if (h === "knock") screen = "knock";
    else if (h.startsWith("vendor/")) {
      screen = "vendor";
      vendorId = h.slice("vendor/".length);
    }
    if (screen === "vendor" && vendorId !== state.vendorId) state.photoMonth = null;
    if (state.screen === "route" && screen !== "route" && window.NGRoutes) window.NGRoutes.leaveRoute();
    state.screen = screen;
    state.vendorId = vendorId;
    state.routeParam = routeId;
    for (const s of SCREENS) $(`${s}-screen`).classList.toggle("hidden", s !== screen);
    window.scrollTo(0, 0);
    if (state.user) refreshScreen();
  }

  function refreshScreen() {
    if (state.screen === "today") return renderToday();
    if (state.screen === "photos") return renderPhotos();
    if (state.screen === "vendor") return renderVendor();
    if (state.screen === "routes") return window.NGRoutes?.renderWeek(state.routeParam);
    if (state.screen === "route") return window.NGRoutes?.renderRoute(state.routeParam);
    if (state.screen === "knock") return window.NGRoutes?.renderKnock();
    return loadDashboard();
  }

  window.addEventListener("hashchange", route);
  // Whatever happens in a customer's card (follow-up done, added, deleted) shows up when it closes.
  $("detail-dialog").addEventListener("close", () => refreshScreen());

  // The new tables come from supabase-upgrade-2026-12.sql. Until it runs, say so plainly.
  function tablesMissing(error) {
    return !!error && (error.code === "42P01" || error.code === "PGRST205" || /does not exist|schema cache/i.test(error.message || ""));
  }
  const UPGRADE_MSG =
    "The Commercial photos tables aren't in the database yet. Run supabase-upgrade-2026-12.sql in Supabase (SQL Editor > New query > paste > Run), then reload.";

  function fetchOpenFollowUps() {
    return sb
      .from("follow_ups")
      .select("id,title,due_at,outlook_event_id,customer_id,customers(first_name,last_name,phone,email,address)")
      .eq("done", false)
      .lt("due_at", startOfDay(1).toISOString())
      .order("due_at");
  }

  function fetchDueVisits(locationIds = null) {
    let q = sb
      .from("location_visits")
      .select("id,visit_date,location_id,vendor_locations(id,name,address,vendor_id,vendors(id,name))")
      .eq("photos_sent", false)
      .lte("visit_date", todayYmd())
      .order("visit_date");
    if (locationIds) q = q.in("location_id", locationIds);
    return q;
  }

  const plural = (n, one, many = one + "s") => `${n} ${n === 1 ? one : many}`;
  const customerName = (c) => `${c?.first_name ?? ""} ${c?.last_name ?? ""}`.trim() || "Unnamed";

  async function loadDashboard() {
    const [fu, vis] = await Promise.all([fetchOpenFollowUps(), fetchDueVisits()]);
    if (fu.error) {
      $("tile-today").textContent = "Could not load";
    } else {
      const t0 = startOfDay(0);
      const overdue = fu.data.filter((f) => new Date(f.due_at) < t0).length;
      $("tile-today").textContent = `${overdue} overdue · ${fu.data.length - overdue} due today`;
    }
    if (vis.error) $("tile-photos").textContent = tablesMissing(vis.error) ? "Needs the database upgrade" : "Could not load";
    else $("tile-photos").textContent = vis.data.length ? `${vis.data.length} to send` : "All photos sent";
    if (window.NGRoutes) window.NGRoutes.weekTile().then((t) => ($("tile-routes").textContent = t));
  }

  // ---------- Today ----------
  function followUpBody(c) {
    return `Customer: ${customerName(c)}\nPhone: ${c?.phone || "-"}\nEmail: ${c?.email || "-"}\nAddress: ${c?.address || "-"}`;
  }

  async function renderToday() {
    const body = $("today-body");
    body.innerHTML = '<p class="muted">Loading...</p>';
    const [fu, vis, todayRoutes, bookingsToday] = await Promise.all([
      fetchOpenFollowUps(),
      fetchDueVisits(),
      window.NGRoutes ? window.NGRoutes.todayHtml() : "",
      todayBookingsHtml(),
    ]);
    if (state.screen !== "today") return;
    if (fu.error) {
      body.innerHTML = `<p class="error">Could not load follow-ups: ${esc(fu.error.message)}</p>`;
      return;
    }
    state.todayItems = fu.data;
    const t0 = startOfDay(0);
    const overdue = fu.data.filter((f) => new Date(f.due_at) < t0);
    const dueToday = fu.data.filter((f) => new Date(f.due_at) >= t0);

    // Photos still to send, one line per vendor
    const byVendor = new Map();
    for (const v of vis.error ? [] : vis.data) {
      const vendor = v.vendor_locations?.vendors;
      if (!vendor) continue;
      const entry = byVendor.get(vendor.id) || { vendor, count: 0 };
      entry.count += 1;
      byVendor.set(vendor.id, entry);
    }

    const item = (f, late) => {
      const c = f.customers || {};
      const when = late
        ? new Date(f.due_at).toLocaleDateString([], { month: "short", day: "numeric" })
        : new Date(f.due_at).toLocaleTimeString([], { hour: "numeric", minute: "2-digit" });
      return `
        <div class="today-item ${late ? "late" : ""}">
          <div class="today-main" data-open="${esc(f.customer_id)}">
            <b>${esc(customerName(c))}</b>
            <span class="today-title">${esc(f.title)}</span>
            <span class="stamp">${late ? "Was due " : ""}${esc(when)}</span>
          </div>
          <div class="actions">
            ${c.phone ? `<a class="btn small" href="tel:${esc(c.phone)}">Call</a>` : ""}
            <button class="small primary" data-today="done" data-id="${esc(f.id)}">Done</button>
            <button class="small" data-today="tomorrow" data-id="${esc(f.id)}">Tomorrow</button>
          </div>
        </div>`;
    };

    let html = (todayRoutes || "") + bookingsToday;
    if (overdue.length) html += `<h3 class="section-title late-text">Overdue (${overdue.length})</h3>${overdue.map((f) => item(f, true)).join("")}`;
    if (dueToday.length) html += `<h3 class="section-title">Due today (${dueToday.length})</h3>${dueToday.map((f) => item(f, false)).join("")}`;
    if (byVendor.size) {
      html += `<h3 class="section-title orange-text">Commercial photos</h3>`;
      for (const { vendor, count } of byVendor.values()) {
        html += `<a class="today-photos" href="#vendor/${esc(vendor.id)}"><b>${esc(vendor.name)}</b> ${esc(plural(count, "location"))} still need photos sent <span aria-hidden="true">&rsaquo;</span></a>`;
      }
    }
    body.innerHTML = html || '<p class="muted center">Nothing due today.</p>';
  }

  // Today's quotes and jobs from Outlook: events whose subject starts with "The Nice Guy".
  async function todayBookingsHtml() {
    try {
      const token = await getGraphTokenQuiet();
      if (!token) return "";
      const from = startOfDay(0);
      const to = startOfDay(1);
      const url =
        "https://graph.microsoft.com/v1.0/me/calendarView" +
        `?startDateTime=${encodeURIComponent(from.toISOString())}&endDateTime=${encodeURIComponent(to.toISOString())}` +
        "&$select=subject,start,location,webLink,isCancelled&$orderby=start/dateTime&$top=100";
      const res = await fetch(url, { headers: { Authorization: `Bearer ${token}` } });
      if (!res.ok) return "";
      const events = ((await res.json()).value || []).filter((ev) => !ev.isCancelled && /^the nice guy\b/i.test(ev.subject || ""));
      if (!events.length) return "";
      const rows = events.map((ev) => {
        const parts = (ev.subject || "").split(" - ").map((x) => x.trim());
        const name = parts.length >= 3 ? parts.slice(1, -1).join(" - ") : "";
        const type = parts.length >= 2 ? parts[parts.length - 1] : "";
        const c = name ? state.customers.find((x) => `${x.first_name || ""} ${x.last_name || ""}`.trim().toLowerCase() === name.toLowerCase()) : null;
        const start = graphTime(ev.start);
        const where = ev.location?.displayName || c?.address || "";
        const text = c ? smsLink(c.phone, bookingText(c, type, start, where)) : "";
        return `
          <div class="today-item">
            <div class="today-main" ${c ? `data-open="${esc(c.id)}"` : ""}>
              <b>${esc(name || ev.subject || "")}</b>
              <span class="today-title">${esc(type)}${where ? ` · ${esc(where)}` : ""}</span>
              <span class="stamp">${esc(start.toLocaleTimeString([], { hour: "numeric", minute: "2-digit" }))}</span>
            </div>
            <div class="actions">
              ${text ? `<a class="btn small" href="${esc(text)}">Text customer</a>` : ""}
              ${ev.webLink ? `<a class="btn small ghost" href="${esc(ev.webLink)}" target="_blank" rel="noopener">Open in Outlook</a>` : ""}
            </div>
          </div>`;
      });
      return `<h3 class="section-title">Quotes and jobs today (${events.length})</h3>${rows.join("")}`;
    } catch (err) {
      console.warn("Could not load today's bookings", err);
      return "";
    }
  }

  async function moveFollowUpToTomorrow(f) {
    const old = new Date(f.due_at);
    const next = startOfDay(1);
    next.setHours(old.getHours(), old.getMinutes(), 0, 0);
    let outlookId = f.outlook_event_id;
    let warning = "";
    if (await getActiveAccount()) {
      // Make the new event first, then remove the old one, so nothing is lost if Outlook fails.
      const newId = await createOutlookEvent({ subject: f.title, start: next, body: followUpBody(f.customers) });
      if (outlookId) {
        try {
          await deleteOutlookEvent(outlookId);
        } catch (err) {
          console.warn("Could not remove the old Outlook event", err);
          warning = " The old Outlook event is still there.";
        }
      }
      outlookId = newId;
    } else if (outlookId) {
      warning = " Connect Outlook on this device to move the calendar event too.";
    }
    const { error } = await sb
      .from("follow_ups")
      .update({ due_at: next.toISOString(), outlook_event_id: outlookId })
      .eq("id", f.id);
    if (error) throw error;
    return warning;
  }

  $("today-body").addEventListener("click", async (e) => {
    const open = e.target.closest("[data-open]");
    if (open) return openDetail(open.dataset.open);
    const btn = e.target.closest("[data-today]");
    if (!btn) return;
    const f = state.todayItems.find((x) => x.id === btn.dataset.id);
    if (!f) return;
    btn.disabled = true;
    try {
      if (btn.dataset.today === "done") {
        const { error } = await sb.from("follow_ups").update({ done: true }).eq("id", f.id);
        if (error) throw error;
        toast("Marked done");
      } else {
        const warning = await moveFollowUpToTomorrow(f);
        toast("Moved to tomorrow." + warning);
      }
      renderToday();
    } catch (err) {
      btn.disabled = false;
      toast("Could not update: " + err.message);
    }
  });

  // ---------- Commercial photos: vendors ----------
  async function renderPhotos() {
    const body = $("photos-body");
    body.innerHTML = '<p class="muted">Loading...</p>';
    const [start, end] = monthRange(todayYmd().slice(0, 7));
    const [vRes, lRes, dueRes, monthRes] = await Promise.all([
      sb.from("vendors").select("*").order("name"),
      sb.from("vendor_locations").select("id,vendor_id").eq("active", true),
      fetchDueVisits(),
      sb.from("location_visits").select("id,location_id,photos_sent,vendor_locations(vendor_id)").gte("visit_date", start).lte("visit_date", end),
    ]);
    if (state.screen !== "photos") return;
    const err = vRes.error || lRes.error || dueRes.error || monthRes.error;
    if (err) {
      body.innerHTML = `<p class="error">${esc(tablesMissing(err) ? UPGRADE_MSG : "Could not load vendors: " + err.message)}</p>`;
      return;
    }
    const thisMonth = monthLabel(todayYmd().slice(0, 7));
    const cards = vRes.data.map((v) => {
      const locs = lRes.data.filter((l) => l.vendor_id === v.id).length;
      const toSend = dueRes.data.filter((x) => x.vendor_locations?.vendor_id === v.id).length;
      const sent = monthRes.data.filter((x) => x.photos_sent && x.vendor_locations?.vendor_id === v.id).length;
      return `
        <a class="vendor-card" href="#vendor/${esc(v.id)}">
          <div class="vendor-card-top"><b>${esc(v.name)}</b><span aria-hidden="true">&rsaquo;</span></div>
          <div class="muted">${esc(plural(locs, "location"))}${v.contact_name ? ` · photos to ${esc(v.contact_name)}` : ""}</div>
          <div class="vendor-stats">
            <span class="${toSend ? "pill orange" : "pill"}">${toSend ? `${toSend} to send` : "All sent"}</span>
            <span class="pill">${sent} sent in ${esc(thisMonth)}</span>
          </div>
        </a>`;
    });
    body.innerHTML = `
      ${cards.join("")}
      <button class="vendor-card add-vendor" data-action="add-vendor">+ Add new vendor</button>`;
  }

  $("photos-body").addEventListener("click", (e) => {
    if (e.target.closest('[data-action="add-vendor"]')) openVendorDialog(null);
  });

  // ---------- One vendor: checklist and schedule ----------
  function mailtoLink({ to, cc, subject, body }) {
    const list = (s) =>
      String(s || "")
        .split(/[,;]\s*/)
        .filter(Boolean)
        .map((a) => encodeURIComponent(a.trim()).replace(/%40/g, "@"))
        .join(",");
    const params = [];
    if (cc) params.push("cc=" + list(cc));
    params.push("subject=" + encodeURIComponent(subject));
    params.push("body=" + encodeURIComponent(body));
    return `mailto:${list(to)}?${params.join("&")}`;
  }
  const firstName = (s) => String(s || "").trim().split(/\s+/)[0] || "there";

  async function loadVendorData() {
    const id = state.vendorId;
    if (!state.photoMonth) state.photoMonth = todayYmd().slice(0, 7);
    const [start, end] = monthRange(state.photoMonth);
    const [vRes, lRes] = await Promise.all([
      sb.from("vendors").select("*").eq("id", id).maybeSingle(),
      sb.from("vendor_locations").select("*").eq("vendor_id", id).order("sort_order").order("name"),
    ]);
    const err = vRes.error || lRes.error;
    if (err) throw err;
    if (!vRes.data) return null;
    const ids = lRes.data.map((l) => l.id);
    let due = [];
    let month = [];
    if (ids.length) {
      const [dRes, mRes] = await Promise.all([
        fetchDueVisits(ids),
        sb.from("location_visits").select("*").in("location_id", ids).gte("visit_date", start).lte("visit_date", end).order("visit_date"),
      ]);
      if (dRes.error || mRes.error) throw dRes.error || mRes.error;
      due = dRes.data;
      month = mRes.data;
    }
    return {
      vendor: vRes.data,
      locations: lRes.data,
      locById: Object.fromEntries(lRes.data.map((l) => [l.id, l])),
      due,
      month,
    };
  }

  function photosEmail(vendor, loc, date) {
    // Photo emails go only to the main contact; the copy list is for schedule emails.
    return mailtoLink({
      to: vendor.email,
      subject: `Photos - ${loc.name} - ${fmtDay(date)}`,
      body:
        `Hi ${firstName(vendor.contact_name)},\n\n` +
        `Attached are the photos from the cleaning at ${loc.name}${loc.address ? ` (${loc.address})` : ""} on ${fmtDay(date)}.\n\n` +
        `Thanks,\n${SIGNATURE}`,
    });
  }

  // ---------- Schedule email for a date range ----------
  // Builds the email that tells the vendor which day each property gets cleaned:
  // a short message and a plain Mon-Sun calendar with the property names. No times.
  const fmtShort = (s) => parseYmd(s).toLocaleDateString([], { month: "short", day: "numeric" });
  const fmtShortYear = (s) => parseYmd(s).toLocaleDateString([], { month: "short", day: "numeric", year: "numeric" });
  function addDays(s, n) {
    const d = parseYmd(s);
    d.setDate(d.getDate() + n);
    return ymd(d);
  }
  function rangeLabel(from, to) {
    const [ms, me] = monthRange(from.slice(0, 7));
    if (from === ms && to === me) return monthLabel(from.slice(0, 7));
    if (from.slice(0, 4) === to.slice(0, 4)) return `${fmtShort(from)} to ${fmtShortYear(to)}`;
    return `${fmtShortYear(from)} to ${fmtShortYear(to)}`;
  }
  const greetingKey = (vendorId) => `ng-schedule-greeting-${vendorId}`;
  const PENDING_KEY = "ng-schedule-email-pending";

  // { "YYYY-MM-DD": ["Name", ...] } for the active locations cleaned in the range
  async function loadScheduleDays(from, to) {
    const { locations } = state.vendorData;
    const active = locations.filter((l) => l.active);
    if (!active.length) return {};
    const byId = Object.fromEntries(active.map((l) => [l.id, l]));
    const { data, error } = await sb
      .from("location_visits")
      .select("location_id,visit_date")
      .in("location_id", active.map((l) => l.id))
      .gte("visit_date", from)
      .lte("visit_date", to)
      .order("visit_date");
    if (error) throw error;
    const order = (id) => locations.findIndex((l) => l.id === id);
    const days = {};
    for (const v of data.slice().sort((a, b) => a.visit_date.localeCompare(b.visit_date) || order(a.location_id) - order(b.location_id))) {
      (days[v.visit_date] ||= []).push(byId[v.location_id].name);
    }
    return days;
  }

  // Calendar as an HTML table with inline styles, so it looks the same in Outlook and in the preview.
  function scheduleCalendarHtml(from, to, days) {
    // Fixed pixel widths (attribute and style): Outlook on a computer ignores percent widths.
    const cell = "border:1px solid #c8ccd0;padding:6px;vertical-align:top;width:100px;height:64px;font-family:Arial,Helvetica,sans-serif;font-size:13px;";
    let d = parseYmd(from);
    d.setDate(d.getDate() - ((d.getDay() + 6) % 7)); // back to Monday
    let day = ymd(d);
    const last = parseYmd(to);
    last.setDate(last.getDate() + ((7 - last.getDay()) % 7)); // on to Sunday
    const lastDay = ymd(last);
    const head = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
      .map((n) => `<th width="100" style="border:1px solid #c8ccd0;padding:6px;width:100px;background:#f2f3f5;font-family:Arial,Helvetica,sans-serif;font-size:13px;">${n}</th>`)
      .join("");
    const rows = [];
    while (day <= lastDay) {
      const cells = [];
      for (let i = 0; i < 7; i++) {
        if (day < from || day > to) {
          cells.push(`<td width="100" style="${cell}">&nbsp;</td>`);
        } else {
          const num = day === from || day.endsWith("-01") ? fmtShort(day) : String(Number(day.slice(8)));
          const names = (days[day] || []).map((n) => `<br><b>&bull; ${esc(n)}</b>`).join("");
          cells.push(`<td width="100" style="${cell}"><span style="color:#5f6368;">${esc(num)}</span>${names}</td>`);
        }
        day = addDays(day, 1);
      }
      rows.push(`<tr>${cells.join("")}</tr>`);
    }
    return `<table width="700" style="border-collapse:collapse;width:700px;table-layout:fixed;" cellpadding="0" cellspacing="0"><tr>${head}</tr>${rows.join("")}</table>`;
  }

  function scheduleEmailParts(vendor, from, to, greeting, days) {
    const label = rangeLabel(from, to);
    const hello = greeting.trim() || `Hi ${firstName(vendor.contact_name)},`;
    const intro = `Here is the cleaning schedule for ${label}:`;
    const subject = `Cleaning Schedule - ${label} - The Nice Guy Washing Services`;
    const html =
      `<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;">` +
      `<p>${esc(hello)}</p><p>${esc(intro)}</p>` +
      scheduleCalendarHtml(from, to, days) +
      `<p><br>Thanks,<br>${esc(SIGNATURE)}</p></div>`;
    const lines = Object.keys(days)
      .filter((dt) => dt >= from && dt <= to && days[dt].length)
      .sort()
      .map((dt) => `${fmtDay(dt)}: ${days[dt].join(", ")}`);
    const text = `${hello}\n\n${intro}\n\n${lines.join("\n")}\n\nThanks,\n${SIGNATURE}`;
    return { subject, html, text };
  }

  const recipients = (s) =>
    String(s || "")
      .split(/[,;]\s*/)
      .map((a) => a.trim())
      .filter(Boolean)
      .map((address) => ({ emailAddress: { address } }));

  // Saves the email as a draft in Outlook. It does not send it.
  async function createOutlookDraft({ to, cc, subject, html }) {
    const token = await getGraphToken(MAIL_DRAFT_SCOPES);
    const res = await fetch("https://graph.microsoft.com/v1.0/me/messages", {
      method: "POST",
      headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
      body: JSON.stringify({
        subject,
        body: { contentType: "HTML", content: html },
        toRecipients: recipients(to),
        ccRecipients: recipients(cc),
      }),
    });
    if (!res.ok) throw new Error(`Outlook returned ${res.status}: ${await res.text()}`);
    return res.json();
  }

  let scheduleEmailForm = null; // { from, to, greeting, days }

  async function openScheduleEmailDialog(prefill) {
    const { vendor } = state.vendorData;
    const [ms, me] = monthRange(state.photoMonth);
    scheduleEmailForm = {
      from: prefill?.from || ms,
      to: prefill?.to || me,
      greeting: prefill?.greeting ?? localStorage.getItem(greetingKey(vendor.id)) ?? `Hi ${firstName(vendor.contact_name)},`,
      days: {},
    };
    $("schedule-email-body").innerHTML = `
      <h2>${esc(vendor.name)} schedule email</h2>
      <div class="row">
        <label>From<input type="date" data-se="from" value="${esc(scheduleEmailForm.from)}" /></label>
        <label>To<input type="date" data-se="to" value="${esc(scheduleEmailForm.to)}" /></label>
      </div>
      <label>Greeting<input type="text" data-se="greeting" value="${esc(scheduleEmailForm.greeting)}" /></label>
      <p class="muted small-text">To ${esc(vendor.email || "")}${vendor.cc_email ? `, copy ${esc(vendor.cc_email)}` : ""}</p>
      <div id="schedule-email-preview" class="email-preview"><p class="muted">Loading...</p></div>
      <div id="schedule-email-result"></div>
      <div class="dialog-actions">
        <button class="ghost" data-action="cancel">Close</button>
        <a class="btn" data-action="plain" href="#">Plain email</a>
        <button class="primary" data-action="draft">Make Outlook draft</button>
      </div>`;
    if (!$("schedule-email-dialog").open) $("schedule-email-dialog").showModal();
    await refreshScheduleEmailPreview();
  }

  async function refreshScheduleEmailPreview() {
    const f = scheduleEmailForm;
    const box = $("schedule-email-preview");
    const plain = $("schedule-email-body").querySelector('[data-action="plain"]');
    $("schedule-email-result").innerHTML = "";
    f.days = {};
    if (!f.from || !f.to || f.from > f.to) {
      box.innerHTML = '<p class="error small-text">Pick a From date on or before the To date.</p>';
      return;
    }
    if (parseYmd(f.to) - parseYmd(f.from) > 92 * 86400000) {
      box.innerHTML = '<p class="error small-text">Pick a range of three months or less.</p>';
      return;
    }
    const want = `${f.from}|${f.to}`;
    try {
      const days = await loadScheduleDays(f.from, f.to);
      if (`${scheduleEmailForm.from}|${scheduleEmailForm.to}` !== want) return; // dates changed while loading
      f.days = days;
    } catch (err) {
      box.innerHTML = `<p class="error small-text">Could not load the dates: ${esc(err.message)}</p>`;
      return;
    }
    const { vendor } = state.vendorData;
    const parts = scheduleEmailParts(vendor, f.from, f.to, f.greeting, f.days);
    const count = Object.values(f.days).reduce((n, list) => n + list.length, 0);
    box.innerHTML = `
      <div class="small-text"><b>Subject:</b> ${esc(parts.subject)}</div>
      ${count ? "" : '<p class="error small-text">No cleanings are set in these dates yet. Use Set dates first.</p>'}
      <div class="email-preview-body">${parts.html}</div>`;
    plain.href = mailtoLink({ to: vendor.email, cc: vendor.cc_email, subject: parts.subject, body: parts.text });
  }

  $("schedule-email-body").addEventListener("change", (e) => {
    const key = e.target.dataset.se;
    if (!key) return;
    scheduleEmailForm[key] = e.target.value;
    if (key === "greeting") localStorage.setItem(greetingKey(state.vendorData.vendor.id), e.target.value);
    refreshScheduleEmailPreview();
  });

  $("schedule-email-body").addEventListener("click", async (e) => {
    const btn = e.target.closest("[data-action]");
    if (!btn) return;
    const action = btn.dataset.action;
    if (action === "cancel") return $("schedule-email-dialog").close();
    if (action === "plain") {
      const f = scheduleEmailForm;
      if (!f.from || !f.to || f.from > f.to || !Object.keys(f.days).length) {
        e.preventDefault();
        toast("Pick dates that have cleanings first.");
      }
      return; // the link opens the mail app
    }
    if (action !== "draft") return;
    const f = scheduleEmailForm;
    const { vendor } = state.vendorData;
    if (!Object.keys(f.days).length) return toast("Pick dates that have cleanings first.");
    if (!(await getActiveAccount())) return toast("Connect Outlook first (top right button), or use Plain email.");
    const parts = scheduleEmailParts(vendor, f.from, f.to, f.greeting, f.days);
    btn.disabled = true;
    btn.textContent = "Saving...";
    // If Microsoft asks to approve drafts, the page leaves and comes back here. Remember the dialog.
    sessionStorage.setItem(PENDING_KEY, JSON.stringify({ vendorId: vendor.id, from: f.from, to: f.to, greeting: f.greeting, at: Date.now() }));
    try {
      const draft = await createOutlookDraft({ to: vendor.email, cc: vendor.cc_email, subject: parts.subject, html: parts.html });
      sessionStorage.removeItem(PENDING_KEY);
      $("schedule-email-result").innerHTML = `
        <p class="ok-text"><b>Saved in your Outlook Drafts.</b> Open it there, check it, and send it when you're ready.</p>
        <div class="inline-actions">
          <a class="btn small primary" href="ms-outlook://">Open Outlook app</a>
          ${draft.webLink ? `<a class="btn small" href="${esc(draft.webLink)}" target="_blank" rel="noopener">Open in browser</a>` : ""}
        </div>`;
    } catch (err) {
      if (err instanceof msal.InteractionRequiredAuthError) return; // going to Microsoft to approve
      sessionStorage.removeItem(PENDING_KEY);
      $("schedule-email-result").innerHTML = `<p class="error small-text">Outlook could not save the draft (${esc(err.message)}). Use Plain email instead.</p>`;
    } finally {
      btn.disabled = false;
      btn.textContent = "Make Outlook draft";
    }
  });

  // Back from approving drafts with Microsoft: reopen the schedule email where it was.
  function resumeScheduleEmail() {
    const raw = sessionStorage.getItem(PENDING_KEY);
    if (!raw) return;
    let p;
    try {
      p = JSON.parse(raw);
    } catch {
      return sessionStorage.removeItem(PENDING_KEY);
    }
    if (!p.at || Date.now() - p.at > 15 * 60000) return sessionStorage.removeItem(PENDING_KEY);
    if (p.vendorId !== state.vendorData?.vendor.id) return;
    sessionStorage.removeItem(PENDING_KEY);
    openScheduleEmailDialog(p);
    toast("Outlook is ready. Tap Make Outlook draft again.");
  }

  async function renderVendor() {
    const body = $("vendor-body");
    body.innerHTML = '<p class="muted">Loading...</p>';
    let data;
    try {
      data = await loadVendorData();
    } catch (err) {
      if (state.screen === "vendor")
        body.innerHTML = `<p class="error">${esc(tablesMissing(err) ? UPGRADE_MSG : "Could not load this vendor: " + err.message)}</p>`;
      return;
    }
    if (state.screen !== "vendor") return;
    if (!data) {
      $("vendor-title").textContent = "Vendor";
      body.innerHTML = '<p class="muted">This vendor was not found. <a href="#photos">Back to vendors</a></p>';
      return;
    }
    state.vendorData = data;
    const { vendor, locations, locById, due, month } = data;
    $("vendor-title").textContent = vendor.name;
    const today = todayYmd();
    const noEmail = !vendor.email;

    const dueRow = (v) => {
      const loc = locById[v.location_id] || {};
      const late = v.visit_date < today;
      return `
        <div class="visit-row ${late ? "late" : ""}">
          <div class="visit-main">
            <b>${esc(loc.name)}</b>
            <span class="muted small-text">${esc(loc.address || "")}</span>
            <span class="stamp">${late ? "Cleaned " : "Today, "}${esc(fmtDay(v.visit_date))}</span>
          </div>
          <div class="actions">
            ${noEmail ? "" : `<a class="btn small" href="${esc(photosEmail(vendor, loc, v.visit_date))}">Email photos</a>`}
            <button class="small primary" data-visit="sent" data-id="${esc(v.id)}">Photos sent</button>
          </div>
        </div>`;
    };

    const monthRow = (v) => {
      const loc = locById[v.location_id] || {};
      let status;
      if (v.photos_sent) status = `<span class="pill ok">Sent</span> <button class="small ghost" data-visit="unsent" data-id="${esc(v.id)}">Undo</button>`;
      else if (v.visit_date <= today) status = '<span class="pill orange">Photos due</span>';
      else status = '<span class="pill">Coming up</span>';
      return `
        <div class="visit-row compact">
          <div class="visit-main"><span class="stamp">${esc(fmtDay(v.visit_date))}</span><b>${esc(loc.name)}</b></div>
          <div class="actions">${status}</div>
        </div>`;
    };

    const activeLocs = locations.filter((l) => l.active);
    const scheduled = new Set(month.map((v) => v.location_id));
    const unscheduled = activeLocs.filter((l) => !scheduled.has(l.id)).length;

    body.innerHTML = `
      <div class="vendor-info">
        <div class="muted">${vendor.contact_name ? `Photos go to ${esc(vendor.contact_name)}` : "No contact yet"}${vendor.email ? ` · ${esc(vendor.email)}` : ""}${vendor.cc_email ? ` · schedule cc ${esc(vendor.cc_email)}` : ""}</div>
        <button class="small" data-action="edit-vendor">Edit vendor</button>
      </div>
      ${noEmail ? '<p class="error small-text">Add an email in Edit vendor to turn on the email buttons.</p>' : ""}

      <h3 class="section-title orange-text">Send photos${due.length ? ` (${due.length})` : ""}</h3>
      ${due.length ? due.map(dueRow).join("") : '<p class="muted">All photos sent.</p>'}

      <div class="month-nav">
        <button class="small ghost" data-action="prev-month" aria-label="Previous month">&lsaquo;</button>
        <h3>${esc(monthLabel(state.photoMonth))}</h3>
        <button class="small ghost" data-action="next-month" aria-label="Next month">&rsaquo;</button>
      </div>
      <div class="inline-actions">
        <button class="small primary" data-action="set-dates" ${activeLocs.length ? "" : "disabled"}>Set dates</button>
        ${activeLocs.length && !noEmail ? `<button class="small" data-action="schedule-email">Schedule email</button>` : ""}
      </div>
      ${
        activeLocs.length
          ? unscheduled
            ? `<p class="muted small-text">${esc(plural(unscheduled, "location"))} with no date in ${esc(monthLabel(state.photoMonth))}.</p>`
            : ""
          : '<p class="muted">No locations yet. Add them in Edit vendor.</p>'
      }
      <div style="margin-top:8px">${month.map(monthRow).join("")}</div>`;
    resumeScheduleEmail();
  }

  $("vendor-body").addEventListener("click", async (e) => {
    const btn = e.target.closest("[data-action],[data-visit]");
    if (!btn) return;
    const data = state.vendorData;
    if (btn.dataset.visit) {
      const sent = btn.dataset.visit === "sent";
      btn.disabled = true;
      const { error } = await sb
        .from("location_visits")
        .update({ photos_sent: sent, photos_sent_at: sent ? new Date().toISOString() : null })
        .eq("id", btn.dataset.id);
      if (error) {
        btn.disabled = false;
        return toast("Could not update: " + error.message);
      }
      toast(sent ? "Marked as sent" : "Marked as not sent");
      return renderVendor();
    }
    const action = btn.dataset.action;
    if (action === "prev-month" || action === "next-month") {
      state.photoMonth = shiftMonth(state.photoMonth, action === "prev-month" ? -1 : 1);
      return renderVendor();
    }
    if (action === "edit-vendor") return openVendorDialog(data);
    if (action === "set-dates") return openScheduleDialog();
    if (action === "schedule-email") return openScheduleEmailDialog();
  });

  // ---------- Monthly dates ----------
  function openScheduleDialog() {
    const { vendor, locations, month } = state.vendorData;
    const [min, max] = monthRange(state.photoMonth);
    const dateFor = (locId) => month.find((v) => v.location_id === locId)?.visit_date ?? "";
    const locs = locations.filter((l) => l.active || dateFor(l.id));
    $("schedule-body").innerHTML = `
      <h2>${esc(vendor.name)} · ${esc(monthLabel(state.photoMonth))}</h2>
      <p class="muted small-text">Pick the cleaning day for each location. Saving puts them on your Outlook calendar in orange.</p>
      ${locs
        .map(
          (l) => `
        <label class="sched-row">
          <span><b>${esc(l.name)}</b><span class="small-text">${esc(l.address || "")}</span></span>
          <input type="date" data-loc="${esc(l.id)}" min="${min}" max="${max}" value="${esc(dateFor(l.id))}" />
        </label>`
        )
        .join("")}
      <div class="dialog-actions">
        <button class="ghost" data-action="cancel">Cancel</button>
        <button class="primary" data-action="save">Save dates</button>
      </div>`;
    $("schedule-dialog").showModal();
  }

  $("schedule-body").addEventListener("click", async (e) => {
    const btn = e.target.closest("[data-action]");
    if (!btn) return;
    if (btn.dataset.action === "cancel") return $("schedule-dialog").close();
    if (btn.dataset.action !== "save") return;

    const { vendor, locById, month } = state.vendorData;
    const [min, max] = monthRange(state.photoMonth);
    const connected = !!(await getActiveAccount());
    let changed = 0;
    let outlookProblems = 0;
    let leftInOutlook = 0;
    btn.disabled = true;
    btn.textContent = "Saving...";
    try {
      for (const input of $("schedule-body").querySelectorAll("input[data-loc]")) {
        const loc = locById[input.dataset.loc];
        const newDate = input.value;
        if (newDate && (newDate < min || newDate > max)) throw new Error(`${loc.name}: pick a day in ${monthLabel(state.photoMonth)}.`);
        const existing = month.find((v) => v.location_id === loc.id);
        if ((existing?.visit_date ?? "") === newDate) continue;
        changed += 1;

        if (existing?.outlook_event_id) {
          if (connected) {
            try {
              await deleteOutlookEvent(existing.outlook_event_id);
            } catch (err) {
              console.warn(err);
              outlookProblems += 1;
            }
          } else leftInOutlook += 1;
        }
        if (!newDate) {
          const { error } = await sb.from("location_visits").delete().eq("id", existing.id);
          if (error) throw error;
          continue;
        }
        let eventId = null;
        if (connected) {
          try {
            eventId = await createOutlookAllDayEvent({
              subject: `The Nice Guy Washing Services - ${loc.name} - ${vendor.service || "Pressure Washing"}`,
              date: newDate,
              body: `${vendor.name}\n${loc.address || ""}\nEmail the photos to ${vendor.contact_name || vendor.name} the same day.`,
            });
          } catch (err) {
            console.warn(err);
            outlookProblems += 1;
          }
        }
        const { error } = existing
          ? await sb
              .from("location_visits")
              .update({ visit_date: newDate, outlook_event_id: eventId, photos_sent: false, photos_sent_at: null })
              .eq("id", existing.id)
          : await sb.from("location_visits").insert({ location_id: loc.id, visit_date: newDate, outlook_event_id: eventId });
        if (error) throw error;
      }
      $("schedule-dialog").close();
      let msg = changed ? `Saved ${plural(changed, "date")}.` : "No changes.";
      if (changed && !connected) msg += " Connect Outlook on this device to add them to your calendar.";
      if (outlookProblems) msg += ` Outlook had trouble with ${plural(outlookProblems, "event")}.`;
      if (leftInOutlook) msg += ` ${plural(leftInOutlook, "old event")} still in Outlook.`;
      toast(msg);
    } catch (err) {
      toast("Could not save: " + err.message);
    } finally {
      btn.disabled = false;
      btn.textContent = "Save dates";
      renderVendor();
    }
  });

  // ---------- Add / edit vendor ----------
  let vendorForm = null; // { id, name, contact_name, email, cc_email, service, locations: [{ id?, name, address }], removed: [] }

  function openVendorDialog(data) {
    const v = data?.vendor;
    vendorForm = {
      id: v?.id ?? null,
      name: v?.name ?? "",
      contact_name: v?.contact_name ?? "",
      email: v?.email ?? "",
      cc_email: v?.cc_email ?? "",
      service: v?.service ?? "Pressure Washing",
      locations: (data?.locations ?? []).filter((l) => l.active).map((l) => ({ id: l.id, name: l.name, address: l.address })),
      removed: [],
    };
    if (!vendorForm.locations.length) vendorForm.locations.push({ name: "", address: "" });
    renderVendorDialog();
    $("vendor-dialog").showModal();
  }

  function readVendorDialog() {
    const body = $("vendor-dialog-body");
    for (const key of ["name", "contact_name", "email", "cc_email", "service"]) {
      const el = body.querySelector(`[data-field="${key}"]`);
      if (el) vendorForm[key] = el.value;
    }
    body.querySelectorAll("[data-loc-index]").forEach((row) => {
      const loc = vendorForm.locations[Number(row.dataset.locIndex)];
      if (!loc) return;
      loc.name = row.querySelector('[data-loc-field="name"]').value;
      loc.address = row.querySelector('[data-loc-field="address"]').value;
    });
  }

  function renderVendorDialog() {
    const f = vendorForm;
    const field = (key, label, type = "text", placeholder = "") =>
      `<label>${label}<input type="${type}" data-field="${key}" value="${esc(f[key])}" placeholder="${esc(placeholder)}" /></label>`;
    $("vendor-dialog-body").innerHTML = `
      <h2>${f.id ? "Edit vendor" : "Add new vendor"}</h2>
      ${field("name", "Vendor name", "text", "Prologic")}
      <div class="row">
        ${field("contact_name", "Who gets the photos", "text", "Ari")}
        ${field("service", "Service on the calendar")}
      </div>
      ${field("email", "Their email", "email")}
      ${field("cc_email", "Copy on schedule emails (optional)", "text", "Separate several with commas")}
      <h3 class="section-title">Locations (${f.locations.length})</h3>
      ${f.locations
        .map(
          (l, i) => `
        <div class="loc-row" data-loc-index="${i}">
          <input data-loc-field="name" placeholder="Location name" value="${esc(l.name)}" />
          <input data-loc-field="address" placeholder="Address" value="${esc(l.address)}" />
          <button class="small ghost" data-action="remove-loc" data-index="${i}" aria-label="Remove location">✕</button>
        </div>`
        )
        .join("")}
      <div class="inline-actions">
        <button class="small" data-action="add-loc">+ Add one</button>
        <label class="btn small file-btn">From Excel<input type="file" accept=".xlsx,.xls,.csv" data-action="loc-file" hidden /></label>
      </div>
      <p class="muted small-text">From Excel reads the first sheet: names in the first column, addresses in the second.</p>
      <div class="dialog-actions">
        ${f.id ? '<button class="danger" data-action="delete-vendor">Delete</button><span style="flex:1"></span>' : ""}
        <button class="ghost" data-action="cancel">Cancel</button>
        <button class="primary" data-action="save">Save</button>
      </div>`;
  }

  $("vendor-dialog-body").addEventListener("change", async (e) => {
    if (e.target.dataset.action !== "loc-file" || !e.target.files[0]) return;
    readVendorDialog();
    try {
      const sheets = await readWorkbook(e.target.files[0]);
      const rows = sheets[0]?.allRows ?? [];
      const looksLikeHeader = rows[0] && /name|location|property|address/i.test(String(rows[0][0]));
      const found = rows
        .slice(looksLikeHeader ? 1 : 0)
        .map((r) => ({ name: String(r[0] ?? "").trim(), address: String(r[1] ?? "").trim() }))
        .filter((l) => l.name);
      vendorForm.locations = vendorForm.locations.filter((l) => l.id || l.name.trim() || l.address.trim());
      vendorForm.locations.push(...found);
      renderVendorDialog();
      toast(`Added ${plural(found.length, "location")} from the file`);
    } catch (err) {
      toast(err.message);
    }
  });

  $("vendor-dialog-body").addEventListener("click", async (e) => {
    const btn = e.target.closest("button[data-action]");
    if (!btn) return;
    const action = btn.dataset.action;
    if (action === "cancel") return $("vendor-dialog").close();
    readVendorDialog();

    if (action === "add-loc") {
      vendorForm.locations.push({ name: "", address: "" });
      renderVendorDialog();
      const rows = $("vendor-dialog-body").querySelectorAll('[data-loc-field="name"]');
      rows[rows.length - 1]?.focus();
      return;
    }
    if (action === "remove-loc") {
      const [gone] = vendorForm.locations.splice(Number(btn.dataset.index), 1);
      if (gone?.id) vendorForm.removed.push(gone.id);
      return renderVendorDialog();
    }
    if (action === "delete-vendor") return deleteVendor(btn);
    if (action === "save") return saveVendor(btn);
  });

  async function saveVendor(btn) {
    const f = vendorForm;
    if (!f.name.trim()) return toast("Add the vendor's name.");
    btn.disabled = true;
    try {
      const payload = {
        name: f.name.trim(),
        contact_name: f.contact_name.trim(),
        email: f.email.trim(),
        cc_email: f.cc_email.trim(),
        service: f.service.trim() || "Pressure Washing",
      };
      const { data: vendor, error } = f.id
        ? await sb.from("vendors").update(payload).eq("id", f.id).select().single()
        : await sb.from("vendors").insert(payload).select().single();
      if (error) throw error;

      const locs = f.locations
        .map((l, i) => ({ ...l, name: l.name.trim(), address: l.address.trim(), sort_order: i }))
        .filter((l) => l.name);
      for (const l of locs.filter((x) => x.id)) {
        const { error: e2 } = await sb
          .from("vendor_locations")
          .update({ name: l.name, address: l.address, sort_order: l.sort_order })
          .eq("id", l.id);
        if (e2) throw e2;
      }
      const fresh = locs.filter((x) => !x.id).map((l) => ({ vendor_id: vendor.id, name: l.name, address: l.address, sort_order: l.sort_order }));
      if (fresh.length) {
        const { error: e3 } = await sb.from("vendor_locations").insert(fresh);
        if (e3) throw e3;
      }
      // Removed locations are hidden, not deleted, so their past visits stay on record.
      if (f.removed.length) {
        const { error: e4 } = await sb.from("vendor_locations").update({ active: false }).in("id", f.removed);
        if (e4) throw e4;
      }
      $("vendor-dialog").close();
      toast(f.id ? "Vendor saved" : "Vendor added");
      const target = `#vendor/${vendor.id}`;
      if (location.hash === target) renderVendor();
      else location.hash = target;
    } catch (err) {
      toast(tablesMissing(err) ? UPGRADE_MSG : "Could not save: " + err.message);
    } finally {
      btn.disabled = false;
    }
  }

  async function deleteVendor(btn) {
    const f = vendorForm;
    if (!confirm(`Delete ${f.name} with all its locations and visits? This cannot be undone.`)) return;
    btn.disabled = true;
    try {
      // Take upcoming cleaning days off Outlook too, when this device is connected.
      if (await getActiveAccount()) {
        const { data: locs } = await sb.from("vendor_locations").select("id").eq("vendor_id", f.id);
        const ids = (locs ?? []).map((l) => l.id);
        if (ids.length) {
          const { data: upcoming } = await sb
            .from("location_visits")
            .select("outlook_event_id")
            .in("location_id", ids)
            .gte("visit_date", todayYmd())
            .not("outlook_event_id", "is", null);
          for (const v of upcoming ?? []) {
            try {
              await deleteOutlookEvent(v.outlook_event_id);
            } catch (err) {
              console.warn(err);
            }
          }
        }
      }
      const { error } = await sb.from("vendors").delete().eq("id", f.id);
      if (error) throw error;
      $("vendor-dialog").close();
      toast("Vendor deleted");
      location.hash = "photos";
    } catch (err) {
      btn.disabled = false;
      toast("Could not delete: " + err.message);
    }
  }

  // ---------- Excel / CSV ----------
  let xlsxLoading = null;
  function loadXlsx() {
    if (window.XLSX) return Promise.resolve(window.XLSX);
    xlsxLoading ??= new Promise((resolve, reject) => {
      const s = document.createElement("script");
      s.src = XLSX_URL;
      s.onload = () => resolve(window.XLSX);
      s.onerror = () => {
        xlsxLoading = null;
        s.remove();
        reject(new Error("Could not load the Excel reader. Check your connection and try again."));
      };
      document.head.appendChild(s);
    });
    return xlsxLoading;
  }

  // Each sheet as { name, header: [...], rows: [[...]], allRows: [[...]] }. The header is the first non-empty row.
  async function readWorkbook(file) {
    const XLSX = await loadXlsx();
    const wb = XLSX.read(await file.arrayBuffer(), { type: "array" });
    return wb.SheetNames.map((name) => {
      const allRows = XLSX.utils
        .sheet_to_json(wb.Sheets[name], { header: 1, defval: "", raw: false, blankrows: false })
        .map((r) => r.map((cell) => String(cell ?? "").trim()))
        .filter((r) => r.some(Boolean));
      const [head = [], ...rows] = allRows;
      const width = Math.max(head.length, ...rows.map((r) => r.length), 0);
      const seen = new Map();
      const header = Array.from({ length: width }, (_, i) => {
        let h = head[i] || `Column ${i + 1}`;
        const n = (seen.get(h) || 0) + 1;
        seen.set(h, n);
        if (n > 1) h = `${h} (${n})`;
        return h;
      });
      return { name, header, rows, allRows };
    });
  }

  // ---------- Import leads ----------
  const IMPORT_FIELDS = [
    ["skip", "Skip"],
    ["company", "Company or full name"],
    ["first_name", "First name"],
    ["last_name", "Last name"],
    ["phone", "Phone"],
    ["email", "Email"],
    ["address", "Address"],
    ["note", "Add to note"],
  ];

  function guessField(header) {
    const s = header.toLowerCase();
    if (/first/.test(s)) return "first_name";
    if (/last|surname/.test(s)) return "last_name";
    if (/e-?mail/.test(s)) return "email";
    if (/phone|cell|mobile|\btel\b|telephone/.test(s)) return "phone";
    if (/address|street|city|zip|postal|\bstate\b/.test(s)) return "address";
    if (/company|business|organi[sz]ation|institution|property|brokerage/.test(s)) return "company";
    if (/note|comment|person|contact|manager|title|role|website|office|in charge/.test(s)) return "note";
    if (/name/.test(s)) return "company";
    return "skip";
  }

  const normText = (s) => String(s || "").toLowerCase().replace(/[^a-z0-9]/g, "");
  const phone10 = (s) => String(s || "").replace(/\D/g, "").slice(-10);

  // Same name at the same phone (or address, or email) counts as a duplicate.
  function dedupeKey({ first_name, last_name, phone, address, email }) {
    const p = phone10(phone);
    return `${normText(first_name + last_name)}|${p.length === 10 ? p : normText(address) || String(email || "").toLowerCase()}`;
  }

  let imp = null; // { fileName, sheets: [{ name, header, rows, checked }], map: { header: field }, segment, stage, busy }

  function openImportDialog() {
    imp = { fileName: "", sheets: [], map: {}, segment: "commercial", stage: "new_lead", busy: false };
    renderImport();
    $("import-dialog").showModal();
  }

  function buildImport() {
    const existing = new Set(state.customers.map(dedupeKey));
    const seen = new Set();
    const out = [];
    let skipped = 0;
    let dupes = 0;
    for (const sheet of imp.sheets.filter((s) => s.checked)) {
      for (const row of sheet.rows) {
        const rec = { company: [], first_name: [], last_name: [], phone: [], email: [], address: [], note: [] };
        sheet.header.forEach((h, i) => {
          const field = imp.map[h] || "skip";
          const value = row[i] || "";
          if (field === "skip" || !value) return;
          rec[field].push(field === "note" ? `${h}: ${value}` : value);
        });
        const company = rec.company.join(" ");
        const person = [rec.first_name.join(" "), rec.last_name.join(" ")].filter(Boolean).join(" ");
        const customer = {
          first_name: company ? "" : rec.first_name.join(" "),
          last_name: company || rec.last_name.join(" "),
          phone: rec.phone[0] || "",
          email: rec.email[0] || "",
          address: rec.address.join(", "),
          segment: imp.segment,
          stage: imp.stage,
        };
        if (!customer.first_name && !customer.last_name) {
          skipped += 1;
          continue;
        }
        if (!customer.phone && !customer.email && !customer.address) {
          skipped += 1;
          continue;
        }
        const key = dedupeKey(customer);
        if (existing.has(key) || seen.has(key)) {
          dupes += 1;
          continue;
        }
        seen.add(key);
        const noteLines = [`Imported from ${imp.fileName} (${sheet.name})`];
        if (company && person) noteLines.push(`Contact: ${person}`);
        noteLines.push(...rec.note);
        out.push({ customer, note: noteLines.join("\n") });
      }
    }
    return { rows: out, skipped, dupes };
  }

  function renderImport() {
    const body = $("import-body");
    let html = `
      <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:8px">
        <h2>Import from Excel</h2>
        <button class="ghost small" data-action="cancel" aria-label="Close">✕</button>
      </div>
      <label class="btn file-btn block-btn">${imp.fileName ? "Choose another file" : "Choose an Excel or CSV file"}
        <input type="file" accept=".xlsx,.xls,.csv" id="import-file" hidden />
      </label>`;
    if (!imp.sheets.length) {
      body.innerHTML = html + '<p class="muted small-text">Works with .xlsx, .xls and .csv. You pick the sheets and columns next.</p>';
      return;
    }
    const headers = [...new Set(imp.sheets.filter((s) => s.checked).flatMap((s) => s.header))];
    const { rows, skipped, dupes } = buildImport();
    const first = rows[0];
    html += `
      <p class="muted small-text">${esc(imp.fileName)}</p>
      <h3 class="section-title">Sheets</h3>
      ${imp.sheets
        .map(
          (s, i) => `
        <label class="check-row"><input type="checkbox" data-sheet="${i}" ${s.checked ? "checked" : ""} ${s.rows.length ? "" : "disabled"} />
          <span>${esc(s.name)} <span class="muted">(${esc(plural(s.rows.length, "row"))})</span></span></label>`
        )
        .join("")}
      <h3 class="section-title">Columns</h3>
      ${headers.length ? "" : '<p class="muted">Pick at least one sheet.</p>'}
      <div class="map-grid">
        ${headers
          .map(
            (h) => `
          <span class="map-col">${esc(h)}</span>
          <select data-col="${esc(h)}">
            ${IMPORT_FIELDS.map(([k, l]) => `<option value="${k}" ${imp.map[h] === k ? "selected" : ""}>${l}</option>`).join("")}
          </select>`
          )
          .join("")}
      </div>
      <div class="row" style="margin-top:12px">
        <label>Type
          <select data-imp="segment">
            ${Object.entries(SEGMENT_LABEL).map(([k, l]) => `<option value="${k}" ${imp.segment === k ? "selected" : ""}>${l}</option>`).join("")}
          </select>
        </label>
        <label>Stage
          <select data-imp="stage">
            ${STAGES.map(([k, l]) => `<option value="${k}" ${imp.stage === k ? "selected" : ""}>${l}</option>`).join("")}
          </select>
        </label>
      </div>
      ${
        first
          ? `<h3 class="section-title">One row, as it will look</h3>
        <div class="customer-item preview-item">
          <div class="name">${esc(customerName(first.customer))}<span class="badge">${esc(STAGE_LABEL[imp.stage])}</span></div>
          <div class="meta">${esc([first.customer.phone, first.customer.email, first.customer.address].filter(Boolean).join(" · "))}</div>
          <div class="meta">${esc(first.note).replace(/\n/g, "<br>")}</div>
        </div>`
          : ""
      }
      <p class="muted small-text">${esc(plural(rows.length, "new lead"))}${skipped ? ` · ${skipped} skipped with no name, phone, email or address` : ""}${dupes ? ` · ${dupes} already in the CRM` : ""}</p>
      <div class="dialog-actions">
        <button class="ghost" data-action="cancel">Cancel</button>
        <button class="primary" data-action="import" ${rows.length && !imp.busy ? "" : "disabled"}>${imp.busy ? "Adding..." : `Add ${esc(plural(rows.length, "lead"))}`}</button>
      </div>`;
    body.innerHTML = html;
  }

  $("import-btn").addEventListener("click", openImportDialog);

  $("import-body").addEventListener("change", async (e) => {
    const t = e.target;
    if (t.id === "import-file" && t.files[0]) {
      const file = t.files[0];
      try {
        const sheets = await readWorkbook(file);
        imp.fileName = file.name;
        imp.sheets = sheets.map((s) => ({ ...s, checked: s.rows.length > 0 && !/summary/i.test(s.name) }));
        imp.map = {};
        for (const s of imp.sheets) for (const h of s.header) imp.map[h] ??= guessField(h);
      } catch (err) {
        toast("Could not read that file: " + err.message);
      }
    } else if (t.dataset.sheet !== undefined) {
      imp.sheets[Number(t.dataset.sheet)].checked = t.checked;
    } else if (t.dataset.col !== undefined) {
      imp.map[t.dataset.col] = t.value;
    } else if (t.dataset.imp) {
      imp[t.dataset.imp] = t.value;
    } else return;
    renderImport();
  });

  $("import-body").addEventListener("click", async (e) => {
    const btn = e.target.closest("button[data-action]");
    if (!btn) return;
    if (btn.dataset.action === "cancel") {
      if (!imp.busy) $("import-dialog").close();
      return;
    }
    if (btn.dataset.action !== "import" || imp.busy) return;

    const { rows } = buildImport();
    if (!rows.length) return;
    imp.busy = true;
    renderImport();
    const button = () => $("import-body").querySelector('[data-action="import"]');
    let added = 0;
    try {
      for (let i = 0; i < rows.length; i += 200) {
        const batch = rows.slice(i, i + 200).map((r) => ({ ...r, id: crypto.randomUUID() }));
        const { error } = await sb.from("customers").insert(batch.map((r) => ({ id: r.id, ...r.customer })));
        if (error) throw error;
        added += batch.length;
        const { error: noteError } = await sb.from("notes").insert(batch.map((r) => ({ customer_id: r.id, body: r.note })));
        if (noteError) throw noteError;
        if (button()) button().textContent = `Adding... ${added} of ${rows.length}`;
      }
      imp.busy = false;
      $("import-dialog").close();
      toast(`Added ${plural(added, "lead")}`);
    } catch (err) {
      imp.busy = false;
      renderImport();
      toast(`Stopped after ${plural(added, "lead")}: ${err.message}`);
    }
    if (added) {
      state.search = "";
      $("search").value = "";
      if (state.segment !== imp.segment) setSegment(imp.segment);
      await loadCustomers();
    }
  });

  // Shared with routes.js (route planner and door knocking)
  window.NG = {
    sb, state, $, esc, toast, ymd, parseYmd, fmtDay, todayYmd, plural, customerName, tablesMissing,
    getActiveAccount, getGraphToken, openDetail, loadCustomers, refreshScreen, STAGE_LABEL,
  };

  // ---------- Start ----------
  if (!configured) {
    showView("login");
    const err = $("login-error");
    err.textContent = "Setup not finished: fill in config.js first (see SETUP.md).";
    err.hidden = false;
    $("login-form").querySelector("button").disabled = true;
  } else {
    sb.auth.onAuthStateChange((_event, session) => setSession(session));
  }
})();
