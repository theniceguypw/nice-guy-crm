// Route planner and door knocking for the Nice Guy CRM.
// Free services only: OpenStreetMap map tiles, OSRM drive times, the US Census address finder,
// Census income data (through Esri's free Living Atlas), and OpenStreetMap gated-area data.
(() => {
  "use strict";

  const NG = window.NG;
  if (!NG) return;
  const { sb, $, esc, toast, ymd, parseYmd, fmtDay, todayYmd, plural, customerName, tablesMissing } = NG;

  // ---------- Settings ----------
  const DEFAULT_HOME = "1198 Venetian Way, Miami Beach, FL 33139";
  const DEFAULT_START = "08:00";
  const DEFAULT_END = "17:00";
  const KINDS = {
    job: { label: "Job", min: 60 },
    plaza: { label: "Plaza", min: 60 },
    office: { label: "Office visit", min: 15 },
    door: { label: "Door knocking", min: 120 },
    other: { label: "Stop", min: 15 },
  };
  const CUSHIONS = [
    [1, "No traffic cushion"],
    [1.15, "Light traffic (+15%)"],
    [1.3, "Normal traffic (+30%)"],
    [1.5, "Heavy traffic (+50%)"],
  ];
  const LEG_SIZE = 4; // Google Maps on a phone takes 3 stops on the way plus the last one
  const OSRM = "https://router.project-osrm.org";
  const CENSUS_GEOCODER = "https://geocoding.geo.census.gov/geocoder/locations/onelineaddress";
  const NOMINATIM = "https://nominatim.openstreetmap.org";
  const INCOME_LAYER =
    "https://services.arcgis.com/P3ePLMYs2RVChkJx/arcgis/rest/services/ACS_Median_Income_by_Race_and_Age_Selp_Emp_Boundaries/FeatureServer/2/query";
  const OVERPASS = [
    "https://overpass-api.de/api/interpreter",
    "https://overpass.kumi.systems/api/interpreter",
    "https://overpass.private.coffee/api/interpreter",
  ];
  const LEAFLET = "https://cdn.jsdelivr.net/npm/leaflet@1.9.4/dist/";
  const SOUTH_FLORIDA = [25.77, -80.19];
  // Neighborhoods with gates that still let you walk in (Juan's words: "do not avoid the ones that are semi-gated, such as belle meade").
  const SEMI_GATED = [/belle\s*meade/i];
  const INCOME_BINS = [
    [0, "#f1eef6", "Under $50k"],
    [50000, "#bdc9e1", "$50k to $75k"],
    [75000, "#74a9cf", "$75k to $100k"],
    [100000, "#2b8cbe", "$100k to $150k"],
    [150000, "#045a8d", "$150k and up"],
  ];
  const DOOR_STATUS = {
    not_home: { label: "Not home", color: "#8a96a3" },
    talked: { label: "Talked", color: "#1565c0" },
    not_interested: { label: "Not interested", color: "#c62828" },
    lead: { label: "Lead", color: "#2e7d32" },
  };

  const UPGRADE_MSG =
    "The route planner tables aren't in the database yet. Run supabase-upgrade-2026-12-routes.sql in Supabase (SQL Editor > New query > paste > Run), then reload.";

  // ---------- Small helpers ----------
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const pad2 = (n) => String(n).padStart(2, "0");
  const toMin = (hhmm) => {
    const m = /^(\d{1,2}):(\d{2})/.exec(hhmm || "");
    return m ? Number(m[1]) * 60 + Number(m[2]) : null;
  };
  const fromMin = (m) => `${pad2(Math.floor(m / 60) % 24)}:${pad2(Math.round(m % 60))}`;
  function clock(m) {
    m = Math.round(m);
    const h = Math.floor(m / 60) % 24;
    const mm = m % 60;
    return `${h % 12 || 12}:${pad2(mm)} ${h < 12 ? "AM" : "PM"}`;
  }
  function dur(m) {
    m = Math.max(0, Math.round(m));
    if (m < 60) return `${m} min`;
    return `${Math.floor(m / 60)} h${m % 60 ? ` ${m % 60} min` : ""}`;
  }
  const uid = () => (crypto.randomUUID ? crypto.randomUUID() : "s" + Date.now().toString(36) + Math.random().toString(36).slice(2));
  const hasLoc = (p) => p && Number.isFinite(p.lat) && Number.isFinite(p.lng);
  const ptKey = (p) => `${p.lat.toFixed(5)},${p.lng.toFixed(5)}`;

  function km(a, b) {
    const R = 6371;
    const dLat = ((b.lat - a.lat) * Math.PI) / 180;
    const dLng = ((b.lng - a.lng) * Math.PI) / 180;
    const x =
      Math.sin(dLat / 2) ** 2 +
      Math.cos((a.lat * Math.PI) / 180) * Math.cos((b.lat * Math.PI) / 180) * Math.sin(dLng / 2) ** 2;
    return 2 * R * Math.asin(Math.sqrt(x));
  }
  // Straight-line distance x 1.4 for the roads, at about 30 mph.
  const estimateSec = (a, b) => ((km(a, b) * 1.4) / 48) * 3600;

  function weekStart(dateStr) {
    const d = parseYmd(dateStr);
    d.setDate(d.getDate() - ((d.getDay() + 6) % 7)); // Monday
    return ymd(d);
  }
  const addDays = (dateStr, n) => {
    const d = parseYmd(dateStr);
    d.setDate(d.getDate() + n);
    return ymd(d);
  };

  async function fetchJson(url, opts = {}, ms = 15000) {
    const ctl = new AbortController();
    const t = setTimeout(() => ctl.abort(), ms);
    try {
      const res = await fetch(url, { ...opts, signal: ctl.signal });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      return await res.json();
    } finally {
      clearTimeout(t);
    }
  }

  // For services that don't allow cross-site requests (the Census address finder).
  function jsonp(url, param = "callback", ms = 12000) {
    return new Promise((resolve, reject) => {
      const name = "ngcb_" + Math.random().toString(36).slice(2);
      const s = document.createElement("script");
      const done = () => {
        clearTimeout(timer);
        delete window[name];
        s.remove();
      };
      const timer = setTimeout(() => {
        done();
        reject(new Error("timed out"));
      }, ms);
      window[name] = (data) => {
        done();
        resolve(data);
      };
      s.onerror = () => {
        done();
        reject(new Error("could not load"));
      };
      s.src = url + (url.includes("?") ? "&" : "?") + param + "=" + name;
      document.head.appendChild(s);
    });
  }

  function dialog(html) {
    $("routes-dialog-body").innerHTML = html;
    const d = $("routes-dialog");
    if (!d.open) d.showModal();
    return d;
  }
  const closeDialog = () => $("routes-dialog").open && $("routes-dialog").close();

  // ---------- Finding addresses on the map ----------
  // "18205-18299 Biscayne Blvd (Aventura)" -> "18205 Biscayne Blvd"
  function cleanAddress(a) {
    let s = String(a || "")
      .replace(/\([^)]*\)/g, " ")
      .replace(/\b(suite|ste|unit|apt|bay)\.?\s*[\w-]+/gi, " ")
      .replace(/#\s*[\w-]+/g, " ")
      .replace(/^(\d+)\s*[-–]\s*\d+\b/, "$1")
      .replace(/\s+,/g, ",")
      .replace(/\s{2,}/g, " ")
      .trim()
      .replace(/^,|,$/g, "")
      .trim();
    if (s && !/\b(FL|Florida)\b/i.test(s) && !/,.*\b\d{5}(-\d{4})?\s*$/.test(s)) s += ", FL";
    return s;
  }

  const GEO_KEY = "ng-geo-v1";
  const geoCache = (() => {
    try {
      return JSON.parse(localStorage.getItem(GEO_KEY) || "{}");
    } catch {
      return {};
    }
  })();
  function rememberGeo(key, val) {
    geoCache[key] = val;
    try {
      localStorage.setItem(GEO_KEY, JSON.stringify(geoCache));
    } catch {
      /* storage full: keep it for this visit only */
    }
  }

  let nominatimChain = Promise.resolve();
  // Nominatim asks for at most one request a second.
  function nominatim(path) {
    const run = nominatimChain.then(async () => {
      try {
        return await fetchJson(NOMINATIM + path, { headers: { Accept: "application/json" } }, 12000);
      } finally {
        await sleep(1100);
      }
    });
    nominatimChain = run.catch(() => {});
    return run;
  }

  async function geocode(address) {
    const q = cleanAddress(address);
    if (!q) return null;
    const key = q.toLowerCase();
    if (key in geoCache) return geoCache[key] ? { lat: geoCache[key][0], lng: geoCache[key][1] } : null;
    let hit = null;
    try {
      const data = await jsonp(
        `${CENSUS_GEOCODER}?address=${encodeURIComponent(q)}&benchmark=Public_AR_Current&format=jsonp`
      );
      const m = data?.result?.addressMatches?.[0];
      if (m) hit = { lat: m.coordinates.y, lng: m.coordinates.x };
    } catch (err) {
      console.warn("Census address finder", err);
    }
    if (!hit) {
      try {
        const rows = await nominatim(
          `/search?format=jsonv2&limit=1&countrycodes=us&viewbox=-80.95,27.2,-79.95,25.1&q=${encodeURIComponent(q)}`
        );
        if (rows?.[0]) hit = { lat: Number(rows[0].lat), lng: Number(rows[0].lon) };
      } catch (err) {
        console.warn("Nominatim", err);
      }
    }
    rememberGeo(key, hit ? [hit.lat, hit.lng] : 0);
    return hit;
  }

  async function reverseGeocode(lat, lng) {
    try {
      const r = await nominatim(`/reverse?format=jsonv2&zoom=18&addressdetails=1&lat=${lat}&lon=${lng}`);
      const a = r?.address || {};
      const street = [a.house_number, a.road].filter(Boolean).join(" ");
      const city = a.city || a.town || a.village || a.suburb || "";
      return [street, city].filter(Boolean).join(", ") || r?.display_name || "";
    } catch {
      return "";
    }
  }

  // Save a found spot back on the customer or plaza, so it's found right away next time.
  async function saveSpot(ref, spot) {
    if (!ref || !spot) return;
    const table = ref.type === "customer" ? "customers" : ref.type === "location" ? "vendor_locations" : null;
    if (!table) return;
    const { error } = await sb.from(table).update({ lat: spot.lat, lng: spot.lng }).eq("id", ref.id);
    if (error) console.warn("Could not save the map spot", error.message);
    if (table === "customers") {
      const c = NG.state.customers.find((x) => x.id === ref.id);
      if (c) Object.assign(c, spot);
    }
    const loc = R.locations?.find((x) => x.id === ref.id);
    if (table === "vendor_locations" && loc) Object.assign(loc, spot);
  }

  // ---------- Drive times ----------
  const driveCache = new Map(); // "lat,lng|lat,lng" -> seconds
  let driveTimesEstimated = false;

  async function loadDriveTimes(points) {
    const pts = [];
    const seen = new Set();
    for (const p of points) {
      if (!hasLoc(p) || seen.has(ptKey(p))) continue;
      seen.add(ptKey(p));
      pts.push(p);
    }
    const missing = pts.some((a) => pts.some((b) => a !== b && !driveCache.has(ptKey(a) + "|" + ptKey(b))));
    if (!missing || pts.length < 2) return;
    try {
      const coords = pts.map((p) => `${p.lng.toFixed(6)},${p.lat.toFixed(6)}`).join(";");
      const data = await fetchJson(`${OSRM}/table/v1/driving/${coords}?annotations=duration`, {}, 15000);
      if (data.code !== "Ok") throw new Error(data.code);
      pts.forEach((a, i) =>
        pts.forEach((b, j) => {
          const s = data.durations?.[i]?.[j];
          if (i !== j && Number.isFinite(s)) driveCache.set(ptKey(a) + "|" + ptKey(b), s);
        })
      );
      driveTimesEstimated = false;
    } catch (err) {
      console.warn("Drive times", err);
      driveTimesEstimated = true;
    }
  }

  function driveSec(a, b) {
    if (!hasLoc(a) || !hasLoc(b)) return 0;
    if (ptKey(a) === ptKey(b)) return 0;
    return driveCache.get(ptKey(a) + "|" + ptKey(b)) ?? estimateSec(a, b);
  }

  // ---------- The day's timeline ----------
  // Walks the stops in order: drive (with the traffic cushion), wait for a booked time, stay on site.
  function simulate(route, stops, drive = driveSec) {
    const cushion = Number(route.cushion) || 1.3;
    const start = toMin(route.start_time) ?? toMin(DEFAULT_START);
    const end = toMin(route.end_time) ?? toMin(DEFAULT_END);
    const home = { lat: route.start_lat, lng: route.start_lng };
    let t = start;
    let prev = home;
    let driveMin = 0;
    let onsiteMin = 0;
    let waitMin = 0;
    let lateCount = 0;
    let lateMin = 0;
    const legs = [];
    for (const s of stops) {
      const located = hasLoc(s);
      const d = located && hasLoc(prev) ? (drive(prev, s) / 60) * cushion : 0;
      let arrive = t + d;
      let wait = 0;
      let late = 0;
      const booked = toMin(s.fixed_time);
      if (booked != null) {
        if (arrive < booked) {
          wait = booked - arrive;
          arrive = booked;
        } else late = arrive - booked;
      }
      if (late > 0.5) {
        lateCount += 1;
        lateMin += late;
      }
      const minutes = Math.max(0, Number(s.minutes) || 0);
      const leave = arrive + minutes;
      legs.push({ stop: s, drive: d, arrive, leave, wait, late, located });
      driveMin += d;
      onsiteMin += minutes;
      waitMin += wait;
      t = leave;
      if (located) prev = s;
    }
    let backDrive = 0;
    if (route.end_home !== false && hasLoc(prev) && prev !== home) backDrive = (drive(prev, home) / 60) * cushion;
    driveMin += backDrive;
    const finish = t + backDrive;
    return { legs, start, end, finish, driveMin, onsiteMin, waitMin, backDrive, lateCount, lateMin, spare: end - finish };
  }

  // Best order: nearest stop first, then keep moving stops around while the day gets shorter.
  function bestOrder(route, stops, drive = driveSec) {
    const fixed = stops.filter((s) => s.done);
    const free = stops.filter((s) => !s.done);
    if (free.length < 2) return stops.slice();
    const cost = (order) => {
      const r = simulate(route, fixed.concat(order), drive);
      return r.finish + r.lateMin * 6 + r.lateCount * 30;
    };
    // Nearest neighbor from where the free stops begin
    const last = fixed.filter(hasLoc).pop() || { lat: route.start_lat, lng: route.start_lng };
    const left = free.slice();
    const nn = [];
    let at = last;
    while (left.length) {
      let bi = 0;
      let bd = Infinity;
      left.forEach((s, i) => {
        const d = hasLoc(s) && hasLoc(at) ? drive(at, s) : 1e7;
        if (d < bd) {
          bd = d;
          bi = i;
        }
      });
      const [s] = left.splice(bi, 1);
      nn.push(s);
      if (hasLoc(s)) at = s;
    }
    const improve = (start) => {
      let best = start.slice();
      let bestCost = cost(best);
      const t0 = Date.now();
      let better = true;
      while (better && Date.now() - t0 < 400) {
        better = false;
        // Move one stop to another place
        for (let i = 0; i < best.length; i++) {
          for (let j = 0; j < best.length; j++) {
            if (i === j) continue;
            const cand = best.slice();
            const [s] = cand.splice(i, 1);
            cand.splice(j, 0, s);
            const c = cost(cand);
            if (c < bestCost - 0.01) {
              best = cand;
              bestCost = c;
              better = true;
            }
          }
        }
        // Reverse a stretch
        for (let i = 0; i < best.length - 1; i++) {
          for (let j = i + 1; j < best.length; j++) {
            const cand = best.slice(0, i).concat(best.slice(i, j + 1).reverse(), best.slice(j + 1));
            const c = cost(cand);
            if (c < bestCost - 0.01) {
              best = cand;
              bestCost = c;
              better = true;
            }
          }
        }
      }
      return { best, bestCost };
    };
    const a = improve(nn);
    const b = improve(free);
    return fixed.concat(a.bestCost <= b.bestCost ? a.best : b.best);
  }

  // ---------- Google Maps ----------
  const gmPoint = (p) => `${p.lat.toFixed(6)},${p.lng.toFixed(6)}`;
  function gmUrl(origin, points) {
    const dest = points[points.length - 1];
    const way = points.slice(0, -1);
    let url = `https://www.google.com/maps/dir/?api=1&travelmode=driving&destination=${encodeURIComponent(gmPoint(dest))}`;
    if (origin) url += `&origin=${encodeURIComponent(gmPoint(origin))}`;
    if (way.length) url += `&waypoints=${encodeURIComponent(way.map(gmPoint).join("|"))}`;
    return url;
  }
  const goUrl = (p) => gmUrl(null, [p]);

  // Splits the stops still to do into Google Maps links a phone can open (4 stops each).
  function mapsLegs(route, stops) {
    const todo = stops.filter((s) => !s.done && hasLoc(s)).map((s) => ({ ...s, n: stops.indexOf(s) + 1 }));
    const seq = todo.slice();
    const home = { lat: route.start_lat, lng: route.start_lng, home: true };
    if (route.end_home !== false && hasLoc(home) && todo.length) seq.push(home);
    const legs = [];
    for (let i = 0; i < seq.length; i += LEG_SIZE) {
      const part = seq.slice(i, i + LEG_SIZE);
      const origin = i === 0 ? null : seq[i - 1];
      const nums = part.filter((p) => !p.home).map((p) => p.n);
      let label = nums.length ? (nums.length === 1 ? `Stop ${nums[0]}` : `Stops ${nums[0]} to ${nums[nums.length - 1]}`) : "";
      if (part[part.length - 1].home) label = label ? `${label} and home` : "Home";
      legs.push({ label, url: gmUrl(origin, part) });
    }
    return legs;
  }

  // ---------- Map library (loaded only when a map screen opens) ----------
  let leafletReady = null;
  function loadLeaflet() {
    if (window.L) return Promise.resolve();
    if (leafletReady) return leafletReady;
    leafletReady = new Promise((resolve, reject) => {
      const css = document.createElement("link");
      css.rel = "stylesheet";
      css.href = LEAFLET + "leaflet.css";
      document.head.appendChild(css);
      const s = document.createElement("script");
      s.src = LEAFLET + "leaflet.js";
      s.onload = () => resolve();
      s.onerror = () => {
        leafletReady = null;
        reject(new Error("The map didn't load. Check the connection and try again."));
      };
      document.head.appendChild(s);
    });
    return leafletReady;
  }

  function baseMap(el, center = SOUTH_FLORIDA, zoom = 11) {
    const map = L.map(el, { zoomControl: true, tap: true }).setView(center, zoom);
    L.tileLayer("https://tile.openstreetmap.org/{z}/{x}/{y}.png", {
      maxZoom: 19,
      attribution: '&copy; <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a> contributors',
    }).addTo(map);
    return map;
  }

  const numIcon = (n, cls = "") =>
    L.divIcon({ className: "", html: `<div class="map-num ${cls}">${esc(n)}</div>`, iconSize: [26, 26], iconAnchor: [13, 13] });

  // ---------- Data ----------
  async function fetchRoutes(from, to) {
    return sb.from("routes").select("*").gte("route_date", from).lte("route_date", to).order("route_date").order("created_at");
  }

  async function newRoute(date, extra = {}) {
    const home = homeSpot();
    const payload = {
      route_date: date,
      name: extra.name || `Route ${fmtDay(date)}`,
      start_time: DEFAULT_START,
      end_time: DEFAULT_END,
      start_address: home.address,
      start_lat: home.lat ?? null,
      start_lng: home.lng ?? null,
      end_home: true,
      cushion: 1.3,
      stops: extra.stops || [],
      summary: {},
    };
    return sb.from("routes").insert(payload).select().single();
  }

  function homeSpot() {
    try {
      const h = JSON.parse(localStorage.getItem("ng-home") || "null");
      if (h && h.address) return h;
    } catch {}
    return { address: DEFAULT_HOME };
  }
  const rememberHome = (h) => {
    try {
      localStorage.setItem("ng-home", JSON.stringify(h));
    } catch {}
  };

  function summaryOf(route, sim) {
    return {
      stops: route.stops.length,
      finish: fromMin(sim.finish),
      drive_min: Math.round(sim.driveMin),
      onsite_min: Math.round(sim.onsiteMin),
      spare_min: Math.round(sim.spare),
      late: sim.lateCount,
    };
  }

  function summaryLine(r) {
    const n = (r.stops || []).length;
    if (!n) return "No stops yet";
    const s = r.summary || {};
    let line = plural(n, "stop");
    if (s.finish) {
      line += ` · ${r.end_home === false ? "last stop done" : "home"} around ${clock(toMin(s.finish))}`;
      if (s.spare_min < 0) line += ` · ${dur(-s.spare_min)} over`;
    }
    return line;
  }

  // ---------- Week view ----------
  async function renderWeek(param) {
    const body = $("routes-body");
    const monday = weekStart(param && /^\d{4}-\d{2}-\d{2}$/.test(param) ? param : todayYmd());
    const sunday = addDays(monday, 6);
    body.innerHTML = '<p class="muted">Loading...</p>';
    const { data, error } = await fetchRoutes(monday, sunday);
    if (NG.state.screen !== "routes") return;
    if (error) {
      body.innerHTML = `<p class="error">${esc(tablesMissing(error) ? UPGRADE_MSG : "Could not load routes: " + error.message)}</p>`;
      return;
    }
    const label = `${parseYmd(monday).toLocaleDateString([], { month: "short", day: "numeric" })} to ${parseYmd(sunday).toLocaleDateString([], { month: "short", day: "numeric" })}`;
    let html = `
      <div class="month-nav week-nav">
        <a class="btn small" href="#routes/${addDays(monday, -7)}">&lsaquo; Last week</a>
        <h3>${esc(label)}</h3>
        <a class="btn small" href="#routes/${addDays(monday, 7)}">Next week &rsaquo;</a>
      </div>
      <p class="muted small-text">Plan each day's route here. On the day, it shows on your Today screen with a Start button.</p>`;
    for (let i = 0; i < 7; i++) {
      const day = addDays(monday, i);
      const routes = data.filter((r) => r.route_date === day);
      const isToday = day === todayYmd();
      html += `<div class="day-card ${isToday ? "today" : ""}">
        <div class="day-head"><b>${esc(fmtDay(day))}${isToday ? " · Today" : ""}</b>
          <button class="small" data-rt="plan" data-date="${day}">+ Plan route</button></div>
        ${routes
          .map(
            (r) => `<a class="route-link" href="#route/${esc(r.id)}">
              <b>${esc(r.name)}</b><span class="stamp">${esc(summaryLine(r))}</span></a>`
          )
          .join("")}
      </div>`;
    }
    html += `<a class="btn block-link" href="#knock">Door knocking map &rsaquo;</a>`;
    body.innerHTML = html;
  }

  async function planRoute(date, btn) {
    if (btn) btn.disabled = true;
    const { data, error } = await newRoute(date);
    if (btn) btn.disabled = false;
    if (error) return toast(tablesMissing(error) ? UPGRADE_MSG : "Could not make the route: " + error.message);
    location.hash = "route/" + data.id;
  }

  // ---------- One route ----------
  const R = {
    route: null,
    map: null,
    layers: null,
    tab: "crm",
    locations: null,
    vendors: null,
    events: null,
    eventsFor: null,
    crmSearch: "",
    crmSegment: "commercial",
    crmStage: "",
    showPins: true,
    saveTimer: null,
    saving: false,
    dirty: false,
    sim: null,
    lineReq: 0,
  };

  function leaveRoute() {
    if (R.dirty) saveNow();
    $("time-bar").classList.add("hidden");
    if (R.map) {
      R.map.remove();
      R.map = null;
    }
  }

  async function renderRoute(id) {
    const body = $("route-body");
    body.innerHTML = '<p class="muted">Loading...</p>';
    $("route-saved").textContent = "";
    const { data, error } = await sb.from("routes").select("*").eq("id", id).maybeSingle();
    if (NG.state.screen !== "route") return;
    if (error || !data) {
      body.innerHTML = `<p class="error">${esc(error ? (tablesMissing(error) ? UPGRADE_MSG : error.message) : "That route isn't there anymore.")}</p>`;
      return;
    }
    R.route = { ...data, stops: Array.isArray(data.stops) ? data.stops : [] };
    R.dirty = false;
    $("route-back").href = "#routes/" + weekStart(R.route.route_date);
    $("route-title").textContent = R.route.name;
    body.innerHTML = `
      <details class="route-settings" ${R.route.stops.length ? "" : "open"}>
        <summary><b>${esc(fmtDay(R.route.route_date))}</b> · <span id="rt-hours"></span></summary>
        <div class="row">
          <label>Name<input data-rf="name" value="${esc(R.route.name)}" /></label>
          <label>Day<input type="date" data-rf="route_date" value="${esc(R.route.route_date)}" /></label>
        </div>
        <div class="row">
          <label>Leave at<input type="time" data-rf="start_time" value="${esc(R.route.start_time || DEFAULT_START)}" /></label>
          <label>Done by<input type="time" data-rf="end_time" value="${esc(R.route.end_time || DEFAULT_END)}" /></label>
        </div>
        <label>Start from<input data-rf="start_address" value="${esc(R.route.start_address || "")}" placeholder="Home address" /></label>
        <div class="row">
          <label class="check-row"><input type="checkbox" data-rf="end_home" ${R.route.end_home !== false ? "checked" : ""} /> Count the drive back home</label>
          <label>Traffic<select data-rf="cushion">${CUSHIONS.map(
            ([v, l]) => `<option value="${v}" ${Number(R.route.cushion || 1.3) === v ? "selected" : ""}>${esc(l)}</option>`
          ).join("")}</select></label>
        </div>
        <div class="inline-actions">
          <button class="small" data-rt="copy">Copy to another day</button>
          <button class="small danger" data-rt="delete-route">Delete route</button>
        </div>
      </details>
      <div class="route-map" id="route-map"><p class="muted center">Loading the map...</p></div>
      <div class="map-tools">
        <label class="check-row small-text"><input type="checkbox" id="rt-pins" ${R.showPins ? "checked" : ""} /> Show CRM places on the map</label>
        <span class="muted small-text">Tap a pin or any spot on the map to add it.</span>
      </div>
      <div class="route-actions">
        <button class="small" data-rt="optimize">Best order</button>
        <span id="rt-legs"></span>
      </div>
      <div id="rt-stops"></div>
      <h3 class="section-title">Add stops</h3>
      <div class="tabs" id="rt-tabs">
        ${[
          ["calendar", "Calendar"],
          ["plazas", "Plazas"],
          ["crm", "CRM"],
          ["address", "Address"],
        ]
          .map(([k, l]) => `<button class="small tab ${R.tab === k ? "active" : ""}" data-rt="tab" data-tab="${k}">${l}</button>`)
          .join("")}
      </div>
      <div id="rt-add"></div>`;
    $("time-bar").classList.remove("hidden");
    await ensureStart();
    renderStops();
    renderAdd();
    setupRouteMap().catch((err) => ($("route-map").innerHTML = `<p class="error center">${esc(err.message)}</p>`));
    // Find any stops still missing a spot, then the drive times
    locateMissing().then(refreshTimes);
  }

  async function ensureStart() {
    const r = R.route;
    if (hasLoc({ lat: r.start_lat, lng: r.start_lng }) || !r.start_address) return;
    const spot = await geocode(r.start_address);
    if (!spot) return toast("Couldn't find the start address on the map. Check it in the route settings.");
    r.start_lat = spot.lat;
    r.start_lng = spot.lng;
    rememberHome({ address: r.start_address, lat: spot.lat, lng: spot.lng });
    markDirty();
  }

  async function locateMissing() {
    const r = R.route;
    const todo = r.stops.filter((s) => !hasLoc(s) && s.address);
    for (const s of todo) {
      const spot = await geocode(s.address);
      if (!spot || R.route !== r) continue;
      s.lat = spot.lat;
      s.lng = spot.lng;
      saveSpot(s.ref, spot);
      markDirty();
    }
  }

  async function refreshTimes() {
    if (!R.route) return;
    const r = R.route;
    await loadDriveTimes([{ lat: r.start_lat, lng: r.start_lng }, ...r.stops]);
    if (R.route !== r) return;
    renderStops();
    drawRoute();
  }

  function markDirty() {
    R.dirty = true;
    $("route-saved").textContent = "Saving...";
    clearTimeout(R.saveTimer);
    R.saveTimer = setTimeout(saveNow, 700);
  }

  async function saveNow() {
    clearTimeout(R.saveTimer);
    const r = R.route;
    if (!r || !R.dirty) return;
    R.dirty = false;
    const sim = simulate(r, r.stops);
    r.summary = summaryOf(r, sim);
    const fields = {
      name: r.name,
      route_date: r.route_date,
      start_time: r.start_time,
      end_time: r.end_time,
      start_address: r.start_address,
      start_lat: r.start_lat ?? null,
      start_lng: r.start_lng ?? null,
      end_home: r.end_home !== false,
      cushion: Number(r.cushion) || 1.3,
      stops: r.stops,
      summary: r.summary,
      updated_at: new Date().toISOString(),
    };
    const { error } = await sb.from("routes").update(fields).eq("id", r.id);
    if (R.route === r) $("route-saved").textContent = error ? "Not saved" : "Saved";
    if (error) {
      R.dirty = true;
      toast("Could not save the route: " + error.message);
    }
  }

  // The running total at the bottom of the screen.
  function renderTimeBar(sim) {
    const r = R.route;
    const bar = $("time-bar");
    const span = Math.max(1, sim.end - sim.start);
    const used = Math.min(1.25, (sim.finish - sim.start) / span);
    const over = sim.spare < -0.5;
    const tight = !over && sim.spare < 30;
    const endWord = r.end_home !== false ? "Back home" : "Last stop done";
    const stopsCount = r.stops.length;
    bar.className = `time-bar ${over ? "over" : tight ? "tight" : ""}`;
    bar.innerHTML = `
      <div class="time-main">
        <b>${stopsCount ? `${endWord} ${clock(sim.finish)}` : "No stops yet"}</b>
        <span>${
          stopsCount
            ? over
              ? `${dur(-sim.spare)} past ${clock(sim.end)}`
              : `${dur(sim.spare)} left before ${clock(sim.end)}`
            : `You have ${dur(sim.end - sim.start)} to fill`
        }</span>
      </div>
      <div class="time-track"><div class="time-fill" style="width:${Math.max(0, used * 80)}%"></div><div class="time-end"></div></div>
      <div class="time-sub">Drive ${dur(sim.driveMin)} · At stops ${dur(sim.onsiteMin)}${sim.waitMin >= 1 ? ` · Waiting ${dur(sim.waitMin)}` : ""}${
        sim.lateCount ? ` · <span class="late-text">${plural(sim.lateCount, "stop")} late</span>` : ""
      }${driveTimesEstimated ? " · drive times are rough guesses" : ""}</div>`;
    $("rt-hours") && ($("rt-hours").textContent = `${clock(sim.start)} to ${clock(sim.end)}`);
  }

  function renderStops() {
    const r = R.route;
    if (!r || !$("rt-stops")) return;
    const sim = simulate(r, r.stops);
    R.sim = sim;
    renderTimeBar(sim);
    $("rt-legs").innerHTML = mapsLegs(r, r.stops)
      .map((l) => `<a class="btn small gm" href="${esc(l.url)}" target="_blank" rel="noopener">Google Maps: ${esc(l.label)}</a>`)
      .join(" ");
    if (!r.stops.length) {
      $("rt-stops").innerHTML = `<p class="muted center">No stops yet. Add them below or tap the map.</p>`;
      updateMarkers();
      return;
    }
    $("rt-stops").innerHTML = sim.legs
      .map((leg, i) => {
        const s = leg.stop;
        const kind = KINDS[s.kind] || KINDS.other;
        const when = leg.located
          ? `${leg.drive >= 0.5 ? `${dur(leg.drive)} drive · ` : ""}arrive ${clock(leg.arrive)} · leave ${clock(leg.leave)}`
          : `<span class="late-text">Not on the map yet.</span> <button class="small" data-rt="place" data-id="${esc(s.id)}">Place it</button>`;
        const late = leg.late > 0.5 ? `<span class="late-text">Booked for ${clock(toMin(s.fixed_time))}, you'd get there ${dur(leg.late)} late</span>` : "";
        const wait = leg.wait >= 5 ? `<span class="stamp">${dur(leg.wait)} early, waiting for ${clock(toMin(s.fixed_time))}</span>` : "";
        return `<div class="stop-row ${s.done ? "done" : ""}" data-id="${esc(s.id)}">
          <div class="stop-num kind-${esc(s.kind || "other")}">${i + 1}</div>
          <div class="stop-main">
            <b>${esc(s.label || s.address || "Stop")}</b>
            <span class="stamp">${esc(kind.label)}${s.address ? " · " + esc(s.address) : ""}</span>
            <span class="stop-when">${when}</span>${late}${wait}
          </div>
          <div class="stop-ctl">
            <label class="mini">On site<input type="number" min="0" step="5" data-sf="minutes" value="${esc(s.minutes)}" /> min</label>
            <label class="mini">Booked<input type="time" data-sf="fixed_time" value="${esc(s.fixed_time || "")}" /></label>
            <div class="btn-row">
              <button class="small" data-rt="up" ${i === 0 ? "disabled" : ""} aria-label="Move up">&uarr;</button>
              <button class="small" data-rt="down" ${i === r.stops.length - 1 ? "disabled" : ""} aria-label="Move down">&darr;</button>
              ${hasLoc(s) ? `<a class="btn small" href="${esc(goUrl(s))}" target="_blank" rel="noopener">Go</a>` : ""}
              <button class="small ${s.done ? "primary" : ""}" data-rt="done">${s.done ? "Done ✓" : "Done"}</button>
              <button class="small ghost" data-rt="remove" aria-label="Remove">&times;</button>
            </div>
          </div>
        </div>`;
      })
      .join("");
    updateMarkers();
  }

  // ----- Map for one route -----
  async function setupRouteMap() {
    await loadLeaflet();
    if (NG.state.screen !== "route" || !$("route-map")) return;
    if (R.map) R.map.remove();
    $("route-map").innerHTML = "";
    const r = R.route;
    const center = hasLoc({ lat: r.start_lat, lng: r.start_lng }) ? [r.start_lat, r.start_lng] : SOUTH_FLORIDA;
    R.map = baseMap($("route-map"), center, 11);
    R.layers = { pins: L.layerGroup().addTo(R.map), stops: L.layerGroup().addTo(R.map), line: L.layerGroup().addTo(R.map) };
    R.map.on("click", (e) => {
      const div = document.createElement("div");
      div.innerHTML = `<b>Add this spot?</b><div class="pop-actions"><button class="small primary" data-pop="spot">Add stop here</button></div>`;
      div.querySelector("button").onclick = async () => {
        R.map.closePopup();
        const address = await reverseGeocode(e.latlng.lat, e.latlng.lng);
        addStop({ label: address || "Dropped pin", address, lat: e.latlng.lat, lng: e.latlng.lng, kind: "other" });
      };
      L.popup().setLatLng(e.latlng).setContent(div).openOn(R.map);
    });
    await loadPlaces();
    drawPins();
    updateMarkers(true);
    drawRoute();
  }

  function updateMarkers(fit = false) {
    if (!R.map || !R.layers) return;
    const r = R.route;
    R.layers.stops.clearLayers();
    const pts = [];
    if (hasLoc({ lat: r.start_lat, lng: r.start_lng })) {
      L.marker([r.start_lat, r.start_lng], { icon: numIcon("H", "home") })
        .bindTooltip("Start: " + (r.start_address || "home"))
        .addTo(R.layers.stops);
      pts.push([r.start_lat, r.start_lng]);
    }
    r.stops.forEach((s, i) => {
      if (!hasLoc(s)) return;
      L.marker([s.lat, s.lng], { icon: numIcon(i + 1, `kind-${s.kind || "other"} ${s.done ? "done" : ""}`) })
        .bindTooltip(`${i + 1}. ${s.label || s.address}`)
        .addTo(R.layers.stops);
      pts.push([s.lat, s.lng]);
    });
    if (fit && pts.length > 1) R.map.fitBounds(pts, { padding: [30, 30], maxZoom: 14 });
  }

  // Road line between stops (straight lines if the road service doesn't answer).
  async function drawRoute() {
    if (!R.map || !R.layers) return;
    const r = R.route;
    const pts = [{ lat: r.start_lat, lng: r.start_lng }, ...r.stops.filter(hasLoc)].filter(hasLoc);
    if (r.end_home !== false && pts.length > 1) pts.push(pts[0]);
    const req = ++R.lineReq;
    R.layers.line.clearLayers();
    if (pts.length < 2) return;
    let line = pts.map((p) => [p.lat, p.lng]);
    try {
      const coords = pts.map((p) => `${p.lng.toFixed(6)},${p.lat.toFixed(6)}`).join(";");
      const data = await fetchJson(`${OSRM}/route/v1/driving/${coords}?overview=simplified&geometries=geojson`, {}, 15000);
      if (data.code === "Ok") line = data.routes[0].geometry.coordinates.map(([x, y]) => [y, x]);
    } catch {
      /* straight lines */
    }
    if (req !== R.lineReq || !R.map) return;
    R.layers.line.clearLayers();
    L.polyline(line, { color: "#1565c0", weight: 4, opacity: 0.7 }).addTo(R.layers.line);
  }

  async function loadPlaces() {
    if (!R.locations) {
      const [locs, vends] = await Promise.all([
        sb.from("vendor_locations").select("*").eq("active", true).order("sort_order").order("name"),
        sb.from("vendors").select("id,name").order("name"),
      ]);
      R.locations = locs.error ? [] : locs.data;
      R.vendors = vends.error ? [] : vends.data;
    }
    if (!NG.state.customers.length) await NG.loadCustomers();
  }

  function drawPins() {
    if (!R.map || !R.layers) return;
    R.layers.pins.clearLayers();
    if (!R.showPins) return;
    const add = (place, color, info) => {
      const m = L.circleMarker([place.lat, place.lng], { radius: 6, color: "#fff", weight: 1.5, fillColor: color, fillOpacity: 0.9 });
      const div = document.createElement("div");
      div.innerHTML = `<b>${esc(info.label)}</b><br><span class="muted">${esc(info.address || "")}</span>
        <div class="pop-actions"><button class="small primary">Add to route</button></div>`;
      div.querySelector("button").onclick = () => {
        R.map.closePopup();
        addStop(info);
      };
      m.bindPopup(div).addTo(R.layers.pins);
    };
    for (const l of R.locations || []) if (hasLoc(l)) add(l, "#ef6c00", stopFromLocation(l));
    for (const c of NG.state.customers) if (hasLoc(c)) add(c, c.segment === "commercial" ? "#1565c0" : "#2e7d32", stopFromCustomer(c));
  }

  // ----- Making stops -----
  function stopFromLocation(l) {
    const vendor = R.vendors?.find((v) => v.id === l.vendor_id);
    return {
      label: l.name + (vendor ? ` (${vendor.name})` : ""),
      address: l.address,
      lat: l.lat,
      lng: l.lng,
      kind: "plaza",
      ref: { type: "location", id: l.id },
    };
  }
  function stopFromCustomer(c) {
    const isLead = ["new_lead", "quoted", "follow_up"].includes(c.stage);
    return {
      label: customerName(c),
      address: c.address,
      lat: c.lat,
      lng: c.lng,
      kind: c.segment === "commercial" && isLead ? "office" : "job",
      ref: { type: "customer", id: c.id },
    };
  }

  async function addStop(info, quiet = false) {
    const r = R.route;
    if (!r) return;
    if (info.ref && r.stops.some((s) => s.ref && s.ref.type === info.ref.type && s.ref.id === info.ref.id)) {
      if (!quiet) toast("That one is already on the route.");
      return false;
    }
    const kind = KINDS[info.kind] ? info.kind : "other";
    const s = {
      id: uid(),
      label: info.label || info.address || "Stop",
      address: info.address || "",
      lat: hasLoc(info) ? info.lat : null,
      lng: hasLoc(info) ? info.lng : null,
      kind,
      minutes: info.minutes ?? KINDS[kind].min,
      fixed_time: info.fixed_time || "",
      ref: info.ref || null,
      done: false,
    };
    r.stops.push(s);
    markDirty();
    renderStops();
    renderAdd(true);
    if (!hasLoc(s) && s.address) {
      const spot = await geocode(s.address);
      if (spot && R.route === r) {
        s.lat = spot.lat;
        s.lng = spot.lng;
        saveSpot(s.ref, spot);
        markDirty();
      } else if (!quiet && R.route === r) {
        await refreshTimes();
        toast(`Couldn't find "${s.address}" on the map. Tap "Place it" on the stop to set its spot.`);
        return true;
      }
    }
    await refreshTimes();
    if (!quiet && R.sim) {
      const over = R.sim.spare < -0.5;
      toast(
        `Added ${s.label}. ${r.end_home !== false ? "Home" : "Done"} around ${clock(R.sim.finish)}, ${
          over ? dur(-R.sim.spare) + " over" : dur(R.sim.spare) + " left"
        }.`
      );
    }
    return true;
  }

  // ----- Add stops panel -----
  function renderAdd(keepFocus = false) {
    const box = $("rt-add");
    if (!box || !R.route) return;
    if (keepFocus && R.tab === "address") return; // don't wipe what he's typing
    document.querySelectorAll("#rt-tabs .tab").forEach((b) => b.classList.toggle("active", b.dataset.tab === R.tab));
    const onRoute = (type, id) => R.route.stops.some((s) => s.ref && s.ref.type === type && s.ref.id === id);
    if (R.tab === "plazas") {
      if (!R.locations) {
        box.innerHTML = '<p class="muted">Loading...</p>';
        loadPlaces().then(() => renderAdd());
        return;
      }
      if (!R.locations.length) {
        box.innerHTML = '<p class="muted">No plazas yet. Add them under Commercial photos.</p>';
        return;
      }
      box.innerHTML = (R.vendors || [])
        .map((v) => {
          const locs = R.locations.filter((l) => l.vendor_id === v.id);
          if (!locs.length) return "";
          return `<h4 class="sub-title orange-text">${esc(v.name)}</h4>${locs
            .map(
              (l) => `<div class="pick-row"><div><b>${esc(l.name)}</b><span class="stamp">${esc(l.address || "No address")}</span></div>
              ${
                onRoute("location", l.id)
                  ? '<span class="pill ok">On route</span>'
                  : `<button class="small" data-rt="add-loc" data-id="${esc(l.id)}">Add</button>`
              }</div>`
            )
            .join("")}`;
        })
        .join("");
      return;
    }
    if (R.tab === "crm") {
      const q = R.crmSearch.toLowerCase();
      const list = NG.state.customers.filter(
        (c) =>
          (!R.crmSegment || c.segment === R.crmSegment) &&
          (!R.crmStage || c.stage === R.crmStage) &&
          (!q || [customerName(c), c.address, c.phone].join(" ").toLowerCase().includes(q))
      );
      const shown = list.slice(0, 40);
      const unplaced = list.filter((c) => !hasLoc(c) && c.address).length;
      box.innerHTML = `
        <div class="crm-filter">
          <input type="search" id="rt-crm-search" placeholder="Search name or address" value="${esc(R.crmSearch)}" />
          <select id="rt-crm-seg">
            <option value="">All</option>
            <option value="commercial" ${R.crmSegment === "commercial" ? "selected" : ""}>Commercial</option>
            <option value="residential" ${R.crmSegment === "residential" ? "selected" : ""}>Residential</option>
          </select>
          <select id="rt-crm-stage"><option value="">Any stage</option>${Object.entries(NG.STAGE_LABEL)
            .map(([k, l]) => `<option value="${k}" ${R.crmStage === k ? "selected" : ""}>${esc(l)}</option>`)
            .join("")}</select>
        </div>
        ${
          unplaced
            ? `<button class="small" data-rt="place-all">Show these on the map (${Math.min(unplaced, 60)}${unplaced > 60 ? " of " + unplaced : ""})</button>`
            : ""
        }
        <p class="muted small-text">${plural(list.length, "match", "matches")}${list.length > shown.length ? `, showing ${shown.length}` : ""}</p>
        ${shown
          .map(
            (c) => `<div class="pick-row"><div><b>${esc(customerName(c))}</b><span class="stamp">${esc(NG.STAGE_LABEL[c.stage] || "")} · ${esc(
              c.address || "No address"
            )}</span></div>
            ${
              onRoute("customer", c.id)
                ? '<span class="pill ok">On route</span>'
                : `<button class="small" data-rt="add-cust" data-id="${esc(c.id)}" ${c.address || hasLoc(c) ? "" : "disabled"}>Add</button>`
            }</div>`
          )
          .join("")}`;
      return;
    }
    if (R.tab === "calendar") {
      renderCalendarTab(box, onRoute);
      return;
    }
    box.innerHTML = `
      <label>Name<input id="rt-new-label" placeholder="For example: Office visit, Belle Meade knocking" /></label>
      <label>Address<input id="rt-new-address" placeholder="Street, city" /></label>
      <div class="row">
        <label>Kind<select id="rt-new-kind">${Object.entries(KINDS)
          .map(([k, v]) => `<option value="${k}">${esc(v.label)}</option>`)
          .join("")}</select></label>
        <label>Minutes there<input id="rt-new-min" type="number" min="0" step="5" value="${KINDS.job.min}" /></label>
      </div>
      <button class="primary small" data-rt="add-address">Add stop</button>`;
  }

  async function renderCalendarTab(box, onRoute) {
    const date = R.route.route_date;
    if (!(await NG.getActiveAccount())) {
      box.innerHTML = '<p class="muted">Connect Outlook (top right) to pull in that day\'s jobs and visits from your calendar.</p>';
      return;
    }
    if (R.eventsFor !== date) {
      box.innerHTML = '<p class="muted">Loading your calendar...</p>';
      try {
        R.events = await loadEvents(date);
        R.eventsFor = date;
      } catch (err) {
        box.innerHTML = `<p class="error">Could not read Outlook: ${esc(err.message)}</p>`;
        return;
      }
      if (R.tab !== "calendar" || R.route?.route_date !== date) return;
    }
    if (!R.events.length) {
      box.innerHTML = `<p class="muted">Nothing on your Outlook calendar for ${esc(fmtDay(date))}.</p>`;
      return;
    }
    const timed = R.events.filter((e) => !e.allDay && !onRoute("event", e.id));
    box.innerHTML = `
      ${timed.length > 1 ? `<button class="small" data-rt="add-all-events">Add all ${timed.length} timed events</button>` : ""}
      ${R.events
        .map(
          (e) => `<div class="pick-row"><div><b>${esc(e.subject)}</b><span class="stamp">${
            e.allDay ? "All day" : `${clock(toMin(e.start))} to ${clock(toMin(e.end))}`
          }${e.address ? " · " + esc(e.address) : " · no address"}</span></div>
          ${
            onRoute("event", e.id)
              ? '<span class="pill ok">On route</span>'
              : `<button class="small" data-rt="add-event" data-id="${esc(e.id)}">Add</button>`
          }</div>`
        )
        .join("")}`;
  }

  // That day's Outlook events, with an address when one can be found.
  async function loadEvents(date) {
    const token = await NG.getGraphToken();
    const tz = Intl.DateTimeFormat().resolvedOptions().timeZone;
    const from = parseYmd(date).toISOString();
    const to = parseYmd(addDays(date, 1)).toISOString();
    const url =
      `https://graph.microsoft.com/v1.0/me/calendarView?startDateTime=${encodeURIComponent(from)}&endDateTime=${encodeURIComponent(to)}` +
      `&$select=id,subject,start,end,isAllDay,location&$orderby=start/dateTime&$top=60`;
    const data = await fetchJson(url, { headers: { Authorization: `Bearer ${token}`, Prefer: `outlook.timezone="${tz}"` } });
    await loadPlaces();
    return (data.value || []).map((e) => {
      const loc = e.location || {};
      const a = loc.address || {};
      let address = [a.street, a.city, a.state, a.postalCode].filter(Boolean).join(", ") || loc.displayName || "";
      let ref = null;
      const subject = e.subject || "(no title)";
      const low = subject.toLowerCase();
      // A plaza night: match the plaza's name in the title
      const plaza = (R.locations || []).find((l) => l.name && low.includes(l.name.toLowerCase()));
      // A job: "The Nice Guy Washing Services - First Last - Service"
      const parts = subject.split(/\s+-\s+/);
      const person = parts.length >= 3 ? parts[1].trim().toLowerCase() : null;
      const cust = person ? NG.state.customers.find((c) => customerName(c).toLowerCase() === person) : null;
      if (!address && plaza) address = plaza.address;
      if (!address && cust) address = cust.address;
      const spotFrom = !loc.address?.street && plaza ? plaza : !loc.address?.street && cust ? cust : null;
      return {
        id: e.id,
        subject,
        allDay: !!e.isAllDay,
        start: (e.start?.dateTime || "").slice(11, 16),
        end: (e.end?.dateTime || "").slice(11, 16),
        address,
        lat: spotFrom?.lat,
        lng: spotFrom?.lng,
        kind: plaza ? "plaza" : cust ? (cust.segment === "commercial" ? "job" : "job") : "other",
        ref,
      };
    });
  }

  function eventToStop(e) {
    const minutes = e.allDay ? KINDS[e.kind]?.min ?? 60 : Math.max(5, toMin(e.end) - toMin(e.start));
    return {
      label: e.subject.replace(/^The Nice Guy Washing Services\s*-\s*/i, ""),
      address: e.address,
      lat: e.lat,
      lng: e.lng,
      kind: e.kind,
      minutes,
      fixed_time: e.allDay ? "" : e.start,
      ref: { type: "event", id: e.id },
    };
  }

  async function placeStop(id) {
    const s = R.route.stops.find((x) => x.id === id);
    if (!s) return;
    dialog(`
      <h2>Where is ${esc(s.label)}?</h2>
      <label>Address<input id="rt-place-address" value="${esc(s.address || "")}" /></label>
      <p class="muted small-text">Fix the address and tap Find, or close this and tap the right spot on the map, then "Use the last tapped spot".</p>
      <div class="dialog-actions">
        <button class="ghost" data-rt="close-dialog">Cancel</button>
        <button class="primary" data-rt="place-find" data-id="${esc(id)}">Find</button>
      </div>`);
  }

  async function geocodeMany(items, onEach) {
    let found = 0;
    let i = 0;
    const worker = async () => {
      while (i < items.length) {
        const it = items[i++];
        const spot = await geocode(it.address);
        if (spot) {
          found += 1;
          await onEach(it, spot);
        }
      }
    };
    await Promise.all([worker(), worker(), worker()]);
    return found;
  }

  // ---------- Clicks and edits on the route screens ----------
  document.addEventListener("click", async (e) => {
    const btn = e.target.closest("[data-rt]");
    if (!btn) return;
    const act = btn.dataset.rt;
    const r = R.route;
    const row = btn.closest(".stop-row");
    const idx = row && r ? r.stops.findIndex((s) => s.id === row.dataset.id) : -1;
    switch (act) {
      case "plan":
        return planRoute(btn.dataset.date, btn);
      case "tab":
        R.tab = btn.dataset.tab;
        return renderAdd();
      case "up":
      case "down": {
        if (idx < 0) return;
        const j = act === "up" ? idx - 1 : idx + 1;
        if (j < 0 || j >= r.stops.length) return;
        [r.stops[idx], r.stops[j]] = [r.stops[j], r.stops[idx]];
        markDirty();
        renderStops();
        return drawRoute();
      }
      case "remove":
        if (idx < 0) return;
        r.stops.splice(idx, 1);
        markDirty();
        renderStops();
        renderAdd();
        return drawRoute();
      case "done":
        if (idx < 0) return;
        r.stops[idx].done = !r.stops[idx].done;
        markDirty();
        return renderStops();
      case "optimize": {
        if (r.stops.length < 3) return toast("Add at least 3 stops first.");
        btn.disabled = true;
        await loadDriveTimes([{ lat: r.start_lat, lng: r.start_lng }, ...r.stops]);
        const before = simulate(r, r.stops).finish;
        r.stops = bestOrder(r, r.stops);
        const after = simulate(r, r.stops).finish;
        btn.disabled = false;
        markDirty();
        renderStops();
        drawRoute();
        return toast(after < before - 1 ? `New order saves about ${dur(before - after)}.` : "This order was already the quickest I could find.");
      }
      case "add-loc": {
        const l = R.locations.find((x) => x.id === btn.dataset.id);
        btn.disabled = true;
        if (l) await addStop(stopFromLocation(l));
        return;
      }
      case "add-cust": {
        const c = NG.state.customers.find((x) => x.id === btn.dataset.id);
        btn.disabled = true;
        if (c) await addStop(stopFromCustomer(c));
        return;
      }
      case "add-event": {
        const ev = R.events.find((x) => x.id === btn.dataset.id);
        btn.disabled = true;
        if (ev) await addStop(eventToStop(ev));
        return renderAdd();
      }
      case "add-all-events": {
        btn.disabled = true;
        for (const ev of R.events.filter((x) => !x.allDay)) await addStop(eventToStop(ev), true);
        r.stops.sort((a, b) => (toMin(a.fixed_time) ?? 9999) - (toMin(b.fixed_time) ?? 9999));
        markDirty();
        renderStops();
        renderAdd();
        drawRoute();
        return toast(`Added. ${r.end_home !== false ? "Home" : "Done"} around ${clock(R.sim.finish)}.`);
      }
      case "add-address": {
        const address = $("rt-new-address").value.trim();
        const label = $("rt-new-label").value.trim();
        if (!address) return toast("Type an address first.");
        const kind = $("rt-new-kind").value;
        const minutes = Number($("rt-new-min").value) || KINDS[kind].min;
        btn.disabled = true;
        const added = await addStop({ label: label || address, address, kind, minutes });
        btn.disabled = false;
        if (added !== false) {
          if ($("rt-new-address")) $("rt-new-address").value = "";
          if ($("rt-new-label")) $("rt-new-label").value = "";
        }
        return;
      }
      case "place-all": {
        const q = R.crmSearch.toLowerCase();
        const list = NG.state.customers
          .filter(
            (c) =>
              !hasLoc(c) &&
              c.address &&
              (!R.crmSegment || c.segment === R.crmSegment) &&
              (!R.crmStage || c.stage === R.crmStage) &&
              (!q || [customerName(c), c.address, c.phone].join(" ").toLowerCase().includes(q))
          )
          .slice(0, 60);
        btn.disabled = true;
        btn.textContent = `Finding ${list.length} on the map...`;
        const found = await geocodeMany(list, (c, spot) => saveSpot({ type: "customer", id: c.id }, spot));
        drawPins();
        renderAdd();
        return toast(`Placed ${found} of ${list.length} on the map.${found < list.length ? " The rest need a clearer address." : ""}`);
      }
      case "place":
        return placeStop(btn.dataset.id);
      case "place-find": {
        const s = r.stops.find((x) => x.id === btn.dataset.id);
        const address = $("rt-place-address").value.trim();
        btn.disabled = true;
        const spot = await geocode(address);
        btn.disabled = false;
        if (!spot) return toast("Still can't find it. Close this and tap the spot on the map instead.");
        Object.assign(s, { address, lat: spot.lat, lng: spot.lng });
        saveSpot(s.ref, spot);
        closeDialog();
        markDirty();
        return refreshTimes().then(() => updateMarkers(true));
      }
      case "close-dialog":
        return closeDialog();
      case "copy":
        return dialog(`
          <h2>Copy this route</h2>
          <label>To which day?<input type="date" id="rt-copy-date" value="${esc(addDays(r.route_date, 7))}" /></label>
          <div class="dialog-actions">
            <button class="ghost" data-rt="close-dialog">Cancel</button>
            <button class="primary" data-rt="copy-go">Copy</button>
          </div>`);
      case "copy-go": {
        const date = $("rt-copy-date").value;
        if (!date) return;
        btn.disabled = true;
        await saveNow();
        const { data, error } = await sb
          .from("routes")
          .insert({
            route_date: date,
            name: r.name,
            start_time: r.start_time,
            end_time: r.end_time,
            start_address: r.start_address,
            start_lat: r.start_lat,
            start_lng: r.start_lng,
            end_home: r.end_home !== false,
            cushion: r.cushion,
            stops: r.stops
              .filter((s) => !s.ref || s.ref.type !== "event")
              .map((s) => ({ ...s, id: uid(), done: false })),
            summary: r.summary,
          })
          .select()
          .single();
        closeDialog();
        if (error) return toast("Could not copy: " + error.message);
        toast(`Copied to ${fmtDay(date)}. Calendar events weren't copied.`);
        location.hash = "route/" + data.id;
        return;
      }
      case "delete-route": {
        if (!confirm(`Delete "${r.name}"?`)) return;
        R.dirty = false;
        clearTimeout(R.saveTimer);
        const { error } = await sb.from("routes").delete().eq("id", r.id);
        if (error) return toast("Could not delete: " + error.message);
        const week = weekStart(r.route_date);
        R.route = null;
        location.hash = "routes/" + week;
        return toast("Route deleted");
      }
    }
    return knockClick(act, btn);
  });

  document.addEventListener("change", (e) => {
    const el = e.target;
    if (el.id === "rt-pins") {
      R.showPins = el.checked;
      return drawPins();
    }
    if (el.id === "rt-crm-seg") {
      R.crmSegment = el.value;
      return renderAdd();
    }
    if (el.id === "rt-crm-stage") {
      R.crmStage = el.value;
      return renderAdd();
    }
    if (el.id === "rt-new-kind") {
      $("rt-new-min").value = KINDS[el.value].min;
      return;
    }
    const r = R.route;
    if (!r) return;
    if (el.dataset.rf) {
      const f = el.dataset.rf;
      if (f === "end_home") r.end_home = el.checked;
      else if (f === "cushion") r.cushion = Number(el.value);
      else r[f] = el.value;
      if (f === "name") $("route-title").textContent = r.name;
      if (f === "route_date") {
        $("route-back").href = "#routes/" + weekStart(r.route_date);
        R.eventsFor = null;
        if (R.tab === "calendar") renderAdd();
      }
      markDirty();
      if (f === "start_address") {
        r.start_lat = null;
        r.start_lng = null;
        ensureStart().then(() => refreshTimes().then(() => updateMarkers(true)));
        return;
      }
      renderStops();
      if (f === "end_home") drawRoute();
      return;
    }
    if (el.dataset.sf) {
      const row = el.closest(".stop-row");
      const s = r.stops.find((x) => x.id === row?.dataset.id);
      if (!s) return;
      s[el.dataset.sf] = el.dataset.sf === "minutes" ? Math.max(0, Number(el.value) || 0) : el.value;
      markDirty();
      renderStops();
    }
  });

  let searchTimer = null;
  document.addEventListener("input", (e) => {
    if (e.target.id !== "rt-crm-search") return;
    R.crmSearch = e.target.value;
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => {
      const pos = e.target.selectionStart;
      renderAdd();
      const box = $("rt-crm-search");
      box.focus();
      try {
        box.setSelectionRange(pos, pos);
      } catch {}
    }, 250);
  });

  // ---------- Today screen and home tile ----------
  async function todayHtml() {
    try {
      const today = todayYmd();
      const { data, error } = await fetchRoutes(today, today);
      if (error || !data.length) return "";
      return (
        `<h3 class="section-title">Today's routes</h3>` +
        data
          .map((r) => {
            const stops = Array.isArray(r.stops) ? r.stops : [];
            const legs = mapsLegs(r, stops);
            const left = stops.filter((s) => !s.done).length;
            return `<div class="today-item route-today">
              <a class="today-main" href="#route/${esc(r.id)}">
                <b>${esc(r.name)}</b>
                <span class="today-title">${esc(summaryLine(r))}</span>
                <span class="stamp">${left === stops.length ? "Not started" : `${plural(left, "stop")} left`}</span>
              </a>
              <div class="actions">
                ${legs.length ? `<a class="btn small primary" href="${esc(legs[0].url)}" target="_blank" rel="noopener">Start</a>` : ""}
                <a class="btn small" href="#route/${esc(r.id)}">Open</a>
              </div>
            </div>`;
          })
          .join("")
      );
    } catch {
      return "";
    }
  }

  async function weekTile() {
    const monday = weekStart(todayYmd());
    const { data, error } = await fetchRoutes(todayYmd(), addDays(monday, 6));
    if (error) return tablesMissing(error) ? "Needs the database upgrade" : "Plan your week";
    if (!data.length) return "Plan your week";
    return `${plural(data.length, "route")} ahead this week`;
  }

  // ---------- Door knocking ----------
  const K = {
    map: null,
    mode: "look",
    showIncome: true,
    showGated: true,
    showDoors: true,
    layers: null,
    tracts: new Map(), // GEOID -> {income, rings}
    cells: new Set(),
    gated: new Map(), // osm id -> {name, rings, gate}
    gatedCells: new Set(),
    marks: [],
    doors: [],
    drawPts: [],
    pendingDoor: null,
    loadTimer: null,
    lastTap: null,
  };

  async function renderKnock() {
    const body = $("knock-body");
    body.innerHTML = `
      <div class="knock-tools">
        <button class="small mode active" data-rt="mode" data-mode="look">Look</button>
        <button class="small mode" data-rt="mode" data-mode="door">Mark doors</button>
        <button class="small mode" data-rt="mode" data-mode="draw">Draw an area</button>
        <button class="small" data-rt="locate">My location</button>
      </div>
      <div class="knock-tools">
        <label class="check-row small-text"><input type="checkbox" id="k-income" ${K.showIncome ? "checked" : ""}/> Income</label>
        <label class="check-row small-text"><input type="checkbox" id="k-gated" ${K.showGated ? "checked" : ""}/> Gated areas</label>
        <label class="check-row small-text"><input type="checkbox" id="k-doors" ${K.showDoors ? "checked" : ""}/> Doors</label>
      </div>
      <p class="muted small-text" id="k-hint"></p>
      <div class="knock-map" id="knock-map"><p class="muted center">Loading the map...</p></div>
      <div class="legend" id="k-legend"></div>
      <div class="draw-bar hidden" id="k-draw"></div>`;
    setMode("look");
    renderLegend();
    try {
      await loadLeaflet();
    } catch (err) {
      $("knock-map").innerHTML = `<p class="error center">${esc(err.message)}</p>`;
      return;
    }
    if (NG.state.screen !== "knock") return;
    if (K.map) K.map.remove();
    $("knock-map").innerHTML = "";
    const saved = (() => {
      try {
        return JSON.parse(localStorage.getItem("ng-knock-view") || "null");
      } catch {
        return null;
      }
    })();
    K.map = baseMap($("knock-map"), saved?.c || SOUTH_FLORIDA, saved?.z || 13);
    K.layers = {
      income: L.layerGroup().addTo(K.map),
      gated: L.layerGroup().addTo(K.map),
      marks: L.layerGroup().addTo(K.map),
      doors: L.layerGroup().addTo(K.map),
      draw: L.layerGroup().addTo(K.map),
      me: L.layerGroup().addTo(K.map),
    };
    K.map.on("click", (e) => knockMapTap(e.latlng));
    K.map.on("moveend", () => {
      const c = K.map.getCenter();
      try {
        localStorage.setItem("ng-knock-view", JSON.stringify({ c: [c.lat, c.lng], z: K.map.getZoom() }));
      } catch {}
      clearTimeout(K.loadTimer);
      K.loadTimer = setTimeout(loadVisibleLayers, 450);
    });
    await Promise.all([loadMarks(), loadDoors()]);
    drawDoors();
    loadVisibleLayers();
  }

  function setMode(mode) {
    K.mode = mode;
    document.querySelectorAll(".knock-tools .mode").forEach((b) => b.classList.toggle("active", b.dataset.mode === mode));
    const hint = {
      look: "Tap anywhere to see the area's income and whether it's gated, or to plan knocking there.",
      door: "Tap a house to mark it: not home, talked, not interested, or make it a lead.",
      draw: "Tap around the edge of a neighborhood, then Finish. Mark it gated (skip it) or open (OK to knock).",
    }[mode];
    if ($("k-hint")) $("k-hint").textContent = hint;
    if (mode !== "draw") {
      K.drawPts = [];
      K.layers?.draw.clearLayers();
      $("k-draw")?.classList.add("hidden");
    } else renderDrawBar();
  }

  function renderLegend() {
    const el = $("k-legend");
    if (!el) return;
    el.innerHTML = `
      ${K.showIncome ? `<div class="legend-row"><b>Median household income</b> ${INCOME_BINS.map(
        ([, c, l]) => `<span class="key"><i style="background:${c}"></i>${esc(l)}</span>`
      ).join("")}</div>` : ""}
      ${K.showGated ? `<div class="legend-row"><span class="key"><i class="gated"></i>Gated, skip</span><span class="key"><i class="open"></i>Semi-gated, OK to knock</span><span class="key"><i class="gate-dot"></i>Private gate</span></div>` : ""}
      ${K.showDoors ? `<div class="legend-row">${Object.values(DOOR_STATUS)
        .map((d) => `<span class="key"><i class="dot" style="background:${d.color}"></i>${esc(d.label)}</span>`)
        .join("")}</div>` : ""}
      <div class="legend-row muted small-text">Income: US Census, 2018 to 2022 averages by census tract. Gated areas: OpenStreetMap plus your own marks.</div>`;
  }

  function loadVisibleLayers() {
    if (!K.map) return;
    const z = K.map.getZoom();
    const notes = [];
    if (K.showIncome) {
      if (z >= 11) loadIncome();
      else notes.push("Zoom in to see income shading.");
    }
    if (K.showGated) {
      if (z >= 14) loadGated();
      else notes.push("Zoom in closer to see gated areas.");
    }
    drawIncome();
    drawGated();
    if ($("k-hint") && notes.length) $("k-hint").textContent = notes.join(" ");
    else setMode(K.mode);
  }

  // Census tracts in 0.1 degree cells, fetched once per visit.
  async function loadIncome() {
    const b = K.map.getBounds();
    const cells = [];
    for (let x = Math.floor(b.getWest() * 10); x <= Math.floor(b.getEast() * 10); x++)
      for (let y = Math.floor(b.getSouth() * 10); y <= Math.floor(b.getNorth() * 10); y++) {
        const key = `${x}:${y}`;
        if (!K.cells.has(key)) cells.push([key, x / 10, y / 10]);
      }
    if (cells.length > 16) return;
    for (const [key, x, y] of cells) {
      K.cells.add(key);
      try {
        await loadIncomeCell(x, y);
      } catch (err) {
        K.cells.delete(key);
        console.warn("Income data", err);
        toast("The income data didn't load. Try again in a bit.");
        break;
      }
      drawIncome();
    }
  }

  async function loadIncomeCell(x, y) {
    const env = JSON.stringify({ xmin: x, ymin: y, xmax: x + 0.1, ymax: y + 0.1, spatialReference: { wkid: 4326 } });
    for (let offset = 0; offset < 600; offset += 50) {
      const url =
        `${INCOME_LAYER}?where=1%3D1&geometry=${encodeURIComponent(env)}&geometryType=esriGeometryEnvelope&spatialRel=esriSpatialRelIntersects` +
        `&outFields=GEOID,B19049_001E&returnGeometry=true&outSR=4326&geometryPrecision=5&maxAllowableOffset=0.0003` +
        `&resultOffset=${offset}&resultRecordCount=50&f=json`;
      let data;
      try {
        data = await fetchJson(url, {}, 20000);
      } catch {
        data = await jsonp(url, "callback", 20000);
      }
      if (data.error) throw new Error(data.error.message || "income service error");
      for (const f of data.features || []) {
        const id = f.attributes.GEOID;
        if (!id || K.tracts.has(id)) continue;
        const v = f.attributes.B19049_001E;
        K.tracts.set(id, {
          income: Number.isFinite(v) && v > 0 ? v : null,
          rings: (f.geometry?.rings || []).map((ring) => ring.map(([lng, lat]) => [lat, lng])),
          drawn: false,
        });
      }
      if (!data.exceededTransferLimit && (data.features || []).length < 50) break;
    }
  }

  const incomeColor = (v) => {
    let c = null;
    for (const [min, color] of INCOME_BINS) if (v >= min) c = color;
    return c;
  };

  function drawIncome() {
    if (!K.layers) return;
    if (!K.showIncome) {
      K.layers.income.clearLayers();
      K.tracts.forEach((t) => (t.drawn = false));
      return;
    }
    K.tracts.forEach((t) => {
      if (t.drawn || t.income == null || !t.rings.length) return;
      L.polygon(t.rings, { stroke: true, color: "#ffffff", weight: 0.5, fillColor: incomeColor(t.income), fillOpacity: 0.45, interactive: false }).addTo(K.layers.income);
      t.drawn = true;
    });
  }

  // OpenStreetMap: private residential areas, places tagged gated, and private gates.
  async function loadGated() {
    const b = K.map.getBounds();
    const s = Math.floor(b.getSouth() * 50) / 50;
    const w = Math.floor(b.getWest() * 50) / 50;
    const n = Math.ceil(b.getNorth() * 50) / 50;
    const e = Math.ceil(b.getEast() * 50) / 50;
    const key = [s, w, n, e].join(",");
    if (K.gatedCells.has(key)) return;
    for (const k of K.gatedCells) {
      const [s2, w2, n2, e2] = k.split(",").map(Number);
      if (s >= s2 && w >= w2 && n <= n2 && e <= e2) return;
    }
    K.gatedCells.add(key);
    const bb = `${s},${w},${n},${e}`;
    const query = `[out:json][timeout:25];(
      way["landuse"="residential"]["access"~"^(private|no)$"](${bb});
      relation["landuse"="residential"]["access"~"^(private|no)$"](${bb});
      way["gated"="yes"](${bb});
      relation["gated"="yes"](${bb});
      node["barrier"="gate"]["access"~"^(private|no)$"](${bb});
    );out geom;`;
    let data = null;
    for (const url of OVERPASS) {
      try {
        data = await fetchJson(url, { method: "POST", body: "data=" + encodeURIComponent(query), headers: { "Content-Type": "application/x-www-form-urlencoded" } }, 30000);
        if (data && Array.isArray(data.elements)) break;
        data = null;
      } catch (err) {
        console.warn("Gated areas from", url, err);
      }
    }
    if (!data) {
      K.gatedCells.delete(key);
      if ($("k-hint")) $("k-hint").textContent = "The free gated-area map data isn't answering right now. Your own marks still show. Try again later.";
      return;
    }
    for (const el of data.elements) {
      const id = `${el.type}/${el.id}`;
      if (K.gated.has(id)) continue;
      const name = el.tags?.name || "";
      if (el.type === "node") K.gated.set(id, { id, name, gate: [el.lat, el.lon] });
      else if (el.type === "way" && el.geometry?.length > 2) {
        const ring = el.geometry.map((p) => [p.lat, p.lon]);
        const closed = ptKey({ lat: ring[0][0], lng: ring[0][1] }) === ptKey({ lat: ring[ring.length - 1][0], lng: ring[ring.length - 1][1] });
        if (closed) K.gated.set(id, { id, name, rings: [ring] });
      } else if (el.type === "relation") {
        const rings = (el.members || []).filter((m) => m.role === "outer" && m.geometry?.length > 2).map((m) => m.geometry.map((p) => [p.lat, p.lon]));
        if (rings.length) K.gated.set(id, { id, name, rings });
      }
    }
    drawGated();
  }

  function gatedStatus(g) {
    const mark = K.marks.find((m) => m.osm_id === g.id);
    if (mark) return mark.status;
    if (g.name && SEMI_GATED.some((re) => re.test(g.name))) return "open";
    return "gated";
  }

  function drawGated() {
    if (!K.layers) return;
    K.layers.gated.clearLayers();
    K.layers.marks.clearLayers();
    if (!K.showGated) return;
    for (const g of K.gated.values()) {
      if (g.gate) {
        L.circleMarker(g.gate, { radius: 4, color: "#b71c1c", weight: 1, fillColor: "#e53935", fillOpacity: 0.9, interactive: false }).addTo(K.layers.gated);
        continue;
      }
      const open = gatedStatus(g) === "open";
      L.polygon(g.rings, areaStyle(open)).addTo(K.layers.gated);
    }
    for (const m of K.marks) {
      if (!Array.isArray(m.geometry) || m.geometry.length < 3) continue;
      L.polygon(m.geometry, areaStyle(m.status === "open")).addTo(K.layers.marks);
    }
  }
  const areaStyle = (open) => ({
    color: open ? "#2e7d32" : "#c62828",
    weight: 2,
    dashArray: open ? "6 4" : null,
    fillColor: open ? "#66bb6a" : "#e53935",
    fillOpacity: 0.18,
    interactive: false,
  });

  async function loadMarks() {
    const { data, error } = await sb.from("area_marks").select("*").order("created_at");
    if (error) {
      if (tablesMissing(error)) toast(UPGRADE_MSG);
      K.marks = [];
      return;
    }
    K.marks = data;
  }

  async function loadDoors() {
    const { data, error } = await sb.from("doors").select("*").order("updated_at");
    K.doors = error ? [] : data;
  }

  function drawDoors() {
    if (!K.layers) return;
    K.layers.doors.clearLayers();
    if (!K.showDoors) return;
    for (const d of K.doors) {
      const st = DOOR_STATUS[d.status] || DOOR_STATUS.not_home;
      const m = L.circleMarker([d.lat, d.lng], { radius: 8, color: "#fff", weight: 2, fillColor: st.color, fillOpacity: 0.95 });
      m.on("click", (e) => {
        L.DomEvent.stopPropagation(e);
        doorDialog(d);
      });
      m.bindTooltip(`${st.label}${d.address ? " · " + d.address : ""}`);
      m.addTo(K.layers.doors);
    }
  }

  function inRing(pt, ring) {
    let inside = false;
    for (let i = 0, j = ring.length - 1; i < ring.length; j = i++) {
      const [yi, xi] = ring[i];
      const [yj, xj] = ring[j];
      if (yi > pt[0] !== yj > pt[0] && pt[1] < ((xj - xi) * (pt[0] - yi)) / (yj - yi) + xi) inside = !inside;
    }
    return inside;
  }
  const inRings = (pt, rings) => rings.reduce((acc, ring) => (inRing(pt, ring) ? !acc : acc), false);

  function knockMapTap(latlng) {
    const pt = [latlng.lat, latlng.lng];
    if (K.mode === "door") return doorDialog({ lat: latlng.lat, lng: latlng.lng, status: "not_home", note: "", address: "" });
    if (K.mode === "draw") {
      K.drawPts.push(pt);
      K.layers.draw.clearLayers();
      L.polyline(K.drawPts.concat(K.drawPts.length > 2 ? [K.drawPts[0]] : []), { color: "#6a1b9a", weight: 3 }).addTo(K.layers.draw);
      K.drawPts.forEach((p) => L.circleMarker(p, { radius: 4, color: "#6a1b9a", interactive: false }).addTo(K.layers.draw));
      return renderDrawBar();
    }
    // Look: what's here
    K.lastTap = pt;
    let tract = null;
    for (const t of K.tracts.values()) if (t.rings.length && inRings(pt, t.rings)) tract = t;
    const areas = [];
    for (const g of K.gated.values()) if (g.rings && inRings(pt, g.rings)) areas.push({ osm: g, status: gatedStatus(g), name: g.name });
    for (const m of K.marks) if (Array.isArray(m.geometry) && m.geometry.length > 2 && inRing(pt, m.geometry)) areas.push({ mark: m, status: m.status, name: m.name });
    const div = document.createElement("div");
    let html = tract
      ? `<b>Median household income: ${tract.income == null ? "not reported" : "$" + Math.round(tract.income).toLocaleString()}</b>`
      : K.showIncome
      ? '<span class="muted">No income data here yet.</span>'
      : "";
    for (const a of areas) {
      const label = a.status === "open" ? "Semi-gated, OK to knock" : "Gated, skip it";
      html += `<div class="pop-area ${a.status}"><b>${esc(a.name || (a.mark ? "Your area" : "Gated area"))}</b><br>${label}${a.osm ? " (map data)" : " (your mark)"}
        <div class="pop-actions">${
          a.osm
            ? a.status === "open"
              ? `<button class="small" data-k="osm-gated" data-id="${esc(a.osm.id)}">Mark gated</button>`
              : `<button class="small" data-k="osm-open" data-id="${esc(a.osm.id)}">Mark semi-gated</button>`
            : `<button class="small" data-k="mark-flip" data-id="${esc(a.mark.id)}">${a.status === "open" ? "Mark gated" : "Mark semi-gated"}</button>
               <button class="small ghost" data-k="mark-delete" data-id="${esc(a.mark.id)}">Delete</button>`
        }</div></div>`;
    }
    html += `<div class="pop-actions"><button class="small primary" data-k="plan-here">Plan knocking here</button></div>`;
    div.innerHTML = html;
    div.addEventListener("click", (ev) => {
      const b = ev.target.closest("[data-k]");
      if (b) popupAction(b.dataset.k, b.dataset.id, latlng);
    });
    L.popup({ maxWidth: 260 }).setLatLng(latlng).setContent(div).openOn(K.map);
  }

  async function popupAction(act, id, latlng) {
    K.map.closePopup();
    if (act === "osm-open" || act === "osm-gated") {
      const g = K.gated.get(id);
      const existing = K.marks.find((m) => m.osm_id === id);
      const status = act === "osm-open" ? "open" : "gated";
      const builtIn = g?.name && SEMI_GATED.some((re) => re.test(g.name)) ? "open" : "gated";
      let error;
      if (existing && status === builtIn) ({ error } = await sb.from("area_marks").delete().eq("id", existing.id));
      else if (existing) ({ error } = await sb.from("area_marks").update({ status }).eq("id", existing.id));
      else ({ error } = await sb.from("area_marks").insert({ name: g?.name || "", status, osm_id: id, geometry: null }));
      if (error) return toast("Could not save: " + error.message);
      await loadMarks();
      drawGated();
      return toast(status === "open" ? "Marked semi-gated. It stays on your knocking map." : "Marked gated. Skip it.");
    }
    if (act === "mark-flip") {
      const m = K.marks.find((x) => x.id === id);
      const { error } = await sb.from("area_marks").update({ status: m.status === "open" ? "gated" : "open" }).eq("id", id);
      if (error) return toast("Could not save: " + error.message);
      await loadMarks();
      return drawGated();
    }
    if (act === "mark-delete") {
      if (!confirm("Delete this area?")) return;
      const { error } = await sb.from("area_marks").delete().eq("id", id);
      if (error) return toast("Could not delete: " + error.message);
      await loadMarks();
      return drawGated();
    }
    if (act === "plan-here") {
      K.lastTap = [latlng.lat, latlng.lng];
      const tomorrow = addDays(todayYmd(), 1);
      dialog(`
        <h2>Plan door knocking here</h2>
        <label>Name<input id="k-plan-label" placeholder="Neighborhood name" /></label>
        <div class="row">
          <label>Day<input type="date" id="k-plan-date" value="${tomorrow}" /></label>
          <label>Minutes<input type="number" id="k-plan-min" min="15" step="15" value="${KINDS.door.min}" /></label>
        </div>
        <p class="muted small-text">It goes on that day's route, or a new route if the day has none.</p>
        <div class="dialog-actions">
          <button class="ghost" data-rt="close-dialog">Cancel</button>
          <button class="primary" data-rt="k-plan-go">Add to route</button>
        </div>`);
      reverseGeocode(latlng.lat, latlng.lng).then((a) => {
        K.lastAddress = a;
        const el = $("k-plan-label");
        if (el && !el.value) el.placeholder = a || "Neighborhood name";
      });
    }
  }

  function renderDrawBar() {
    const bar = $("k-draw");
    if (!bar) return;
    bar.classList.remove("hidden");
    bar.innerHTML = `<span>${plural(K.drawPts.length, "point")}</span>
      <button class="small" data-rt="draw-undo" ${K.drawPts.length ? "" : "disabled"}>Undo</button>
      <button class="small primary" data-rt="draw-finish" ${K.drawPts.length > 2 ? "" : "disabled"}>Finish</button>
      <button class="small ghost" data-rt="mode" data-mode="look">Cancel</button>`;
  }

  function doorDialog(d) {
    K.pendingDoor = { ...d };
    const st = d.status || "not_home";
    dialog(`
      <h2>${d.id ? "This door" : "Mark this door"}</h2>
      <label>Address<input id="k-door-address" value="${esc(d.address || "")}" placeholder="Finding the address..." /></label>
      <div class="status-pick">${Object.entries(DOOR_STATUS)
        .map(
          ([k, v]) => `<label class="status-opt"><input type="radio" name="k-door-status" value="${k}" ${k === st ? "checked" : ""}/>
            <span style="border-color:${v.color}">${esc(k === "lead" && !d.customer_id ? "Make lead" : v.label)}</span></label>`
        )
        .join("")}</div>
      <div id="k-lead-fields" class="${st === "lead" && !d.customer_id ? "" : "hidden"}">
        <div class="row">
          <label>First name<input id="k-lead-first" /></label>
          <label>Last name<input id="k-lead-last" /></label>
        </div>
        <div class="row">
          <label>Phone<input id="k-lead-phone" type="tel" /></label>
          <label>Email<input id="k-lead-email" type="email" /></label>
        </div>
      </div>
      <label>Note<textarea id="k-door-note" rows="2">${esc(d.note || "")}</textarea></label>
      ${d.customer_id ? `<button class="small" data-rt="k-open-customer" data-id="${esc(d.customer_id)}">Open the customer</button>` : ""}
      <div class="dialog-actions">
        ${d.id ? '<button class="ghost danger-text" data-rt="k-door-delete">Delete</button>' : ""}
        <button class="ghost" data-rt="close-dialog">Cancel</button>
        <button class="primary" data-rt="k-door-save">Save</button>
      </div>`);
    if (!d.address) {
      reverseGeocode(d.lat, d.lng).then((a) => {
        const el = $("k-door-address");
        if (el && !el.value && K.pendingDoor && K.pendingDoor.lat === d.lat) {
          el.value = a;
          el.placeholder = "Address";
        }
      });
    }
  }

  document.addEventListener("change", (e) => {
    if (e.target.name === "k-door-status") {
      $("k-lead-fields").classList.toggle("hidden", !(e.target.value === "lead" && !K.pendingDoor?.customer_id));
      return;
    }
    const map = { "k-income": "showIncome", "k-gated": "showGated", "k-doors": "showDoors" };
    if (map[e.target.id]) {
      K[map[e.target.id]] = e.target.checked;
      renderLegend();
      drawDoors();
      loadVisibleLayers();
    }
  });

  async function knockClick(act, btn) {
    switch (act) {
      case "mode":
        return setMode(btn.dataset.mode);
      case "locate":
        if (!navigator.geolocation) return toast("This device can't share its location.");
        btn.disabled = true;
        navigator.geolocation.getCurrentPosition(
          (pos) => {
            btn.disabled = false;
            const p = [pos.coords.latitude, pos.coords.longitude];
            K.layers.me.clearLayers();
            L.circleMarker(p, { radius: 7, color: "#fff", weight: 2, fillColor: "#1e88e5", fillOpacity: 1, interactive: false }).addTo(K.layers.me);
            K.map.setView(p, Math.max(K.map.getZoom(), 17));
          },
          () => {
            btn.disabled = false;
            toast("Couldn't get your location. Allow location for this site and try again.");
          },
          { enableHighAccuracy: true, timeout: 15000 }
        );
        return;
      case "draw-undo":
        K.drawPts.pop();
        K.layers.draw.clearLayers();
        if (K.drawPts.length) L.polyline(K.drawPts, { color: "#6a1b9a", weight: 3 }).addTo(K.layers.draw);
        return renderDrawBar();
      case "draw-finish":
        return dialog(`
          <h2>Save this area</h2>
          <label>Name<input id="k-area-name" placeholder="For example: Bay Point" /></label>
          <div class="status-pick">
            <label class="status-opt"><input type="radio" name="k-area-status" value="gated" checked /><span style="border-color:#c62828">Gated, skip it</span></label>
            <label class="status-opt"><input type="radio" name="k-area-status" value="open" /><span style="border-color:#2e7d32">Semi-gated, OK to knock</span></label>
          </div>
          <div class="dialog-actions">
            <button class="ghost" data-rt="close-dialog">Cancel</button>
            <button class="primary" data-rt="k-area-save">Save</button>
          </div>`);
      case "k-area-save": {
        const status = document.querySelector('input[name="k-area-status"]:checked')?.value || "gated";
        btn.disabled = true;
        const { error } = await sb.from("area_marks").insert({ name: $("k-area-name").value.trim(), status, osm_id: null, geometry: K.drawPts });
        btn.disabled = false;
        if (error) return toast(tablesMissing(error) ? UPGRADE_MSG : "Could not save: " + error.message);
        closeDialog();
        await loadMarks();
        setMode("look");
        drawGated();
        return toast("Area saved");
      }
      case "k-door-save":
        return saveDoor(btn);
      case "k-door-delete": {
        const d = K.pendingDoor;
        if (!d?.id) return;
        const { error } = await sb.from("doors").delete().eq("id", d.id);
        if (error) return toast("Could not delete: " + error.message);
        K.doors = K.doors.filter((x) => x.id !== d.id);
        closeDialog();
        return drawDoors();
      }
      case "k-open-customer":
        closeDialog();
        return NG.openDetail(btn.dataset.id);
      case "k-plan-go":
        return planKnocking(btn);
    }
  }

  async function saveDoor(btn) {
    const d = K.pendingDoor;
    if (!d) return;
    const status = document.querySelector('input[name="k-door-status"]:checked')?.value || "not_home";
    const address = $("k-door-address").value.trim();
    const note = $("k-door-note").value.trim();
    btn.disabled = true;
    let customerId = d.customer_id || null;
    if (status === "lead" && !customerId) {
      const first = $("k-lead-first").value.trim();
      const last = $("k-lead-last").value.trim();
      const payload = {
        first_name: first,
        last_name: last || (first ? "" : address || "Door knocking lead"),
        phone: $("k-lead-phone").value.trim(),
        email: $("k-lead-email").value.trim(),
        address,
        segment: "residential",
        stage: "new_lead",
      };
      if (hasLoc(d)) Object.assign(payload, { lat: d.lat, lng: d.lng });
      let res = await sb.from("customers").insert(payload).select().single();
      if (res.error && /lat|lng|column/i.test(res.error.message || "")) {
        delete payload.lat;
        delete payload.lng;
        res = await sb.from("customers").insert(payload).select().single();
      }
      if (res.error) {
        btn.disabled = false;
        return toast("Could not add the lead: " + res.error.message);
      }
      customerId = res.data.id;
      const body = `Met while door knocking on ${fmtDay(todayYmd())}.${note ? " " + note : ""}`;
      await sb.from("notes").insert({ customer_id: customerId, body });
      NG.loadCustomers();
    }
    const fields = { lat: d.lat, lng: d.lng, address, status, note, customer_id: customerId, updated_at: new Date().toISOString() };
    const res = d.id
      ? await sb.from("doors").update(fields).eq("id", d.id).select().single()
      : await sb.from("doors").insert(fields).select().single();
    btn.disabled = false;
    if (res.error) return toast(tablesMissing(res.error) ? UPGRADE_MSG : "Could not save: " + res.error.message);
    K.doors = K.doors.filter((x) => x.id !== res.data.id).concat(res.data);
    closeDialog();
    drawDoors();
    toast(status === "lead" && !d.customer_id ? "Lead added to the CRM under Residential" : `Marked: ${DOOR_STATUS[status].label}`);
  }

  async function planKnocking(btn) {
    const date = $("k-plan-date").value;
    if (!date || !K.lastTap) return;
    const minutes = Number($("k-plan-min").value) || KINDS.door.min;
    const label = $("k-plan-label").value.trim() || K.lastAddress || "Door knocking";
    const stop = {
      id: uid(),
      label,
      address: K.lastAddress || "",
      lat: K.lastTap[0],
      lng: K.lastTap[1],
      kind: "door",
      minutes,
      fixed_time: "",
      ref: null,
      done: false,
    };
    btn.disabled = true;
    const { data, error } = await fetchRoutes(date, date);
    if (error) {
      btn.disabled = false;
      return toast(tablesMissing(error) ? UPGRADE_MSG : "Could not load routes: " + error.message);
    }
    let routeId;
    if (data.length) {
      const r = data[0];
      const stops = (Array.isArray(r.stops) ? r.stops : []).concat(stop);
      const { error: e2 } = await sb.from("routes").update({ stops, updated_at: new Date().toISOString() }).eq("id", r.id);
      if (e2) {
        btn.disabled = false;
        return toast("Could not save: " + e2.message);
      }
      routeId = r.id;
    } else {
      const { data: made, error: e3 } = await newRoute(date, { name: "Door knocking", stops: [stop] });
      if (e3) {
        btn.disabled = false;
        return toast("Could not make the route: " + e3.message);
      }
      routeId = made.id;
    }
    closeDialog();
    toast(`Added to ${fmtDay(date)}. Opening the route...`);
    location.hash = "route/" + routeId;
  }

  // ---------- Export ----------
  window.NGRoutes = {
    renderWeek,
    renderRoute,
    renderKnock,
    leaveRoute,
    todayHtml,
    weekTile,
    // for testing
    _t: { simulate, bestOrder, mapsLegs, cleanAddress, clock, dur, toMin, weekStart, inRings, estimateSec, summaryLine },
  };
  // Screens may have opened before this file loaded
  if (NG.state.user && ["routes", "route", "knock", "today", "home"].includes(NG.state.screen)) NG.refreshScreen();
})();
