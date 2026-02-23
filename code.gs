/**
 * One-time:
 * - Run setEventbriteToken() once (and setMeetupToken() only if you enable Meetup).
 * Regular:
 * - Run syncAll() manually once to test.
 * - Create a time-driven trigger for syncAll() every 5–15 minutes.
 */

function setEventbriteToken() {
  const EVENTBRITE_TOKEN = "6JY4IXVEMFPERONOZJPK";
  PropertiesService.getScriptProperties().setProperty("EVENTBRITE_TOKEN", EVENTBRITE_TOKEN);
  Logger.log("Eventbrite token stored.");
}

// Only needed if you enable Meetup in Config
function setMeetupToken() {
  const MEETUP_TOKEN = "PASTE_MEETUP_BEARER_TOKEN_HERE";
  PropertiesService.getScriptProperties().setProperty("MEETUP_TOKEN", MEETUP_TOKEN);
  Logger.log("Meetup token stored.");
}

function syncAll() {
  const ss = SpreadsheetApp.getActive();
  const cfg = readConfig_(ss);

  if (cfg.ENABLE_EVENTBRITE === "TRUE") {
    syncEventbrite_(ss, cfg);
  }

  if (cfg.ENABLE_MEETUP === "TRUE") {
    syncMeetup_(ss, cfg);
  }
}

/** ---------------- CONFIG ---------------- */

function readConfig_(ss) {
  const sheet = ss.getSheetByName("Config");
  if (!sheet) throw new Error("Missing sheet: Config");

  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  const map = {};
  values.forEach(([k, v]) => {
    if (!k) return;
    map[String(k).trim()] = String(v).trim();
  });

  // Defaults / normalization
  map.ENABLE_EVENTBRITE = (map.ENABLE_EVENTBRITE || "TRUE").toUpperCase();
  map.ENABLE_MEETUP = (map.ENABLE_MEETUP || "FALSE").toUpperCase();
  map.EVENTBRITE_EVENT_STATUSES = map.EVENTBRITE_EVENT_STATUSES || "live,started";
  map.EVENTBRITE_MAX_EVENTS = Number(map.EVENTBRITE_MAX_EVENTS || 100);
  map.MEETUP_MAX_EVENTS = Number(map.MEETUP_MAX_EVENTS || 50);

  return map;
}

/** ---------------- EVENTBRITE ---------------- */

function syncEventbrite_(ss, cfg) {
  const eventsSheet = mustSheet_(ss, "Events");
  const logSheet = mustSheet_(ss, "SalesLog");
  const now = new Date();

  const orgId = cfg.EVENTBRITE_ORG_ID || getFirstEventbriteOrgId_();
  const statuses = cfg.EVENTBRITE_EVENT_STATUSES.split(",").map(s => s.trim()).filter(Boolean);

  const events = listEventbriteEvents_(orgId, statuses, cfg.EVENTBRITE_MAX_EVENTS);

  // Rewrite Events sheet (keep headers)
  clearSheetButKeepHeader_(eventsSheet);

  events.forEach(ev => {
    eventsSheet.appendRow([
      now,
      "Eventbrite",
      ev.id,
      ev.name,
      ev.startISO,
      ev.status,
      ev.sold,
      ev.capacity,
      ev.currency,
      ev.url
    ]);

    // Append snapshot to SalesLog (append-only)
    logSheet.appendRow([
      now,
      "Eventbrite",
      ev.id,
      ev.name,
      ev.sold,
      ev.capacity,
      "",              // revenue (optional; left blank)
      ev.currency,
      "Auto-synced from Eventbrite"
    ]);
  });
}

function getFirstEventbriteOrgId_() {
  const token = getRequiredProp_("EVENTBRITE_TOKEN");
  const url = "https://www.eventbriteapi.com/v3/users/me/organizations/";
  const data = fetchJson_(url, { Authorization: `Bearer ${token}` });

  const orgs = data.organizations || [];
  if (!orgs.length) throw new Error("No Eventbrite organizations found for this token.");

  return orgs[0].id;
}

function listEventbriteEvents_(orgId, statuses, maxEvents) {
  const token = getRequiredProp_("EVENTBRITE_TOKEN");

  // Ambil tahun target dari Config (misal: "2026")
  const rawFilter = (getConfigValue_("EVENTBRITE_TIME_FILTER") || "all").trim();
  
  let apiTimeFilter = rawFilter;
  let targetYear = null;

  // Jika input berupa angka 4 digit (Tahun), set mode filter manual
  if (/^\d{4}$/.test(rawFilter)) {
    targetYear = parseInt(rawFilter);
    // Kita minta "all" ke API supaya bisa filter sendiri tahunnya
    apiTimeFilter = "all"; 
  }

  const statusParam = statuses.join(",");
  
  let url =
    `https://www.eventbriteapi.com/v3/organizations/${encodeURIComponent(orgId)}/events/` +
    `?status=${encodeURIComponent(statusParam)}` +
    `&time_filter=${encodeURIComponent(apiTimeFilter)}` + 
    `&order_by=start_asc&page=1`;

  const out = [];

  while (url && out.length < maxEvents) {
    const data = fetchJson_(url, { Authorization: `Bearer ${token}` });
    const eventsList = data.events || [];

    for (const e of eventsList) {
      if (out.length >= maxEvents) break;

      const startISO = e.start?.utc || "";
      
      // --- LOGIKA BARU (Greater Equal / >=) ---
      if (targetYear !== null) {
        if (!startISO) continue; 
        const eventYear = new Date(startISO).getFullYear();
        
        // REVISI PM: Skip hanya jika tahun event LEBIH KECIL dari target
        // Jika target 2026, maka 2025 di-skip. 2026, 2027, 2028 masuk.
        if (eventYear < targetYear) {
          continue; 
        }
      }
      // ----------------------------------------

      const id = e.id;
      const name = e.name?.text || `Event ${id}`;
      const status = e.status || "";

      const tc = getEventbriteTicketClassTotals_(id);

      out.push({
        id,
        name,
        startISO,
        status,
        sold: tc.sold,
        capacity: tc.capacity,
        currency: tc.currency || (e.currency || ""),
        url: e.url || ""
      });
    }

    if (data.pagination?.has_more_items) {
      const nextPage = data.pagination.page_number + 1;
      url =
        `https://www.eventbriteapi.com/v3/organizations/${encodeURIComponent(orgId)}/events/` +
        `?status=${encodeURIComponent(statusParam)}` +
        `&time_filter=${encodeURIComponent(apiTimeFilter)}` +
        `&order_by=start_asc&page=${nextPage}`;
    } else {
      url = null;
    }
  }

  return out;
}

function getEventbriteTicketClassTotals_(eventId) {
  const token = getRequiredProp_("EVENTBRITE_TOKEN");
  const base = `https://www.eventbriteapi.com/v3/events/${encodeURIComponent(eventId)}/ticket_classes/`;

  let url = `${base}?page=1`;
  let sold = 0;
  let capacity = 0;
  let currency = "";

  while (url) {
    const data = fetchJson_(url, { Authorization: `Bearer ${token}` });
    const classes = data.ticket_classes || [];

    classes.forEach(tc => {
      if (typeof tc.quantity_sold === "number") sold += tc.quantity_sold;
      if (typeof tc.quantity_total === "number") capacity += tc.quantity_total;

      if (!currency && tc.cost && tc.cost.currency) currency = tc.cost.currency;
    });

    if (data.pagination && data.pagination.has_more_items) {
      const nextPage = data.pagination.page_number + 1;
      url = `${base}?page=${nextPage}`;
    } else {
      url = null;
    }
  }

  return { sold, capacity, currency };
}

/** ---------------- MEETUP (OPTIONAL) ---------------- */

function syncMeetup_(ss, cfg) {
  const groupsRaw = (cfg.MEETUP_GROUP_URLNAMES || "").trim();
  if (!groupsRaw) throw new Error("ENABLE_MEETUP is TRUE but MEETUP_GROUP_URLNAMES is empty in Config.");

  const groups = groupsRaw.split(",").map(s => s.trim()).filter(Boolean);
  const eventsSheet = mustSheet_(ss, "Events");
  const logSheet = mustSheet_(ss, "SalesLog");
  const now = new Date();

  const allEvents = [];
  groups.forEach(g => {
    allEvents.push(...listMeetupUpcomingEvents_(g, cfg.MEETUP_MAX_EVENTS));
  });

  // Append Meetup rows to Events + SalesLog (we do NOT clear Events here; Eventbrite already refreshed it)
  allEvents.forEach(ev => {
    eventsSheet.appendRow([
      now,
      "Meetup",
      ev.id,
      ev.name,
      ev.startISO,
      ev.status,
      ev.sold,
      "",      // capacity unknown (Meetup RSVP)
      "",      // currency N/A
      ev.url
    ]);

    logSheet.appendRow([
      now,
      "Meetup",
      ev.id,
      ev.name,
      ev.sold,
      "",
      "",
      "",
      "Auto-synced from Meetup (RSVP count)"
    ]);
  });
}

function listMeetupUpcomingEvents_(groupUrlname, maxEvents) {
  const token = getRequiredProp_("MEETUP_TOKEN");

  const endpoint = "https://api.meetup.com/gql";
  const query = `
    query($urlname: String!, $first: Int!) {
      groupByUrlname(urlname: $urlname) {
        upcomingEvents(input: { first: $first }) {
          edges {
            node {
              id
              title
              dateTime
              rsvpCount
              eventUrl
            }
          }
        }
      }
    }
  `;

  const payload = {
    query,
    variables: { urlname: groupUrlname, first: maxEvents }
  };

  const res = UrlFetchApp.fetch(endpoint, {
    method: "post",
    contentType: "application/json",
    headers: { Authorization: `Bearer ${token}` },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const code = res.getResponseCode();
  if (code >= 300) throw new Error(`Meetup error ${code}: ${res.getContentText()}`);

  const data = JSON.parse(res.getContentText());
  const edges = data?.data?.groupByUrlname?.upcomingEvents?.edges || [];

  return edges.map(e => {
    const n = e.node || {};
    return {
      id: n.id || "",
      name: n.title || "",
      startISO: n.dateTime || "",
      status: "upcoming",
      sold: (typeof n.rsvpCount === "number") ? n.rsvpCount : "",
      url: n.eventUrl || ""
    };
  });
}

/** ---------------- HELPERS ---------------- */

function mustSheet_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh) throw new Error(`Missing sheet: ${name}`);
  return sh;
}

function clearSheetButKeepHeader_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, sheet.getMaxColumns()).clearContent();
  }
}

function getRequiredProp_(key) {
  const v = PropertiesService.getScriptProperties().getProperty(key);
  if (!v) throw new Error(`Missing script property: ${key}. Run the token setup function first.`);
  return v;
}

function fetchJson_(url, headers) {
  const res = UrlFetchApp.fetch(url, {
    method: "get",
    headers,
    muteHttpExceptions: true
  });
  const code = res.getResponseCode();
  if (code >= 300) throw new Error(`HTTP ${code} from ${url}: ${res.getContentText()}`);
  return JSON.parse(res.getContentText());
}

function getConfigValue_(key) {
  const ss = SpreadsheetApp.getActive();
  const cfgSheet = ss.getSheetByName("Config");
  const values = cfgSheet.getRange(2, 1, cfgSheet.getLastRow() - 1, 2).getValues();
  for (const [k, v] of values) {
    if (String(k).trim() === key) return String(v).trim();
  }
  return "";
}