/**
 * PV (Procès-Verbal) Generator
 * ----------------------------
 * Reads config from the "PVConfig" sheet, pulls all lists and cards (including
 * archived ones) from a Trello board, and writes every activity that happened
 * within a given date/time window into the target tab, in chronological order.
 *
 * Handles large boards safely: Trello calls are batched (up to 10 cards' worth
 * of activity per HTTP request), and if a run still can't finish inside Apps
 * Script's 6-minute execution limit, the script saves its progress and
 * reschedules itself to continue a few seconds later - fully automatically.
 *
 * SETUP
 * 1. Extensions > Apps Script, paste this file in.
 * 2. Fill in PRIVATE_Trello_APIkey and PRIVATE_Trello_APItoken on Private.js / Private.gs.
 *    See Private-template.js for a template to the file
 *    The key and token can be obtained from https://trello.com/app-key
 * 3. Create a sheet tab called "PVConfig" with a header row containing:
 *      IdBoard | From | To | PVTab
 *    and, in the row right below, the values. From/To must be real date-time cells.
 * 4. Run generatePV. One way of doing it is with the "PV Tools" menu that appears when you open the file.
 *    If it needs more than one run to finish, you'll see it keep growing every
 *    ~10 seconds until a toast confirms it's done - no need to re-run it yourself.
 */



/**
 * 
 *  @@@@@@@@@@
 * 2026-09-28 chat gpt, architecture to separate trello access from the sheets file
 * Yes. **The web app can write directly to the Google Sheet**, and for your situation I think that is the cleaner architecture.

You can concentrate essentially all the logic in the backend project:

```text
User
  │
  │ clicks custom menu
  ▼
Sheet's bound script
  │
  │ "run update X"
  ▼
Trello Web App
  │
  ├── reads Trello using secret key/token
  ├── processes all the data
  └── writes results directly to the Google Sheet
```

The bound script then becomes very small — basically just a **launcher/UI layer**.

### How the web app writes to the sheet

The backend can open the spreadsheet by ID:

```javascript
const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
const sheet = ss.getSheetByName('Data');

sheet.getRange(...).setValues(...);
```

Because the web app is configured to **execute as you**, the Spreadsheet operations are performed with **your authorization**, rather than the user's.

So the user doesn't need to have permission to modify the spreadsheet *for the purpose of the backend writing to it*. They only need whatever access you give them to use the spreadsheet/menu.

### This gives you a very clean split

The spreadsheet project could be almost ridiculously small:

```javascript
function updateTrello() {
  UrlFetchApp.fetch(
    BACKEND_URL + '?action=updateTrello'
  );
}
```

and:

```javascript
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Trello')
    .addItem('Update', 'updateTrello')
    .addToUi();
}
```

Everything else lives in the backend:

```text
TrelloBackend/
    Code.gs
    Trello.gs
    Import.gs
    Processing.gs
    ...
```

including:

* Trello API key/token
* all Trello API calls
* processing/transformation
* deciding what to retrieve
* writing to Sheets
* clearing/replacing existing data
* error handling
* logging

That is **much easier to maintain and deploy**.

### But there's one important issue

There is a subtle problem with the phrase "the user clicks a menu command."

If your web app is publicly accessible and the URL itself is sufficient to invoke:

```text
?action=updateTrello
```

then anyone who obtains that URL could potentially invoke your backend.

So I would **not stop at the architecture above**. I'd add authentication/authorization between the spreadsheet and backend.

And there's actually a particularly nice way to do this with Apps Script: the backend can identify the Google account making the request and check whether that account is one of your authorized users.

If all the people you're sharing this with are in your Google Workspace domain, this becomes considerably simpler.

**So yes: I'd put the writing in the web app.** It gives you the architecture you're looking for: the Sheet project becomes a thin UI/client, while one private backend owns the Trello credentials and essentially all the business logic.




If the users are not in the same workspace domain:

The key question is: how does the backend know which Google account is calling it?

For an Apps Script web app, Session.getActiveUser().getEmail() has important restrictions, and with a web app deployed to execute as you, it may not give you the external user's email in the way you would want. So I would not build the security model around that without testing the exact deployment/access configuration.

There are two approaches I'd consider:

Use Google authentication/OAuth explicitly — strongest and most proper, but more work.
Give each authorized user a secret identifier/token, stored in the spreadsheet or generated for them, and have the backend validate it. This is considerably simpler if the group is small and controlled.

For example:

Spreadsheet
    ↓
bound script
    ↓
backend URL + user's private access token
    ↓
backend validates token
    ↓
Trello
    ↓
backend writes spreadsheet

The access token is not your Trello token. If somebody discovers their own access token, they can only invoke your backend according to whatever permissions you give that token; they cannot retrieve the Trello credentials.

There is also a particularly attractive option if the users are already being given Editor access to the spreadsheet: the backend can maintain an authorization list of permitted Google accounts, while the sheet itself remains the mechanism through which you control who gets access.

But because you're dealing with external users + a web app executing as you + write access to your Sheet, I would test the exact Apps Script authentication behavior before choosing the mechanism.

If you want, we can do this one step at a time and establish first exactly what identity the backend sees when an external user clicks the menu command. That will tell us which authentication scheme is practical.



 * 
 */







const CONFIG_SHEET_NAME = "PVConfig";
const TRELLO_API_BASE = "https://api.trello.com/1";
const BATCH_CHUNK_SIZE = 10;          // Trello's /batch endpoint caps at 10 sub-requests
const TIME_BUDGET_MS = 4.5 * 60 * 1000; // stop and reschedule before hitting the 6-min hard cap
const CONTINUATION_DELAY_SEC = 10;
const PROP_STATE = "PV_STATE";
const PROP_TRIGGER_ID = "PV_TRIGGER_ID";

// ---------------------------------------------------------------------------
// Menu (optional convenience)
// ---------------------------------------------------------------------------
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("PV Tools")
    .addItem("Generate PV last 24hs", "generatePVLast24Hours")
    .addItem("Generate PV last 48h", "generatePVLast48Hours")
    .addItem("Generate PV last week", "generatePVLastWeek")
    .addItem("Generate PV as in PVConfig", "generatePV")
    .addItem("Cancel PV generation in progress", "cancelPV")
    .addToUi();
}

// ---------------------------------------------------------------------------
// Main entry points
// ---------------------------------------------------------------------------
function generatePVLast24Hours() {
  generatePV(24);
}

function generatePVLast48Hours() {
  generatePV(48);
}

function generatePVLastWeek() {
  generatePV(7 * 24);
}

function generatePV(timeSpanHours) {
  cancelPV(); // clear any stuck previous run/trigger before starting fresh

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const config = getConfig_(ss, timeSpanHours);
  getOrCreatePvSheet_(ss, config.pvTabName, "last " + timeSpanHours + " hours"); // creates/clears + writes header row

  const lists = getAllLists_(config.idBoard);

  const state = {
    idBoard: config.idBoard,
    from: config.from.toISOString(),
    to: config.to.toISOString(),
    pvTabName: config.pvTabName,
    lists: lists.map(function (l) { return { id: l.id, name: l.name }; }),
    listIndex: 0,
    cardOffset: 0
  };

  runChunk_(state);
}

// Called by the auto-reschedule trigger; also safe to run manually to resume.
function continuePV_() {
  const state = loadState_();
  if (!state) return; // nothing in progress
  runChunk_(state);
}

// Stops an in-progress run and removes its trigger/state (partial data stays in the sheet).
function cancelPV() {
  const triggerId = PropertiesService.getScriptProperties().getProperty(PROP_TRIGGER_ID);
  if (triggerId) {
    ScriptApp.getProjectTriggers().forEach(function (t) {
      if (t.getUniqueId() === triggerId) ScriptApp.deleteTrigger(t);
    });
  }
  PropertiesService.getScriptProperties().deleteProperty(PROP_TRIGGER_ID);
  PropertiesService.getScriptProperties().deleteProperty(PROP_STATE);
}

// ---------------------------------------------------------------------------
// Core chunked processing loop
// ---------------------------------------------------------------------------
function runChunk_(state) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(state.pvTabName);
  const from = new Date(state.from);
  const to = new Date(state.to);
  const startTime = Date.now();

  while (state.listIndex < state.lists.length) {
    const list = state.lists[state.listIndex];
    const cards = getAllCards_(list.id);

    for (let i = state.cardOffset; i < cards.length; i += BATCH_CHUNK_SIZE) {
      if (Date.now() - startTime > TIME_BUDGET_MS) {
        state.cardOffset = i;
        saveState_(state);
        scheduleContinuation_();
        ss.toast("PV generation paused at list \"" + list.name + "\" - it will resume automatically in a few seconds.");
        return;
      }

      const chunk = cards.slice(i, i + BATCH_CHUNK_SIZE);
      const actionsByCard = getActionsBatch_(chunk.map(function (c) { return c.id; }), from, to);

      const rows = [];
      chunk.forEach(function (card, idx) {
        const activities = (actionsByCard[idx] || [])
          .map(describeAction_)
          .filter(function (a) { return a !== null; })
          .sort(function (a, b) { return a.date - b.date; }); // chronological within the card

        first = true;
        activities.forEach(function (activity) {
          rows.push([
            first ? list.name : "", 
            first ? card.name : "", 
            first ? (card.shortUrl || card.url) : "", 
            activity.date, 
            activity.text
          ]);
          first = false;
        });
      });

      if (rows.length > 0) appendRows_(sheet, rows);
    }

    state.listIndex++;
    state.cardOffset = 0;
    saveState_(state); // checkpoint after each completed list
  }

  finalizeSheet_(sheet);
  cancelPV(); // clear trigger/state now that we're done
  ss.toast("PV generation complete: see \"" + state.pvTabName + "\".");
}

function saveState_(state) {
  PropertiesService.getScriptProperties().setProperty(PROP_STATE, JSON.stringify(state));
}

function loadState_() {
  const raw = PropertiesService.getScriptProperties().getProperty(PROP_STATE);
  return raw ? JSON.parse(raw) : null;
}

function scheduleContinuation_() {
  // Remove any prior continuation trigger first, then schedule a fresh one.
  const existingId = PropertiesService.getScriptProperties().getProperty(PROP_TRIGGER_ID);
  if (existingId) {
    ScriptApp.getProjectTriggers().forEach(function (t) {
      if (t.getUniqueId() === existingId) ScriptApp.deleteTrigger(t);
    });
  }
  const trigger = ScriptApp.newTrigger("continuePV_")
    .timeBased()
    .after(CONTINUATION_DELAY_SEC * 1000)
    .create();
  PropertiesService.getScriptProperties().setProperty(PROP_TRIGGER_ID, trigger.getUniqueId());
}

// ---------------------------------------------------------------------------
// Config reading
// ---------------------------------------------------------------------------
function getConfig_(ss, timeSpanHours) {
  const sheet = ss.getSheetByName(CONFIG_SHEET_NAME);
  if (!sheet) {
    throw new Error('Sheet "' + CONFIG_SHEET_NAME + '" not found.');
  }

  const headerRow = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const valueRow = sheet.getRange(2, 1, 1, sheet.getLastColumn()).getValues()[0];

  const colIndex = {};
  headerRow.forEach(function (header, i) {
    colIndex[String(header).trim().toLowerCase()] = i;
  });

  function readValue(name) {
    const idx = colIndex[name.toLowerCase()];
    if (idx === undefined) {
      throw new Error('Column "' + name + '" not found in "' + CONFIG_SHEET_NAME + '" header row.');
    }
    return valueRow[idx];
  }

  const idBoard = String(readValue("IdBoard")).trim();
  let from = readValue("From");
  let to = readValue("To");
  const pvTabName = String(readValue("PVTab")).trim();

  if (timeSpanHours !== undefined) {
    if (typeof timeSpanHours !== "number" || !isFinite(timeSpanHours) || timeSpanHours <= 0) {
      throw new Error("timeSpanHours must be a positive number.");
    }
    to = new Date();
    from = new Date(to.getTime() - timeSpanHours * 60 * 60 * 1000);
  }

  if (!idBoard) throw new Error("IdBoard is empty in PVConfig.");
  if (!(from instanceof Date)) throw new Error("From must be a date/time value in PVConfig.");
  if (!(to instanceof Date)) throw new Error("To must be a date/time value in PVConfig.");
  if (!pvTabName) throw new Error("PVTab is empty in PVConfig.");

  return { idBoard: idBoard, from: from, to: to, pvTabName: pvTabName };
}

// ---------------------------------------------------------------------------
// Target sheet handling
// ---------------------------------------------------------------------------
function getOrCreatePvSheet_(ss, name, textTimeSpan ) {
  let sheet = ss.getSheetByName(name);
  if (sheet) {
    sheet.clear();
    sheet.clearFormats();
    sheet.getBandings().forEach(function (b) { b.remove(); });
  } else {
    sheet = ss.insertSheet(name);
  }

  sheet.getRange(1,1,1,1).setValues([[
    "Generated on " + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm")
    + " with Trello board activity from " + textTimeSpan
  ]]);
  const headers = ["List Name", "Card Name", "Date and Time", "Activity"];
  sheet.getRange(2, 1, 1, headers.length).setValues([headers])
    .setFontWeight("bold")
    .setBackground("#f3f3f3");
  sheet.setFrozenRows(2);
  return sheet;
}

// Appends a batch of rows starting right after the sheet's current last row.
function appendRows_(sheet, rows) {
  const startRow = sheet.getLastRow() + 1;

  const plainValues = rows.map(function (r) { return [r[0], "", r[3], r[4]]; });
  sheet.getRange(startRow, 1, rows.length, 4).setValues(plainValues);

  const richTextValues = rows.map(function (r) {
    return [
      SpreadsheetApp.newRichTextValue()
        .setText(r[1])
        .setLinkUrl(r[2])
        .build()
    ];
  });
  sheet.getRange(startRow, 2, rows.length, 1).setRichTextValues(richTextValues);

  sheet.getRange(startRow, 3, rows.length, 1).setNumberFormat("yyyy-mm-dd hh:mm");
  sheet.getRange(startRow, 4, rows.length, 1).setWrap(true);
  sheet.getRange(startRow, 1, rows.length, 4).setVerticalAlignment("middle");
  sheet.setRowHeights(startRow, rows.length, 24);
}

// Final cosmetic pass once every row is in place.
function finalizeSheet_(sheet) {
  sheet.setColumnWidth(1, 150); // List Name
  sheet.setColumnWidth(2, 220); // Card Name
  sheet.setColumnWidth(3, 130); // Date and Time
  sheet.setColumnWidth(4, 520); // Activity
  sheet.setFrozenRows(2);

  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(1, 1, lastRow, 4).applyRowBanding(
      SpreadsheetApp.BandingTheme.LIGHT_GREY, true, false
    );
  }
}

// ---------------------------------------------------------------------------
// Trello API helpers
// ---------------------------------------------------------------------------
function trelloFetch_(path, params) {
  params = params || {};
  params.key = PRIVATE_Trello_APIkey;
  params.token = PRIVATE_Trello_APItoken;

  const query = Object.keys(params)
    .map(function (k) { return encodeURIComponent(k) + "=" + encodeURIComponent(params[k]); })
    .join("&");
  const url = TRELLO_API_BASE + path + "?" + query;

  const MAX_RETRIES = 5;
  let attempt = 0;
  while (true) {
    const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    const code = response.getResponseCode();

    if (code === 200) {
      return JSON.parse(response.getContentText());
    }

    if (code === 429 && attempt < MAX_RETRIES) {
      const retryAfterHeader = response.getHeaders()["Retry-After"] || response.getHeaders()["retry-after"];
      const waitMs = retryAfterHeader ? Number(retryAfterHeader) * 1000 : Math.pow(2, attempt) * 1000;
      Utilities.sleep(waitMs);
      attempt++;
      continue;
    }

    throw new Error("Trello API error (" + code + ") on " + path + ": " + response.getContentText());
  }
}

function getAllLists_(idBoard) {
  // filter=all includes open + archived (closed) lists, returned in board order.
  return trelloFetch_("/boards/" + idBoard + "/lists", { filter: "all", fields: "name,pos" });
}

function getAllCards_(idList) {
  // filter=all includes open + archived cards, returned in board order.
  return trelloFetch_("/lists/" + idList + "/cards", {
    filter: "all",
    fields: "name,shortUrl,url,pos",
    limit: 1000
  });
}

// Fetches actions for up to BATCH_CHUNK_SIZE cards in a single HTTP round trip
// via Trello's /batch endpoint. Returns an array parallel to cardIds, each
// entry already filtered to the [from, to] window.
function getActionsBatch_(cardIds, from, to) {
  const sinceIso = from.toISOString();
  const beforeIso = new Date(to.getTime() + 1000).toISOString(); // +1s to include the "to" instant

  const subpaths = cardIds.map(function (id) {
    return "/cards/" + id + "/actions?filter=all&since=" + encodeURIComponent(sinceIso) +
      "&before=" + encodeURIComponent(beforeIso) + "&limit=1000";
  });

  const batchResult = trelloFetch_("/batch", { urls: subpaths.join(",") });

  return cardIds.map(function (id, i) {
    const item = batchResult[i];
    const statusKey = item ? Object.keys(item)[0] : null;

    if (statusKey === "200") {
      return filterByDate_(item["200"], from, to);
    }
    // Rare per-item failure inside the batch (huge action history, transient error, etc.)
    // Fall back to a direct call for just this one card.
    return filterByDate_(getActionsDirect_(id, from, to), from, to);
  });
}

function getActionsDirect_(idCard, from, to) {
  const sinceIso = from.toISOString();
  const beforeIso = new Date(to.getTime() + 1000).toISOString();
  let actions = [];
  let before = beforeIso;
  let page = 0;
  const MAX_PAGES = 10; // safety cap (10,000 actions per card)

  while (page < MAX_PAGES) {
    const batch = trelloFetch_("/cards/" + idCard + "/actions", {
      filter: "all",
      since: sinceIso,
      before: before,
      limit: 1000
    });
    if (batch.length === 0) break;
    actions = actions.concat(batch);
    if (batch.length < 1000) break;
    before = batch[batch.length - 1].date; // paginate further back in time
    page++;
  }
  return actions;
}

function filterByDate_(actions, from, to) {
  return actions.filter(function (a) {
    const d = new Date(a.date);
    return d >= from && d <= to;
  });
}

// ---------------------------------------------------------------------------
// Turning a raw Trello action into a human-readable line
// ---------------------------------------------------------------------------
function describeAction_(action) {
  const date = new Date(action.date);
  const data = action.data || {};
  let text = null;

  switch (action.type) {
    case "commentCard":
      text = data.text || "(empty comment)";
      break;
    case "updateComment":
      text = "Edited comment: " + (data.action && data.action.text ? data.action.text : "");
      break;
    case "deleteComment":
      text = "Deleted a comment";
      break;
    case "createCard":
      text = "Card created";
      break;
    case "copyCard":
      text = "Card copied" + (data.cardSource ? " from \"" + data.cardSource.name + "\"" : "");
      break;
    case "convertToCardFromCheckItem":
      text = "Converted from a checklist item";
      break;
    case "emailCard":
      text = "Card created/updated by email";
      break;
    case "addAttachmentToCard":
      text = "Added attachment \"" + (data.attachment ? data.attachment.name : "") + "\"";
      break;
    case "deleteAttachmentFromCard":
      text = "Removed an attachment";
      break;
    case "addChecklistToCard":
      text = "Added checklist \"" + (data.checklist ? data.checklist.name : "") + "\"";
      break;
    case "removeChecklistFromCard":
      text = "Removed checklist \"" + (data.checklist ? data.checklist.name : "") + "\"";
      break;
    case "updateCheckItemStateOnCard":
      text = "Checklist item \"" + (data.checkItem ? data.checkItem.name : "") + "\" marked " +
        (data.checkItem && data.checkItem.state === "complete" ? "complete" : "incomplete");
      break;
    case "addMemberToCard":
      text = "Added member " + (data.member ? data.member.name || data.member.username : "");
      break;
    case "removeMemberFromCard":
      text = "Removed member " + (data.member ? data.member.name || data.member.username : "");
      break;
    case "addLabelToCard":
      text = "Added label \"" + (data.label ? (data.label.name || data.label.color) : "") + "\"";
      break;
    case "removeLabelFromCard":
      text = "Removed label \"" + (data.label ? (data.label.name || data.label.color) : "") + "\"";
      break;
    case "updateCard":
      text = describeUpdateCard_(data);
      break;
    default:
      // Unrecognized/rare action type: fall back to a readable version of the raw type.
      text = action.type.replace(/([A-Z])/g, " $1").trim();
      text = text.charAt(0).toUpperCase() + text.slice(1);
  }

  if (text === null) return null;
  return { date: date, text: text };
}

function describeUpdateCard_(data) {
  const old = data.old || {};

  if (data.listBefore && data.listAfter) {
    return "Moved from \"" + data.listBefore.name + "\" to \"" + data.listAfter.name + "\"";
  }
  if (Object.prototype.hasOwnProperty.call(old, "closed")) {
    return data.card && data.card.closed ? "Card archived" : "Card sent back to board (unarchived)";
  }
  if (Object.prototype.hasOwnProperty.call(old, "name")) {
    return "Renamed from \"" + old.name + "\" to \"" + (data.card ? data.card.name : "") + "\"";
  }
  if (Object.prototype.hasOwnProperty.call(old, "desc")) {
    return "Description updated";
  }
  if (Object.prototype.hasOwnProperty.call(old, "due")) {
    if (data.card && data.card.due) {
      return "Due date set to " + Utilities.formatDate(new Date(data.card.due), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");
    }
    return "Due date removed";
  }
  if (Object.prototype.hasOwnProperty.call(old, "dueComplete")) {
    return "Due date marked " + (data.card && data.card.dueComplete ? "complete" : "incomplete");
  }
  if (Object.prototype.hasOwnProperty.call(old, "pos")) {
    return "Reordered within the list";
  }
  if (Object.prototype.hasOwnProperty.call(old, "idList")) {
    return "Moved to another list";
  }
  return "Card updated";
}