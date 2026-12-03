// ==UserScript==
// @name         Nebras Package Bulk Price Adjuster
// @namespace    nebras-tools
// @version      21.2
// @description  Alt+Shift+G (one hotkey: group list = all groups, inside a group = that group) bulk-edit package/group data: room prices, child/infant, ticket costs, exact prices, activate/deactivate groups; optional PNR filter
// @match        https://setup.nebraspk.com/*
// @noframes
// @grant        none
// ==/UserScript==

(function () {
  'use strict';

  // ---------------- CONFIG ----------------
  const ROOM_STORAGE_KEY = 'nebrasBulkPriceAdjustLastAmount';
  const DURATION_OP_KEY = 'nebrasDurationFilterOp';
  const DURATION_DAYS_KEY = 'nebrasDurationFilterDays';
  const SECTORDATE_STORAGE_KEY = 'nebrasPnrFilterLastPaste'; // PNR filter (replaced the old sector/date list in v19)
  const ROOM_CHECK_ROOM_KEY = 'nebrasRoomsCheckRoom';
  const ROOM_CHECK_CHILDINFANT_KEY = 'nebrasRoomsCheckChildInfant';
  const EXACT_PRICE_STORAGE_KEY = 'nebrasExactPriceLastPaste';
  const EXACT_CHILD_STORAGE_KEY = 'nebrasExactChildValue';
  const EXACT_INFANT_STORAGE_KEY = 'nebrasExactInfantValue';
  const TICKET_STORAGE = {
    adult: 'nebrasTicketAdultAmount',
    child: 'nebrasTicketChildAmount',
    infant: 'nebrasTicketInfantAmount',
  };

  // Field labels exactly as shown in the "Package Amount" popup.
  const ROOM_FIELD_LABELS = [
    'Double Room:',
    'Triple Room:',
    'Quad Room:',
    'Quint Room:',
    'Sharing:',
  ];

  const CHILD_INFANT_LABELS = [
    'Child Without Bed:',
    'Infant Price:',
  ];

  const TICKET_FIELD_TARGETS = [
    { name: 'Adult', storageKey: TICKET_STORAGE.adult, basicLabel: 'Adult Basic Fare:', receivableLabel: 'Adult Customer Receivable:' },
    { name: 'Child', storageKey: TICKET_STORAGE.child, basicLabel: 'Child Basic Fare:', receivableLabel: 'Child Customer Receivable:' },
    { name: 'Infant', storageKey: TICKET_STORAGE.infant, basicLabel: 'Infant Basic Fare:', receivableLabel: 'Infant Customer Receivable:' },
  ];

  const STEP_DELAY = 900; // ms between UI steps within a group
  const GROUP_DELAY = 1200; // ms between groups (group detail view is a heavier page load)
  // -----------------------------------------

  // Positive adds, negative subtracts. Remembered across sessions via localStorage.
  let ROOM_ADJUSTMENT = Number(localStorage.getItem(ROOM_STORAGE_KEY)) || -10000;

  let LOG_BUFFER = [];
  const log = (...a) => {
    console.log('[BulkPriceAdjust]', ...a);
    LOG_BUFFER.push(
      a.map((x) => (typeof x === 'object' ? JSON.stringify(x) : String(x))).join(' ')
    );
  };

  function downloadLogs(label) {
    const text = LOG_BUFFER.join('\n');
    const blob = new Blob([text], { type: 'text/plain' });
    const url = URL.createObjectURL(blob);
    const ts = new Date().toISOString().replace(/[:.]/g, '-');
    const a = document.createElement('a');
    a.href = url;
    a.download = `bulk-price-adjust-${label}-${ts}.txt`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  }

  // Resets the log buffer right before a run and downloads the full
  // transcript once it finishes — wraps only the top-level entry point a
  // user actually triggers, so nested per-group calls don't reset/download
  // partway through a multi-group run.
  function runWithLogDownload(label, promiseFn) {
    LOG_BUFFER = [];
    const p = promiseFn();
    if (p && typeof p.then === 'function') {
      p.then(() => downloadLogs(label)).catch(() => downloadLogs(label + '-error'));
    }
    return p;
  }
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const isVisible = (el) => !!(el.offsetWidth || el.offsetHeight || el.getClientRects().length);

  // Walk the main document plus any (same-origin) iframes, one level deep.
  function getAllDocuments() {
    const docs = [document];
    const collect = (doc) => {
      doc.querySelectorAll('iframe').forEach((f) => {
        try {
          if (f.contentDocument && !docs.includes(f.contentDocument)) {
            docs.push(f.contentDocument);
            collect(f.contentDocument);
          }
        } catch (e) { /* cross-origin, ignore */ }
      });
    };
    collect(document);
    return docs;
  }

  // ---------------- Generic "find visible element by exact text" helpers ----------------

  function findVisibleByExactText(doc, text) {
    const target = text.trim().toLowerCase();
    return Array.from(doc.querySelectorAll('*')).find(
      (el) => el.children.length === 0 && el.textContent.trim().toLowerCase() === target && isVisible(el)
    );
  }

  function waitForText(text, timeout = 20000) {
    return new Promise((resolve, reject) => {
      const start = Date.now();
      const iv = setInterval(() => {
        const el = findVisibleByExactText(document, text);
        if (el) { clearInterval(iv); resolve(el); }
        else if (Date.now() - start > timeout) { clearInterval(iv); reject(new Error('Timeout waiting for text: ' + text)); }
      }, 200);
    });
  }

  function waitForTextGone(text, timeout = 20000) {
    return new Promise((resolve) => {
      const start = Date.now();
      const iv = setInterval(() => {
        const el = findVisibleByExactText(document, text);
        if (!el || Date.now() - start > timeout) { clearInterval(iv); resolve(); }
      }, 200);
    });
  }

  function clickTabByText(text) {
    const el = findVisibleByExactText(document, text);
    if (!el) return false;
    const link = el.closest('a') || el;
    link.click();
    return true;
  }

  // ---------------- Shared field lookup / value helpers ----------------

  function findFieldByLabel(scope, labelText) {
    const candidates = Array.from(scope.querySelectorAll('td, span, label, div'));
    const labelEl = candidates.find(
      (el) => el.children.length === 0 && el.textContent.trim() === labelText
    );
    if (!labelEl) return null;
    const row = labelEl.closest('tr') || labelEl.parentElement;
    if (!row) return null;
    return row.querySelector('input[type="text"], input[type="number"], input:not([type])');
  }

  function getControlForInput(inputEl) {
    try {
      const win = inputEl.ownerDocument.defaultView;
      if (!win.ASPx) return null;
      let id = inputEl.id;
      if (id.endsWith('_I')) id = id.slice(0, -2);
      const ctrl = win.ASPx.GetControlCollection().Get(id);
      return ctrl && typeof ctrl.GetValue === 'function' ? ctrl : null;
    } catch (e) { return null; }
  }

  function setNativeValue(el, value) {
    const proto = Object.getPrototypeOf(el);
    const desc = Object.getOwnPropertyDescriptor(proto, 'value');
    if (desc && desc.set) desc.set.call(el, value); else el.value = value;
  }

  function parseNumber(str) {
    return parseFloat(String(str || '0').replace(/,/g, '')) || 0;
  }

  // Reads current value / writes new value for a given input, via the ASPx client
  // API when available, else a raw DOM fallback. Skips (returns false) if the
  // field is currently 0 (treated as intentionally unpriced).
  function applyDelta(input, delta, label) {
    const ctrl = getControlForInput(input);
    if (ctrl) {
      const current = ctrl.GetValue() || 0;
      if (current === 0) { log(label, 'is 0 — skipping'); return false; }
      const next = current + delta;
      ctrl.SetValue(next);
      log(label, current, '->', next);
    } else {
      const current = parseNumber(input.value);
      if (current === 0) { log(label, 'is 0 — skipping'); return false; }
      const next = current + delta;
      setNativeValue(input, next.toFixed(2));
      input.dispatchEvent(new Event('input', { bubbles: true }));
      input.dispatchEvent(new Event('change', { bubbles: true }));
      log(label, current, '->', next);
    }
    return true;
  }

  // ---------------- Room / Child-Infant popup (inside the package edit modal) ----------------

  function isOkLabel(text) {
    return (text || '').trim().toLowerCase() === 'ok';
  }

  function findOkElement(scope) {
    const candidates = Array.from(
      scope.querySelectorAll('input[type="button"], input[type="submit"], button, a, span, div')
    );
    let ok = candidates.find(
      (b) => b.children.length === 0 && isOkLabel(b.value || b.textContent) && isVisible(b)
    );
    if (ok) return ok;
    ok = candidates.find(
      (b) =>
        isVisible(b) &&
        Array.from(b.childNodes).some((n) => n.nodeType === 3 && isOkLabel(n.textContent))
    );
    return ok || null;
  }

  // The popup can share field labels (e.g. "Infant Price:") with the underlying page,
  // so all lookups must be scoped to inside the popup only. Anchor on the
  // "Package Amount" heading, which is unique to this dialog.
  function getPackagePopupScope(doc) {
    const heading = Array.from(doc.querySelectorAll('*')).find(
      (el) => el.children.length === 0 && el.textContent.trim() === 'Package Amount' && isVisible(el)
    );
    if (!heading) return null;
    let node = heading;
    for (let i = 0; i < 20 && node; i++) {
      if (findOkElement(node)) return node;
      node = node.parentElement;
    }
    return heading.parentElement || doc;
  }

  function findInPackagePopup(labelText) {
    for (const doc of getAllDocuments()) {
      const scope = getPackagePopupScope(doc);
      if (!scope) continue;
      const el = findFieldByLabel(scope, labelText);
      if (el && isVisible(el)) return el;
    }
    return null;
  }

  function waitForPackagePopupField(labelText, timeout = 15000) {
    return new Promise((resolve, reject) => {
      const start = Date.now();
      const iv = setInterval(() => {
        const el = findInPackagePopup(labelText);
        if (el) { clearInterval(iv); resolve(el); }
        else if (Date.now() - start > timeout) { clearInterval(iv); reject(new Error('Timeout waiting for field: ' + labelText)); }
      }, 150);
    });
  }

  function waitForPackagePopupFieldGone(labelText, timeout = 15000) {
    return new Promise((resolve) => {
      const start = Date.now();
      const iv = setInterval(() => {
        const el = findInPackagePopup(labelText);
        if (!el || Date.now() - start > timeout) { clearInterval(iv); resolve(); }
      }, 150);
    });
  }

  // includeRooms / includeChildInfant control which field groups the single
  // ROOM_ADJUSTMENT delta gets applied to.
  async function adjustOpenPackagePopupFields(includeRooms, includeChildInfant) {
    const labels = [
      ...(includeRooms ? ROOM_FIELD_LABELS : []),
      ...(includeChildInfant ? CHILD_INFANT_LABELS : []),
    ];
    for (const label of labels) {
      const input = findInPackagePopup(label);
      if (!input) { log('field not found for label:', label); continue; }
      applyDelta(input, ROOM_ADJUSTMENT, label);
      await sleep(150);
    }
  }

  function clickOkOnPackagePopup() {
    for (const doc of getAllDocuments()) {
      const scope = getPackagePopupScope(doc);
      if (!scope) continue;
      const found = findOkElement(scope);
      if (found) {
        const clickable = found.closest('a, button, input, [onclick], [role="button"]') || found;
        log('Clicking OK');
        log('');
        clickable.click();
        return true;
      }
    }
    throw new Error('OK button not found — inspect the popup and tell me its exact markup.');
  }

  // Generic "visible Edit pencil icons" finder — works for the Umr Group list
  // AND the Packages grid inside a group's detail view, since both use the
  // same icon convention and only one such grid is visible at a time.
  function getVisibleEditButtons() {
    const popup = document.getElementById('DialogContent');
    return Array.from(document.querySelectorAll('a[data-isimage="true"]'))
      .filter((a) => a.querySelector('img[alt="Edit"], img[title="Edit"]'))
      .filter((a) => !popup || !popup.contains(a))
      .filter((a) => a.offsetParent !== null);
  }

  // ---------------- Generic grid-column lookup (by visible header text) ----------------

  // Finds the header <td> for a column by its exact visible text (e.g.
  // "Available Seats"). Header text usually sits in a nested table inside the
  // real header cell, so this locates the leaf text node then climbs back up
  // to the actual <td> that is a direct child of the header <tr>.
  function findHeaderCell(doc, headerText) {
    const leaf = findVisibleByExactText(doc, headerText);
    if (!leaf) return null;
    let node = leaf;
    while (node && !(node.tagName === 'TD' && node.parentElement && node.parentElement.tagName === 'TR')) {
      node = node.parentElement;
    }
    return node;
  }

  // Matches columns by their actual on-screen horizontal position rather than
  // counting <td> children — counting broke when the header row and data
  // rows didn't have the exact same cell structure (e.g. an extra checkbox
  // cell), silently reading the wrong column for every row identically.
  function getColumnXRange(headerText) {
    const headerTd = findHeaderCell(document, headerText);
    if (!headerTd) return null;
    const rect = headerTd.getBoundingClientRect();
    return { left: rect.left, right: rect.right };
  }

  function getCellElByColumnRange(rowEl, xRange) {
    if (!rowEl || !xRange) return null;
    let best = null;
    let bestOverlap = 0;
    for (const td of Array.from(rowEl.children)) {
      const r = td.getBoundingClientRect();
      const overlap = Math.min(r.right, xRange.right) - Math.max(r.left, xRange.left);
      if (overlap > bestOverlap) { bestOverlap = overlap; best = td; }
    }
    return best;
  }

  function getCellTextByColumnRange(rowEl, xRange) {
    const td = getCellElByColumnRange(rowEl, xRange);
    return td ? td.textContent.trim() : null;
  }

  // Reads the tick box of a group row's "Active" column straight from the
  // list: true / false, or null when it cannot be read (callers then open
  // the group and let the form decide). DevExpress shows a boolean either as
  // a real checkbox input or as an image/span whose class says
  // ...CheckBoxChecked / ...CheckBoxUnchecked.
  function getGroupActiveFromRow(rowEl) {
    const td = getCellElByColumnRange(rowEl, getColumnXRange('Active'));
    if (!td) return null;
    const cb = td.querySelector('input[type="checkbox"]');
    if (cb) return !!cb.checked;
    const nodes = [td, ...Array.from(td.querySelectorAll('*'))];
    for (const el of nodes) {
      const cls = String((el.className && el.className.baseVal !== undefined) ? el.className.baseVal : el.className || '');
      const hint = cls + ' ' + (el.getAttribute('alt') || '') + ' ' + (el.getAttribute('title') || '') + ' ' + (el.getAttribute('src') || '');
      if (/unchecked/i.test(hint)) return false;
      if (/checkbox\w*checked|checked/i.test(hint)) return true;
    }
    return null;
  }

  // A stable name for a group row (its Group Code, e.g. UG-100900), so the
  // run can tell "rows I have already looked at" from new ones.
  function groupRowKey(rowEl, codeX) {
    const t = (getCellTextByColumnRange(rowEl, codeX) || '').trim();
    if (t) return t.toUpperCase();
    const m = (rowEl ? rowEl.textContent : '').match(/UG-\d+/i);
    return m ? m[0].toUpperCase() : (rowEl ? rowEl.textContent.replace(/\s+/g, ' ').trim() : '');
  }

  // Reads a group row's "Available Seats" value straight from the Umr Group
  // list, without opening the group. Returns null if the column can't be
  // found (fails open — treated as "don't skip" by callers).
  function getGroupAvailableSeats(rowEl) {
    const xRange = getColumnXRange('Available Seats');
    const raw = getCellTextByColumnRange(rowEl, xRange);
    if (raw == null) return null;
    return parseNumber(raw);
  }

  // ---------------- Group trip duration (parsed from the Group Title text) ----------------

  const MONTH_ABBR = {
    JAN: 0, FEB: 1, MAR: 2, APR: 3, MAY: 4, JUN: 5,
    JUL: 6, AUG: 7, SEP: 8, OCT: 9, NOV: 10, DEC: 11,
  };

  // Extracts the "DDMon-DDMon" date range from a group's title/short
  // description (e.g. "SV 02SEP-23SEP PEW-JED-PEW GROUP") and returns the
  // number of days between them. No year is present in the text, so this
  // uses an arbitrary reference year and rolls the end date into the next
  // year if its month/day comes before the start (e.g. 28DEC-04JAN).
  // Deliberately does NOT use the Travel Date / Return Date columns — those
  // have been unreliable on this CRM.
  function parseGroupDurationFromTitle(text) {
    if (!text) return null;
    const m = text.match(/(\d{1,2})\s*-?\s*([A-Za-z]{3})\s*-\s*(\d{1,2})\s*-?\s*([A-Za-z]{3})/); // 12SEP-27SEP or 12-Dec - 02-Jan
    if (!m) return null;
    const [, d1, mon1, d2, mon2] = m;
    const mi1 = MONTH_ABBR[mon1.toUpperCase()];
    const mi2 = MONTH_ABBR[mon2.toUpperCase()];
    if (mi1 == null || mi2 == null) return null;
    const year = 2024; // arbitrary reference year, only the difference matters
    const endYear = (mi2 < mi1 || (mi2 === mi1 && Number(d2) < Number(d1))) ? year + 1 : year;
    const start = new Date(year, mi1, Number(d1));
    const end = new Date(endYear, mi2, Number(d2));
    return Math.round((end.getTime() - start.getTime()) / (1000 * 60 * 60 * 24));
  }

  function getGroupDurationDaysFromRow(rowEl) {
    if (!rowEl) return null;
    return parseGroupDurationFromTitle(rowEl.textContent);
  }

  // ---------------- Group PNR filter ----------------

  // The pasted text is NOT parsed as a table: it is cut into words (anything
  // that is not a letter or digit separates them), upper-cased, in the order
  // pasted, duplicates dropped. NO length limit: a word only does something
  // when it equals a PNR or group number that really is on the page, so words
  // that are not PNRs (other columns, a sentence) simply match no group.
  // Any paste format and any PNR length work.
  function pnrTokens(raw) {
    const out = [];
    for (const t of String(raw || '').toUpperCase().split(/[^A-Z0-9]+/)) {
      if (t && !out.includes(t)) out.push(t);
    }
    return out;
  }

  // The keys of a group row, i.e. everything a pasted word may name it by: the
  // words of its PNR cell (a cell can hold two, e.g. "41K1N2-4BMBX2"; cell
  // unreadable: every word of the row) AND its Group Code, so "UG-101065" is
  // found as UG-101065, UG101065 or just 101065.
  function groupKeyPieces(rowEl, pnrX, groupKey) {
    const cell = (getCellTextByColumnRange(rowEl, pnrX) || '').toUpperCase();
    let set;
    if (cell) set = new Set(cell.split(/[^A-Z0-9]+/).filter(Boolean));
    else {
      // PNR column not readable: every word of the row, but only words of 4+ characters
      // (a row also holds seat numbers, airport codes ... that no one means as a PNR)
      const words = (rowEl ? rowEl.textContent : '').toUpperCase().split(/[^A-Z0-9]+/);
      set = new Set(words.filter((w) => w.length >= 4));
    }
    const code = String(groupKey || '').toUpperCase();
    // "UG" alone is on EVERY group, so it is not a key; its digits and the joined code are
    code.split(/[^A-Z0-9]+/).filter((w) => w && w !== 'UG').forEach((w) => set.add(w));
    const joined = code.replace(/[^A-Z0-9]/g, '');
    if (joined) set.add(joined);
    return set;
  }

  // After "Save and Close" the group list needs time to come back (a slow save can take much
  // longer than a few seconds). The next group is picked ONLY when the list is really there:
  // no "Save and Close" on screen, and group rows (or "No data to display").
  const LIST_BACK_TIMEOUT = 120000;
  const LIST_LOADING_GRACE = 15000; // rows on screen this long count even if a loading panel still shows
  function groupListShowing() {
    if (findVisibleByExactText(document, 'Save and Close')) return false; // still on the group form
    return getVisibleEditButtons().some((b) => /UG-\d{4,}/i.test((b.closest('tr') || {}).textContent || ''))
      || !!findVisibleByExactText(document, 'No data to display');
  }

  // Waits until the list has been there for a moment. A list that does not come back STOPS the
  // run with an error - it must never look like a finished run.
  async function waitForGroupList(label, timeoutMs = LIST_BACK_TIMEOUT) {
    const t0 = Date.now();
    let listSince = 0, quietSince = 0; // list on screen since / on screen AND not loading since
    while (Date.now() - t0 < timeoutMs) {
      const now = Date.now();
      const shown = groupListShowing();
      listSince = shown ? (listSince || now) : 0;
      quietSince = shown && !dxLoadingVisible() ? (quietSince || now) : 0;
      // normally: there and quiet for a moment. A loading panel that never goes away cannot block the run.
      if ((quietSince && now - quietSince >= 800) || (listSince && now - listSince >= LIST_LOADING_GRACE)) return;
      await sleep(200);
    }
    const msg = 'STOPPED: the group list did not come back after saving ' + label + ' (waited ' + Math.round(timeoutMs / 1000) + ' seconds). Check that group, then run again.';
    log(msg);
    throw new Error(msg);
  }

  // Shared "all groups" loop: goes through every visible group, skips any with
  // Available Seats <= 0, and (if `durationFilter` is set) skips any whose
  // title-derived trip duration doesn't satisfy the comparator — all without
  // opening them. Otherwise opens, runs `processFn`, Save and Close, next.
  // `durationFilter` shape: { comparator: 'gt' | 'lt', days: number } or null.
  // `skipRow(rowEl)` (optional) returns a reason string when the row needs
  // nothing (e.g. already Active), so the group is never opened.
  //
  // The list is re-read before EVERY group and the next row is "the first
  // row I have not looked at yet" (by Group Code), never "row number i".
  // With a filter on the page (e.g. Active = unchecked) a saved group drops
  // out of the list and every row below moves up one place — counting by
  // position skipped a row each time.
  async function forEachVisibleGroup(processFn, filters = {}) {
    const { durationFilter, sectorDateList, includeFull, skipRow } = filters;
    log('Found', getVisibleEditButtons().length, 'groups.');
    if (durationFilter) {
      const op = durationFilter.comparator === 'gt' ? 'greater than' : 'less than';
      log('Duration filter active: ' + op + ' ' + durationFilter.days + ' days');
    }
    // sectorDateList is now the pasted PNR text (a string) or null.
    const tokens = (typeof sectorDateList === 'string' && sectorDateList.trim()) ? pnrTokens(sectorDateList) : null;
    const pnrHits = new Set();
    if (tokens) log('PNR filter active: groups are opened in the order the PNRs were pasted (' + tokens.length + ' words read from the paste)');

    const seen = new Set(); // Group Codes already looked at in this run
    let n = 0;              // how many rows were looked at
    let emptyChecks = 0;

    for (let guard = 0; guard < 5000; guard++) {
      let btn = null, rowEl = null, key = null, hitTok = null;
      // re-query: the list re-renders after every save - and may come back laid out differently,
      // so the column positions are read again too
      const codeX = getColumnXRange('Group Code');
      const pnrX = tokens ? getColumnXRange('PNR') : null;
      const rowsNow = getVisibleEditButtons().map((b) => { const r = b.closest('tr'); return { b, r, k: groupRowKey(r, codeX) }; });
      if (tokens) {
        // PNR filter: the FIRST pasted PNR that still has an unvisited row on the page decides the next group.
        pick: for (const tok of tokens) {
          for (const x of rowsNow) {
            if (!seen.has(x.k) && groupKeyPieces(x.r, pnrX, x.k).has(tok)) { btn = x.b; rowEl = x.r; key = x.k; hitTok = tok; pnrHits.add(tok); break pick; }
          }
        }
      } else {
        const x = rowsNow.find((y) => !seen.has(y.k));
        if (x) { btn = x.b; rowEl = x.r; key = x.k; }
      }
      if (!btn) {
        // The grid may still be reloading after the last save: look twice more before ending.
        if (emptyChecks++ < 2) { await sleep(GROUP_DELAY); continue; }
        break;
      }
      emptyChecks = 0;
      seen.add(key);
      n++;
      const tag = `##### Group ${n} (${key})`;

      const seats = rowEl ? getGroupAvailableSeats(rowEl) : null;
      // includeFull: Activate/Deactivate must also reach sold-out groups.
      if (!includeFull && seats !== null && seats <= 0) {
        log(`${tag}: Available Seats = ${seats} — skipping #####`);
        continue;
      }

      if (durationFilter) {
        const duration = getGroupDurationDaysFromRow(rowEl);
        const passes = duration != null && (
          durationFilter.comparator === 'gt' ? duration > durationFilter.days : duration < durationFilter.days
        );
        if (!passes) {
          log(`${tag}: duration = ${duration == null ? 'unknown (title pattern not found)' : duration + ' days'} — doesn't match filter, skipping #####`);
          continue;
        }
      }

      if (skipRow) {
        const why = skipRow(rowEl);
        if (why) { log(`${tag}: ${why} — not opened #####`); continue; }
      }

      log(`${tag} ${seats !== null ? '(Available Seats: ' + seats + ')' : ''} #####`);
      btn.click();
      await waitForText('Save and Close');
      await sleep(GROUP_DELAY);

      await processFn({ pnr: hitTok, key });

      clickSaveAndClose();
      await waitForGroupList(key);
      await sleep(GROUP_DELAY);
    }
    log('Looked at', n, 'group rows. Rows on the list at the end:', getVisibleEditButtons().length);

    if (tokens) {
      // Typo check: pasted codes that look like a PNR (6 characters, letter + digit) or a
      // group number (6 digits, or UG + 6 digits) and that no group had.
      const missing = tokens.filter((t) => /^(?:UG\d{6}|\d{6}|(?=.*\d)(?=.*[A-Z])[A-Z0-9]{6})$/.test(t) && !pnrHits.has(t));
      log(missing.length ? 'Pasted PNR / group-number codes with no matching group: ' + missing.join(', ') : 'Every pasted PNR / group number matched a group.');
    }
  }

  // ---------------- The Packages tab ----------------

  // Package work (room prices, exact prices, display order) needs the group form's Packages
  // grid ON SCREEN. A form opens on the tab that was used last (e.g. Ticket Details after a
  // provider run), so every package function starts with ensurePackagesTab(), the same way the
  // provider / baggage modes open their own tab. Headers of the Packages grid:
  const PACKAGES_HEADERS = ['Double Room', 'Triple Room', 'Display Order'];
  const packagesGridShowing = () => PACKAGES_HEADERS.some((h) => !!findHeaderCell(document, h));

  // The "Packages" label INSIDE the page control's tab strip (a DevExpress tab: class dxtc...).
  // Only that one: the page may also show a "Packages" link elsewhere (navigation menu) and
  // clicking that would leave the form.
  function findPackagesTabLink() {
    const leaves = Array.from(document.querySelectorAll('*'))
      .filter((el) => el.children.length === 0 && el.textContent.trim() === 'Packages' && isVisible(el));
    return leaves.find((el) => el.closest('[class*="dxtc"]')) || null;
  }

  // Best effort, never throws and never blocks for long: grid already showing = nothing to do;
  // otherwise click the tab and wait (up to timeoutMs) for the grid. false = it did not show
  // (the caller goes on with what is on screen, exactly as before this existed).
  async function ensurePackagesTab(timeoutMs = 4000) {
    if (packagesGridShowing()) return true;
    const tab = findPackagesTabLink();
    if (!tab) { log('Packages tab: its tab link was not found - going on with what is on screen'); return false; }
    (tab.closest('a') || tab).click();
    const t0 = Date.now();
    while (Date.now() - t0 < timeoutMs) {
      if (packagesGridShowing()) { await sleep(400); return true; }
      await sleep(150);
    }
    log('Packages tab: the grid was not seen after opening the tab - going on with what is on screen');
    return false;
  }

  // Adjust every package row in whatever "Packages" grid is currently visible.
  async function adjustPackagesInView(includeRooms = true, includeChildInfant = false) {
    await ensurePackagesTab();
    log('Adjustment amount:', ROOM_ADJUSTMENT, '| Room Prices:', includeRooms, '| Child/Infant:', includeChildInfant);
    let count = getVisibleEditButtons().length;
    log('Found', count, 'packages in this view.');

    for (let i = 0; i < count; i++) {
      log(`--- Package ${i + 1} of ${count} ---`);
      const buttons = getVisibleEditButtons(); // re-query: grid re-renders after each save
      const btn = buttons[i];
      if (!btn) { log('Button missing at index', i, '- stopping.'); break; }

      btn.click();
      await waitForPackagePopupField(ROOM_FIELD_LABELS[0]);
      await sleep(STEP_DELAY);

      await adjustOpenPackagePopupFields(includeRooms, includeChildInfant);
      clickOkOnPackagePopup();

      await waitForPackagePopupFieldGone(ROOM_FIELD_LABELS[0]);
      await sleep(STEP_DELAY);
    }
    log('Packages in this view done.');
  }

  function clickSaveAndClose() {
    const el = findVisibleByExactText(document, 'Save and Close');
    if (!el) throw new Error('"Save and Close" not found — is the group detail view open?');
    const clickable = el.closest('a, button, [onclick], [role="button"]') || el;
    clickable.click();
  }

  // ---------------- Exact price table (paste rows, set values directly) ----------------

  // Sets a field to an exact value (unlike applyDelta, does NOT skip on current
  // value being 0 — you're explicitly pricing it). Skips entirely if `value`
  // is null (blank cell / blank box = leave this field alone).
  function setAbsolute(input, value, label) {
    if (value == null) return;
    const ctrl = getControlForInput(input);
    if (ctrl) {
      const current = ctrl.GetValue() || 0;
      ctrl.SetValue(value);
      log(label, current, '->', value);
    } else {
      const current = parseNumber(input.value);
      setNativeValue(input, Number(value).toFixed(2));
      input.dispatchEvent(new Event('input', { bubbles: true }));
      input.dispatchEvent(new Event('change', { bubbles: true }));
      log(label, current, '->', value);
    }
  }

  // Parses pasted spreadsheet rows into arrays of 4 numbers/nulls:
  // [Quint/Sharing, Quad, Triple, Double]. Blank cells (e.g. a leading tab
  // with nothing before it) become null and are left untouched.
  function parsePriceTable(raw) {
    return raw
      .split(/\r?\n/)
      .filter((line) => line.trim().length > 0) // drop genuinely blank lines only
      .map((line) => {
        // IMPORTANT: split the line as-is (not trimmed) — a leading tab means
        // the first cell (Quint/Sharing) was left blank in the spreadsheet,
        // and trimming would silently erase that and shift every value left.
        const cells = line.includes('\t') ? line.split('\t') : line.split(/ {2,}/);
        const values = cells.map((c) => {
          const t = c.trim();
          if (t === '') return null;
          const n = parseFloat(t.replace(/,/g, ''));
          return isNaN(n) ? null : n;
        });
        while (values.length < 4) values.push(null);
        return values.slice(0, 4);
      });
  }

  // `row` may be null (no room-price row for this package — leave Double/Triple/
  // Quad/Quint/Sharing untouched). `childValue` / `infantValue` may be null
  // (blank box — leave that field untouched); when present they're the SAME
  // flat number applied to every package.
  async function applyExactPricesToOpenPackagePopup(row, childValue, infantValue) {
    if (row) {
      const [quintSharing, quad, triple, double] = row;

      if (quintSharing != null) {
        const quintInput = findInPackagePopup('Quint Room:');
        if (quintInput) setAbsolute(quintInput, quintSharing, 'Quint Room:');
        else log('field not found: Quint Room:');
        await sleep(120);

        const sharingInput = findInPackagePopup('Sharing:');
        if (sharingInput) setAbsolute(sharingInput, quintSharing, 'Sharing:');
        else log('field not found: Sharing:');
        await sleep(120);
      } else {
        log('Quint Room / Sharing: blank in table — leaving as is');
      }

      const quadInput = findInPackagePopup('Quad Room:');
      if (quadInput) setAbsolute(quadInput, quad, 'Quad Room:');
      await sleep(120);

      const tripleInput = findInPackagePopup('Triple Room:');
      if (tripleInput) setAbsolute(tripleInput, triple, 'Triple Room:');
      await sleep(120);

      const doubleInput = findInPackagePopup('Double Room:');
      if (doubleInput) setAbsolute(doubleInput, double, 'Double Room:');
      await sleep(120);
    } else {
      log('No room price row for this package — Double/Triple/Quad/Quint/Sharing left untouched.');
    }

    if (childValue != null) {
      const childInput = findInPackagePopup('Child Without Bed:');
      if (childInput) setAbsolute(childInput, childValue, 'Child Without Bed:');
      else log('field not found: Child Without Bed:');
      await sleep(120);
    }

    if (infantValue != null) {
      const infantInput = findInPackagePopup('Infant Price:');
      if (infantInput) setAbsolute(infantInput, infantValue, 'Infant Price:');
      else log('field not found: Infant Price:');
      await sleep(120);
    }
  }

  // Reads a package row's currently-displayed values straight from the grid
  // columns (Double Room, Triple Room, etc. are visible there already), so
  // we can decide whether a row needs editing at all without opening it.
  function getPackageGridColumns() {
    return {
      double: getColumnXRange('Double Room'),
      triple: getColumnXRange('Triple Room'),
      quad: getColumnXRange('Quad Room'),
      sharing: getColumnXRange('Sharing'),
      quint: getColumnXRange('Quint Room'),
      child: getColumnXRange('Child Without Bed'),
      infant: getColumnXRange('Infant Price'),
    };
  }

  function readPackageGridValues(rowEl, cols) {
    const num = (xRange) => {
      const raw = getCellTextByColumnRange(rowEl, xRange);
      return raw == null ? null : parseNumber(raw);
    };
    return {
      double: num(cols.double),
      triple: num(cols.triple),
      quad: num(cols.quad),
      sharing: num(cols.sharing),
      quint: num(cols.quint),
      child: num(cols.child),
      infant: num(cols.infant),
    };
  }

  // True if applying (row, childValue, infantValue) would actually change
  // anything compared to what's already showing in the grid for this package.
  function exactPriceRowNeedsChange(current, row, childValue, infantValue) {
    const differs = (target, currentVal) => target != null && Math.round(target) !== Math.round(currentVal || 0);
    if (row) {
      const [quintSharing, quad, triple, double] = row;
      if (differs(quintSharing, current.quint)) return true;
      if (differs(quintSharing, current.sharing)) return true;
      if (differs(quad, current.quad)) return true;
      if (differs(triple, current.triple)) return true;
      if (differs(double, current.double)) return true;
    }
    if (differs(childValue, current.child)) return true;
    if (differs(infantValue, current.infant)) return true;
    return false;
  }

  // Applies one row of the pasted table per package (if provided), plus the
  // flat Child/Infant values (if provided), to whatever Packages grid is
  // currently visible. `rows` may be an empty array (room prices skipped
  // entirely). Always walks every visible package, since Child/Infant apply
  // to all of them regardless of how many room-price rows were given. Skips
  // opening a package entirely if its grid values already match every
  // targeted field — only Exact Prices mode can know this upfront.
  async function applyExactPricesInView(rows, childValue, infantValue) {
    await ensurePackagesTab();
    const buttonCount = getVisibleEditButtons().length;

    if (rows.length) {
      log('Parsed room price table (null = will be left untouched):');
      console.table(rows.map((r, i) => ({ row: i + 1, quintSharing: r[0], quad: r[1], triple: r[2], double: r[3] })));
      if (rows.length !== buttonCount) {
        log('NOTE: table has', rows.length, 'rows but this view has', buttonCount, 'packages — room prices only apply to the first', rows.length, '.');
      }
    } else {
      log('No room price table provided — Double/Triple/Quad/Quint/Sharing left untouched for all packages.');
    }
    log('Child Without Bed exact value:', childValue == null ? '(blank — skipped)' : childValue);
    log('Infant Price exact value:', infantValue == null ? '(blank — skipped)' : infantValue);

    const cols = getPackageGridColumns();

    for (let i = 0; i < buttonCount; i++) {
      const buttons = getVisibleEditButtons(); // re-query: grid re-renders after each save
      const btn = buttons[i];
      if (!btn) { log('Button missing at index', i, '- stopping.'); break; }

      const row = i < rows.length ? rows[i] : null;
      const current = readPackageGridValues(btn.closest('tr'), cols);

      if (!exactPriceRowNeedsChange(current, row, childValue, infantValue)) {
        log(`--- Package ${i + 1} of ${buttonCount}: already matches — skipping ---`);
        continue;
      }

      log(`--- Package ${i + 1} of ${buttonCount} (exact price) ---`);
      await openPackageAndSetPrices(btn, row, childValue, infantValue);
    }
    log('Exact price entry done.');
  }

  // Opens one package row, sets its prices (`row` = [sharing/quint, quad, triple, double],
  // null = leave that box) and presses OK.
  async function openPackageAndSetPrices(btn, row, childValue, infantValue) {
    btn.click();
    await waitForPackagePopupField(ROOM_FIELD_LABELS[0]);
    await sleep(STEP_DELAY);

    await applyExactPricesToOpenPackagePopup(row, childValue, infantValue);
    clickOkOnPackagePopup();

    await waitForPackagePopupFieldGone(ROOM_FIELD_LABELS[0]);
    await sleep(STEP_DELAY);
  }

  // ---------------- Exact prices from a CSV file ----------------
  // Columns (found by their header name): UG, UP, Market Sharing, Market Quad, Market Triple,
  // Market Double - one line per package. Sharing goes into BOTH Sharing and Quint Room. A 0
  // (or an empty cell) leaves that box as it is. Packages are matched by PACKAGE CODE, never
  // by their position in the list.

  // "UP-112208" / "up112208" / "112208" -> "112208"; anything else -> ''.
  function pkgCode(x) {
    const m = String(x || '').toUpperCase().replace(/[^A-Z0-9]/g, '').match(/^(?:UP)?(\d+)$/);
    return m ? m[1] : '';
  }

  function splitDelimited(line, delim) {
    const out = [];
    let cur = '', quoted = false;
    for (let i = 0; i < line.length; i++) {
      const c = line[i];
      if (c === '"') { if (quoted && line[i + 1] === '"') { cur += '"'; i++; } else quoted = !quoted; }
      else if (c === delim && !quoted) { out.push(cur); cur = ''; }
      else cur += c;
    }
    out.push(cur);
    return out.map((x) => x.trim());
  }

  // -> { groups: Map(group digits -> Map(package digits -> [sharing, quad, triple, double])),
  //      packages, zeros, errors: [] }. ANY error means the file is not used at all.
  function parsePriceCsv(text) {
    const result = { groups: new Map(), packages: 0, zeros: 0, errors: [] };
    const lines = String(text || '').replace(/^\uFEFF/, '').split(/\r?\n/);
    const first = lines.findIndex((l) => l.trim());
    if (first < 0) { result.errors.push('The file is empty.'); return result; }
    const headLine = lines[first];
    const delim = headLine.includes('\t') ? '\t' : (headLine.includes(';') && !headLine.includes(',')) ? ';' : ',';
    const head = splitDelimited(headLine, delim).map((h) => h.toLowerCase());
    const find = (re) => head.findIndex((h) => re.test(h));
    const col = { ug: find(/^ug$|group/), up: find(/^up$|package/), sharing: find(/sharing/), quad: find(/quad/), triple: find(/triple/), double: find(/double/) };
    const missing = Object.keys(col).filter((k) => col[k] < 0);
    if (missing.length) { result.errors.push('Column(s) not found in the first line: ' + missing.join(', ') + '. Expected: UG, UP, Market Sharing, Market Quad, Market Triple, Market Double.'); return result; }

    const seen = new Map(); // package -> "group|prices"
    for (let i = first + 1; i < lines.length; i++) {
      if (!lines[i].replace(/[,;\s"]/g, '')) continue; // blank line (Excel leaves ",,,,,")
      const cells = splitDelimited(lines[i], delim);
      const where = 'Line ' + (i + 1) + ': ';
      const ug = canonKey(cells[col.ug]);
      const up = pkgCode(cells[col.up]);
      if (!/^\d{6}$/.test(ug)) { result.errors.push(where + 'group code "' + (cells[col.ug] || '') + '" is not a UG number'); continue; }
      if (!up) { result.errors.push(where + 'package code "' + (cells[col.up] || '') + '" is not a UP number'); continue; }
      const prices = [];
      let bad = null, zeros = 0;
      for (const k of ['sharing', 'quad', 'triple', 'double']) {
        const raw = String(cells[col[k]] || '').replace(/[,\s]/g, '');
        if (raw === '') { prices.push(null); continue; }
        if (!/^\d+(\.\d+)?$/.test(raw)) { bad = k + ' price "' + cells[col[k]] + '" is not a number'; break; }
        const n = Number(raw);
        if (n === 0) zeros++;
        prices.push(n === 0 ? null : n);
      }
      if (bad) { result.errors.push(where + bad); continue; }
      const sig = ug + '|' + prices.join(',');
      if (seen.has(up)) { if (seen.get(up) !== sig) result.errors.push(where + 'package UP-' + up + ' appears twice with different values'); continue; }
      seen.set(up, sig);
      if (!result.groups.has(ug)) result.groups.set(ug, new Map());
      result.groups.get(ug).set(up, prices);
      result.packages++;
      result.zeros += zeros;
    }
    if (!result.packages && !result.errors.length) result.errors.push('No package lines found.');
    return result;
  }

  function packageCodeOfRow(rowEl, codeX) {
    const fromCell = pkgCode(getCellTextByColumnRange(rowEl, codeX));
    if (fromCell) return fromCell;
    const m = String(rowEl ? (rowEl.innerText || rowEl.textContent || '') : '').match(/UP-?\s?(\d{4,})/i);
    return m ? m[1] : '';
  }

  // The packages of the open group that are in `pkgMap` (package digits -> prices). `label`
  // names the group in the log. Returns how many of them were found on screen.
  async function applyCsvPricesInView(pkgMap, label, stats, reportMissing = true) {
    await ensurePackagesTab();
    const cols = getPackageGridColumns();
    const codeX = getColumnXRange('Package Code');
    const done = new Set();
    for (let guard = 0; guard < 500; guard++) {
      let hit = null;
      for (const btn of getVisibleEditButtons()) { // re-query: the grid re-renders after each save
        const rowEl = btn.closest('tr');
        const up = packageCodeOfRow(rowEl, codeX);
        if (up && pkgMap.has(up) && !done.has(up)) { hit = { btn, rowEl, up }; break; }
      }
      if (!hit) break;
      done.add(hit.up);
      const row = pkgMap.get(hit.up);
      if (!exactPriceRowNeedsChange(readPackageGridValues(hit.rowEl, cols), row, null, null)) {
        log('--- UP-' + hit.up + ' (' + label + '): already matches — skipping ---');
        stats.same++;
        continue;
      }
      log('--- UP-' + hit.up + ' (' + label + ') ---');
      await openPackageAndSetPrices(hit.btn, row, null, null);
      stats.changed++;
    }
    if (reportMissing) {
      const missing = Array.from(pkgMap.keys()).filter((u) => !done.has(u)).map((u) => 'UP-' + u);
      if (missing.length) {
        log('In the CSV but NOT on this group\'s package list (' + label + '):', missing.join(', '));
        stats.missing.push(...missing.map((u) => u + ' (' + label + ')'));
      }
    }
    return done.size;
  }

  // All groups: the groups of the file, in file order, sold-out ones included (the page's PNR /
  // duration boxes are not used).
  async function runAllGroupsCsvPrices(csv, fileName) {
    log('=== FULL RUN: exact prices from CSV "' + fileName + '": ' + csv.groups.size + ' group(s), ' + csv.packages + ' package(s) ===');
    const stats = { changed: 0, same: 0, missing: [] };
    const visited = new Set();
    await forEachVisibleGroup(async (ctx) => {
      const g = canonKey(ctx && ctx.key);
      const pkgMap = csv.groups.get(g);
      if (!pkgMap) { log('No CSV lines for this group — left as is'); return; }
      visited.add(g);
      await applyCsvPricesInView(pkgMap, 'UG-' + g, stats);
    }, { sectorDateList: Array.from(csv.groups.keys()).join('\n'), includeFull: true });
    const noGroup = Array.from(csv.groups.keys()).filter((g) => !visited.has(g)).map((g) => 'UG-' + g);
    if (noGroup.length) log('Groups in the CSV that were NOT on this list (check the page filter / pages):', noGroup.join(', '));
    log('=== CSV prices done. Packages changed:', stats.changed, '| already right:', stats.same, '| not found in their group:', stats.missing.length, '| groups not on the list:', noGroup.length, '===');
    if (stats.missing.length) log('Packages not found:', stats.missing.join(', '));
  }

  // Current view: the packages on screen that appear anywhere in the file.
  async function runCurrentCsvPrices(csv, fileName) {
    log('=== Exact prices from CSV "' + fileName + '", the open group ===');
    const all = new Map();
    for (const m of csv.groups.values()) for (const [up, prices] of m) all.set(up, prices);
    const stats = { changed: 0, same: 0, missing: [] };
    const found = await applyCsvPricesInView(all, 'open group', stats, false);
    if (!found) log('None of the packages on this screen is in the CSV file.');
    log('=== CSV prices done. Packages changed:', stats.changed, '| already right:', stats.same, '===');
  }

  // Full run: iterate every group in the list, open it, adjust every package
  // inside it, Save and Close, then move to the next group.
  async function runAllGroupsRoomPrices(includeRooms = true, includeChildInfant = false, durationFilter = null, sectorDateList = null) {
    log('=== FULL RUN: room/child-infant prices, all groups ===');
    log('Adjustment amount:', ROOM_ADJUSTMENT, '| Room Prices:', includeRooms, '| Child/Infant:', includeChildInfant);
    await forEachVisibleGroup(() => adjustPackagesInView(includeRooms, includeChildInfant), { durationFilter, sectorDateList });
    log('=== All groups done. ===');
  }

  // ---------------- Ticket cost adjustment (Ticket Details tab, no popup) ----------------

  function findTicketField(labelText) {
    for (const doc of getAllDocuments()) {
      const el = findFieldByLabel(doc, labelText);
      if (el && isVisible(el)) return el;
    }
    return null;
  }

  function waitForTicketField(labelText, timeout = 10000) {
    return new Promise((resolve, reject) => {
      const start = Date.now();
      const iv = setInterval(() => {
        const el = findTicketField(labelText);
        if (el) { clearInterval(iv); resolve(el); }
        else if (Date.now() - start > timeout) { clearInterval(iv); reject(new Error('Timeout waiting for ticket field: ' + labelText)); }
      }, 150);
    });
  }

  // Switches the open group form to its "Ticket Details" tab when it is not showing.
  async function ensureTicketDetailsTab() {
    if (!findTicketField('Adult Basic Fare:')) {
      clickTabByText('Ticket Details');
      await waitForTicketField('Adult Basic Fare:');
      await sleep(400);
    }
  }

  // true = the three boxes are the EXACT fares to set; false = amounts to add / subtract.
  const TICKET_EXACT_KEY = 'nebrasTicketExact';
  function loadTicketExact() {
    return localStorage.getItem(TICKET_EXACT_KEY) === 'true';
  }

  function loadTicketAmounts() {
    return {
      adult: Number(localStorage.getItem(TICKET_STORAGE.adult)) || 0,
      child: Number(localStorage.getItem(TICKET_STORAGE.child)) || 0,
      infant: Number(localStorage.getItem(TICKET_STORAGE.infant)) || 0,
    };
  }

  // Adjusts Adult/Child/Infant Basic Fare in whatever group detail view is
  // currently open. Switches to the "Ticket Details" tab first if needed.
  // Does NOT save — that's the caller's job (manual, or Save and Close in the
  // all-groups runner).
  async function adjustTicketCostsInView() {
    const amounts = loadTicketAmounts();
    const exact = loadTicketExact();
    log('Ticket cost amounts (' + (exact ? 'EXACT fares to set' : 'add / subtract') + ') — Adult:', amounts.adult, 'Child:', amounts.child, 'Infant:', amounts.infant);
    // setAbsolute(input, value, label) and applyDelta(input, delta, label) take the same arguments.
    const change = exact ? setAbsolute : applyDelta;

    await ensureTicketDetailsTab();

    for (const t of TICKET_FIELD_TARGETS) {
      const delta = amounts[t.name.toLowerCase()];
      if (!delta) { log(t.name, 'no amount set — skipping'); continue; }

      const basicInput = findTicketField(t.basicLabel);
      if (basicInput) change(basicInput, delta, t.basicLabel);
      else log('field not found:', t.basicLabel);
      await sleep(150);

      const receivableInput = findTicketField(t.receivableLabel);
      if (receivableInput) change(receivableInput, delta, t.receivableLabel);
      else log('field not found:', t.receivableLabel);
      await sleep(150);
    }
  }

  // One visit of a group form in the Ticket Costs mode. Every part is optional:
  // the fare amounts (any of Adult / Child / Infant that is set) and the Service
  // Provider (`provider` = a name, or null to skip it). Does not save.
  async function ticketCostsAndProviderInView(provider, label, stats) {
    const a = loadTicketAmounts();
    if (a.adult || a.child || a.infant) await adjustTicketCostsInView();
    if (provider) await setTicketServiceProvider(provider, label, stats);
  }

  // Full run: iterate every group, open it, adjust ticket costs and/or set the
  // Service Provider, Save and Close. With provider rows (PNR -> name) the PNRs of
  // those rows decide WHICH groups are opened and in WHAT order (the PNR filter box
  // is not used), and sold-out groups are included because the PNRs were listed on purpose.
  async function runAllGroupsTicketCosts(durationFilter = null, sectorDateList = null, providerRows = null) {
    const map = providerRows && providerRows.length ? buildProviderMap(providerRows) : null;
    const stats = { changed: 0, same: 0, failed: 0 };
    log('=== FULL RUN: ticket costs' + (map ? ' + service provider by PNR (' + map.size + ' PNR(s))' : '') + ', all groups ===');
    const amounts = loadTicketAmounts();
    log('Adult:', amounts.adult, 'Child:', amounts.child, 'Infant:', amounts.infant, loadTicketExact() ? '(EXACT fares)' : '(add / subtract)');
    await forEachVisibleGroup((ctx) => ticketCostsAndProviderInView(map && ctx ? map.get(ctx.pnr) : null, ctx && ctx.pnr, stats), {
      durationFilter,
      sectorDateList: map ? Array.from(map.keys()).join('\n') : sectorDateList,
      includeFull: !!map,
    });
    if (map) providerSummary(stats);
    log('=== All groups (ticket cost) done. ===');
  }

  // Current view: the open group form. `providerName` is just the name (no PNR: the group is already open).
  async function runCurrentTicket(providerName) {
    const stats = { changed: 0, same: 0, failed: 0 };
    await ticketCostsAndProviderInView(providerName || null, 'open group', stats);
    if (providerName) providerSummary(stats);
  }

  // Full run: apply the SAME pasted price table / child / infant values to
  // every group in the list. Assumes every group's Packages tab has the same
  // package rows in the same order — if that's not true for some groups,
  // review the console notes.
  async function runAllGroupsExactPrices(rows, childValue, infantValue, durationFilter = null, sectorDateList = null) {
    log('=== FULL RUN: exact prices, all groups (same values applied to each) ===');
    await forEachVisibleGroup(() => applyExactPricesInView(rows, childValue, infantValue), { durationFilter, sectorDateList });
    log('=== All groups (exact prices) done. ===');
  }

  // ---------------- Fix display order (1, 2, 3... matching on-screen row order) ----------------

  // Sets each package's "Display Order" field to its position (1-based) in
  // the currently visible Packages grid, top to bottom — but only opens a
  // package if its current Display Order doesn't already match. "Display
  // Order" is a visible grid column, so this can check before ever clicking
  // Edit.
  async function fixDisplayOrderInView() {
    await ensurePackagesTab();
    const count = getVisibleEditButtons().length;
    log('Checking display order for', count, 'packages (target: 1 to', count, ', top to bottom).');

    const displayOrderXRange = getColumnXRange('Display Order');

    for (let i = 0; i < count; i++) {
      const target = i + 1;
      const buttons = getVisibleEditButtons(); // re-query: grid re-renders after each save
      const btn = buttons[i];
      if (!btn) { log('Button missing at index', i, '- stopping.'); break; }

      const rowEl = btn.closest('tr');
      const currentRaw = getCellTextByColumnRange(rowEl, displayOrderXRange);
      const current = currentRaw == null ? null : parseNumber(currentRaw);

      if (current === target) {
        log(`--- Package ${i + 1} of ${count}: Display Order already ${target} — skipping ---`);
        continue;
      }

      log(`--- Package ${i + 1} of ${count}: Display Order ${current == null ? 'unknown' : current} -> ${target} ---`);
      btn.click();
      await waitForPackagePopupField('Display Order:');
      await sleep(STEP_DELAY);

      const input = findInPackagePopup('Display Order:');
      if (input) setAbsolute(input, target, 'Display Order:');
      else log('field not found: Display Order:');
      await sleep(150);

      clickOkOnPackagePopup();

      await waitForPackagePopupFieldGone('Display Order:');
      await sleep(STEP_DELAY);
    }
    log('Display order check done.');
  }

  // Full run: iterate every group, open it, fix display order on its
  // packages, Save and Close, then move to the next group.
  async function runAllGroupsFixDisplayOrder(durationFilter = null, sectorDateList = null) {
    log('=== FULL RUN: fix display order, all groups ===');
    await forEachVisibleGroup(() => fixDisplayOrderInView(), { durationFilter, sectorDateList });
    log('=== All groups (display order) done. ===');
  }

  // ---------------- Activate / Deactivate groups (group form's "Active" tick box) ----------------

  const ACTIVE_VALUE_KEY = 'nebrasActiveValue';
  const ACTIVE_FIXORDER_KEY = 'nebrasActiveFixOrder';

  // The "Active" box is a DevExpress ASPxClientCheckBox whose control id ends
  // _xaf_dviActive_Edit (its image is <id>_S_D, class ...CheckBoxChecked / ...Unchecked).
  function findActiveControl() {
    for (const doc of getAllDocuments()) {
      const win = doc.defaultView;
      if (!win || !win.ASPx) continue;
      let found = null;
      try {
        win.ASPx.GetControlCollection().ForEachControl((c) => {
          if (found || !/_xaf_dviActive_Edit$/.test(c.name || '')) return;
          const el = doc.getElementById(c.name);
          if (el && el.isConnected && isVisible(el)) found = c;
        });
      } catch (e) { /* ignore */ }
      if (found) return found;
    }
    return null;
  }

  function activeStateOf(c) {
    try { if (typeof c.GetChecked === 'function') { const v = c.GetChecked(); if (v === true || v === false) return v; } } catch (e) { /* fall through */ }
    const el = document.getElementById(c.name + '_S_D');
    if (el) return /Checked/.test(el.className) && !/Unchecked/.test(el.className);
    return null;
  }

  // Sets the Active box of the group form that is open. Does NOT save — the
  // caller does (manual, or Save and Close in the all-groups runner).
  async function setActiveInView(wantActive) {
    const word = wantActive ? 'Active' : 'not Active';
    const c = findActiveControl();
    if (!c) throw new Error('The "Active" box was not found — is a group form open?');
    const was = activeStateOf(c);
    if (was === wantActive) { log('Active: already ' + word + ' — left as is'); return; }
    try { if (typeof c.SetChecked === 'function') c.SetChecked(wantActive); } catch (e) { /* ignore */ }
    try { if (typeof c.RaiseValueChangedEvent === 'function') c.RaiseValueChangedEvent(); } catch (e) { /* ignore */ }
    if (activeStateOf(c) !== wantActive) {
      const img = document.getElementById(c.name + '_S_D');
      if (img) img.click();
    }
    await sleep(300);
    if (activeStateOf(c) !== wantActive) throw new Error('The "Active" box did not change to ' + word);
    log('Active:', was === null ? 'unknown' : (was ? 'Active' : 'not Active'), '->', word);
  }

  // Sets Active and, when asked, also fixes the packages' Display Order in the
  // SAME open group (one visit, one Save and Close). Does not save.
  async function setActiveAndMaybeOrder(wantActive, alsoFixOrder) {
    await setActiveInView(wantActive);
    if (alsoFixOrder) await fixDisplayOrderInView();
  }

  async function runAllGroupsActive(wantActive, durationFilter = null, sectorDateList = null, alsoFixOrder = false) {
    log('=== FULL RUN: ' + (wantActive ? 'activate' : 'deactivate') + ' groups' + (alsoFixOrder ? ' + fix display order' : '') + ' ===');
    await forEachVisibleGroup(() => setActiveAndMaybeOrder(wantActive, alsoFixOrder), {
      durationFilter, sectorDateList, includeFull: true,
      // The list's own Active tick box: a group already in the wanted state is never opened -
      // except when the display order is to be fixed too (the list cannot show that).
      skipRow: alsoFixOrder ? null : (rowEl) => {
        const st = getGroupActiveFromRow(rowEl);
        if (st === null) return null; // unreadable: open it, the form decides
        return st === wantActive ? 'already ' + (wantActive ? 'Active' : 'not Active') + ' in the list' : null;
      },
    });
    log('=== All groups (active) done. ===');
  }

  // ---------------- Service Provider by PNR (Ticket Details tab) ----------------

  const PROVIDER_STORAGE_KEY = 'nebrasProviderLastPaste';
  const BAGGAGE_STORAGE_KEY = 'nebrasBaggageLastPaste';
  const DATES_FIX_KEY = 'nebrasDatesFix';
  const normKey = (x) => String(x || '').toUpperCase().replace(/[^A-Z0-9]/g, '');

  // "Name (Pvt) Ltd" / "Name - Karachi" -> "Name": the shorter second search word.
  function providerCoreTerm(name) {
    return String(name || '').replace(/\s*\([^)]*\)\s*$/, '').replace(/\s+-\s+.*$/, '').trim();
  }

  // Rows: PNR first, then the provider name. Tab, comma or spaces between;
  // a header line or a row without a PNR-looking first word is ignored.
  // ONE spelling per key so the pasted rows and the group loop agree: a group
  // number "UG-101065" / "UG101065" / "101065" becomes "101065"; a PNR stays itself.
  function canonKey(x) {
    const k = String(x || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
    const m = k.match(/^UG(\d{6})$/);
    return m ? m[1] : k;
  }

  function parseProviderRows(raw) {
    const rows = [];
    for (const line0 of String(raw || '').split(/\r?\n/)) {
      const line = line0.trim();
      if (!line) continue;
      let pnr = '', provider = '';
      if (line.includes('\t')) {
        const c = line.split('\t').map((x) => x.trim()).filter(Boolean);
        pnr = c[0] || ''; provider = c.slice(1).join(' ');
      } else {
        // No tab: the key is ONE word (or a group number like "UG-101065" / "ug 101065") followed by a
        // comma, a colon / dash or a space. The comma form needs the key BEFORE the comma to be that
        // single word: "4SQ3D4 SKY PASS, TRAVELS" is key 4SQ3D4 + name "SKY PASS, TRAVELS", not
        // key "4SQ3D4SKYPASS" + name "TRAVELS" (the old text-before-the-first-comma rule).
        const m = line.match(/^(UG\s*-?\s*\d{6}|[A-Za-z0-9]+)\s*,\s*(.+)$/i)
          || line.match(/^(UG\s*-?\s*\d{6})(?:\s*[:=-]\s*|\s+)(.+)$/i)
          || line.match(/^([A-Za-z0-9]+)(?:\s*[:=-]\s*|\s+)(.+)$/);
        if (m) { pnr = m[1]; provider = m[2].trim(); }
      }
      pnr = canonKey(pnr);
      provider = provider.replace(/^["']+|["']+$/g, '').trim();
      if (!pnr || !provider) continue;
      // a header line such as "PNR <tab> Provider" or "Group No, Service Provider" is not a row
      if (/^(PNR|GROUP\w*|KEY)$/.test(pnr) && /provider|supplier|vendor|name|baggage/i.test(provider)) continue;
      rows.push({ pnr, provider });
    }
    return rows;
  }

  function buildProviderMap(rows) {
    const map = new Map();
    for (const r of rows) {
      if (map.has(r.pnr)) { log('PNR / group number', r.pnr, 'is listed twice - the first row is used'); continue; }
      map.set(r.pnr, r.provider);
    }
    return map;
  }

  // ---- small DOM helpers (a user-like click, Enter key, text typed with events)

  function realClick(el) {
    if (!el) return false;
    try { el.scrollIntoView({ block: 'center', inline: 'nearest' }); } catch (e) { /* ignore */ }
    const win = el.ownerDocument.defaultView;
    const r = el.getBoundingClientRect();
    const common = { bubbles: true, cancelable: true, view: win, clientX: r.left + Math.min(10, Math.max(3, r.width / 2)), clientY: r.top + Math.max(3, r.height / 2), button: 0, buttons: 1 };
    for (const t of ['mouseover', 'mousemove', 'mousedown', 'mouseup', 'click']) {
      try { el.dispatchEvent(new MouseEvent(t, common)); } catch (e) { /* ignore */ }
    }
    return true;
  }

  function pressEnter(el) {
    const o = { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true, cancelable: true };
    el.dispatchEvent(new KeyboardEvent('keydown', o));
    el.dispatchEvent(new KeyboardEvent('keypress', o));
    el.dispatchEvent(new KeyboardEvent('keyup', o));
  }

  function typeInto(el, text) {
    el.focus();
    setNativeValue(el, text);
    el.dispatchEvent(new Event('input', { bubbles: true }));
    el.dispatchEvent(new Event('change', { bubbles: true }));
  }

  function visibleTextInputs() {
    const out = [];
    for (const doc of getAllDocuments()) {
      for (const el of Array.from(doc.querySelectorAll('input[type="text"], input:not([type])'))) {
        if (isVisible(el) && !el.readOnly && !el.disabled) out.push(el);
      }
    }
    return out;
  }

  const isLookupSearchBox = (el) => /_xaf_a\d+_Ed_I$/.test(el.id || '') || (el.value || '').trim().toLowerCase() === 'text to search...';

  // The popup's search box is the text box that is NEW after clicking Find. The
  // page already has its own "Text to search..." box in the top bar, so looking
  // for that text alone would find (and type into) the wrong one.
  async function waitForNewLookupInput(beforeSet, timeout) {
    const start = Date.now();
    while (Date.now() - start < timeout) {
      const fresh = visibleTextInputs().filter((el) => !beforeSet.has(el));
      const pick = fresh.find(isLookupSearchBox) || fresh[0];
      if (pick) return pick;
      await sleep(200);
    }
    return null;
  }

  function dxLoadingVisible() {
    for (const doc of getAllDocuments()) {
      for (const el of Array.from(doc.querySelectorAll('.dxlpLoadingPanel, .dxlpLoadingPanelWithShadow, [id*="LoadingPanel"]'))) {
        if (!/LoadingPanel|dxlpLoading/i.test((el.id || '') + ' ' + (typeof el.className === 'string' ? el.className : ''))) continue;
        const st = el.ownerDocument.defaultView.getComputedStyle(el);
        if (st.display === 'none' || st.visibility === 'hidden' || Number(st.opacity) === 0) continue;
        const r = el.getBoundingClientRect();
        if (r.width >= 8 && r.height >= 8 && isVisible(el)) return true;
      }
    }
    return false;
  }

  const lookupRowsIn = (scope) => Array.from(scope.querySelectorAll('tr[id*="_DXDataRow"]')).filter(isVisible);
  // Text a person can SEE. textContent would also return the <script> code that
  // DevExpress puts inside some cells (e.g. a command-button cell).
  const visText = (el) => (typeof el.innerText === 'string' ? el.innerText : (el.textContent || ''));
  const rowName = (tr) => visText(tr).replace(/\s+/g, ' ').trim();

  // Waits until the list under the search box stops changing. `prevSig` is what
  // was listed before the search: the list counts as "answered" once it differs
  // from it and stays the same for 600 ms (or, if it never differs, after the
  // timeout - the search may legitimately return the same single row).
  async function waitForLookupRows(scope, timeout, prevSig) {
    const start = Date.now();
    let lastSig = null, since = Date.now();
    while (Date.now() - start < timeout) {
      if (!dxLoadingVisible()) {
        const rows = lookupRowsIn(scope);
        const sig = rows.map(rowName).join('|');
        if (sig !== lastSig) { lastSig = sig; since = Date.now(); }
        if (sig !== prevSig && Date.now() - since >= 600) return rows;
      } else { lastSig = null; }
      await sleep(150);
    }
    return lookupRowsIn(scope);
  }

  // How well a result row matches the wanted name: 100 = a cell is exactly the
  // name; lower = one contains the other. 0 = not a match. Never a prefix guess.
  function scoreProviderRow(tr, wantFull, wantCore) {
    const cells = Array.from(tr.children).map((td) => normKey(visText(td))).filter(Boolean);
    let best = 0;
    for (const c of cells) {
      if (c === wantFull) best = Math.max(best, 100);
      else if (wantCore && c === wantCore) best = Math.max(best, 90);
      else if (wantFull.length >= 5 && c.includes(wantFull)) best = Math.max(best, 80);
      else if (c.length >= 5 && wantFull.includes(c)) best = Math.max(best, 70);
      else if (wantCore.length >= 5 && c.includes(wantCore)) best = Math.max(best, 65);
    }
    return best;
  }

  // -> { row, viaOnly } | { ambiguous: [names] } | null
  function pickBestProviderRow(rows, wantFull, wantCore) {
    if (!rows.length) return null;
    const scored = rows.map((tr) => ({ tr, sc: scoreProviderRow(tr, wantFull, wantCore) }));
    const top = Math.max(...scored.map((x) => x.sc));
    if (top >= 65) {
      const tops = scored.filter((x) => x.sc === top);
      if (tops.length === 1) return { row: tops[0].tr, viaOnly: false };
      return { ambiguous: tops.map((x) => rowName(x.tr)) };
    }
    // The popup's own search already filtered the list by what was typed: a
    // single row left is that provider even if the names are written differently.
    if (rows.length === 1) return { row: rows[0], viaOnly: true };
    return null;
  }

  function findButtonByText(docs, text) {
    for (const doc of docs) {
      const cands = Array.from(doc.querySelectorAll('input[type="button"], input[type="submit"], button, a, td, span'))
        .filter((el) => isVisible(el) && (el.value || el.textContent || '').trim().toLowerCase() === text);
      if (cands.length) {
        const el = cands[cands.length - 1];
        return el.closest('input, button, a, [onclick], [role="button"]') || el;
      }
    }
    return null;
  }

  const lookupDocs = (input) => [input.ownerDocument, ...getAllDocuments().filter((d) => d !== input.ownerDocument)];
  const lookupClosed = (input) => !input.isConnected || !isVisible(input);

  async function waitLookupClosed(input, timeout) {
    const start = Date.now();
    while (Date.now() - start < timeout) {
      if (lookupClosed(input)) return true;
      await sleep(150);
    }
    return lookupClosed(input);
  }

  async function cancelLookup(input) {
    const c = findButtonByText(lookupDocs(input), 'cancel');
    if (c) realClick(c);
    await waitLookupClosed(input, 3000);
  }

  // Types the name into the popup's search box and returns the row to use.
  // Full name first, then the shorter core name; the first search that gives a
  // clear answer wins. -> { row, viaOnly } | { ambiguous } | null
  async function chooseProviderInLookup(input, provider) {
    const scope = input.closest('.dxpc-mainDiv, .dxpcLite, [id*="_PW-1"]') || input.ownerDocument;
    const wantFull = normKey(provider);
    const core = providerCoreTerm(provider);
    const wantCore = normKey(core);
    const terms = core && core !== provider ? [provider, core] : [provider];
    for (const term of terms) {
      const prevSig = lookupRowsIn(scope).map(rowName).join('|');
      typeInto(input, '');
      await sleep(80);
      typeInto(input, term);
      await sleep(120);
      pressEnter(input);
      let rows = await waitForLookupRows(scope, 3500, prevSig);
      let hit = pickBestProviderRow(rows, wantFull, wantCore);
      if (!hit && !rows.length) {
        // Enter did nothing: press the popup's Search button once instead.
        const sb = findButtonByText([input.ownerDocument], 'search');
        if (sb) {
          const sig2 = lookupRowsIn(scope).map(rowName).join('|');
          realClick(sb);
          rows = await waitForLookupRows(scope, 4000, sig2);
          hit = pickBestProviderRow(rows, wantFull, wantCore);
        }
      }
      log('Lookup search "' + term + '": ' + rows.length + ' row(s)' + (rows.length ? ' - ' + rows.slice(0, 6).map(rowName).join(' | ') : ''));
      if (hit) return hit;
    }
    return null;
  }

  // 1) Click the provider's name cell like a user (this closes the popup by itself).
  // 2) Still open: tick the row's own select box and press OK.
  // 3) Still open: double-click the name cell.
  async function acceptLookupRow(row, input) {
    // the first cell with VISIBLE text and no tick box (the command-button cell has none)
    const cell = Array.from(row.children).find((td) => visText(td).trim() && !td.querySelector('input[type="checkbox"]')) || row;
    log('Clicking the provider row (cell "' + visText(cell).replace(/\s+/g, ' ').trim().slice(0, 40) + '")');
    realClick(cell);
    if (await waitLookupClosed(input, 3500)) return true;

    const box = Array.from(row.querySelectorAll('input[type="checkbox"], [id*="DXSelBtn"], [class*="CheckBox"]')).find(isVisible);
    log('Popup still open - ' + (box ? 'ticking the row box, then OK.' : 'no row box found, pressing OK.'));
    if (box) { realClick(box); await sleep(500); }
    const ok = findButtonByText(lookupDocs(input), 'ok');
    if (ok) realClick(ok); else log('No OK button found in the popup.');
    if (await waitLookupClosed(input, 3500)) return true;

    log('Popup still open - double-clicking the row.');
    try { cell.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true, view: cell.ownerDocument.defaultView })); } catch (e) { /* ignore */ }
    return waitLookupClosed(input, 3500);
  }

  // The group form's "Service Provider" on the Ticket Details tab: its Find
  // button (title "Find") and read-only text box. The control name is
  // ...xaf_dviTicketServiceProvider_Edit_find_Edit (note "Ticket" in it).
  function findTicketProviderParts() {
    for (const doc of getAllDocuments()) {
      const btn = Array.from(doc.querySelectorAll('td[title="Find"]')).find((el) => /dviticketserviceprovider_edit_find_edit_b0$/i.test(el.id || '') && isVisible(el));
      const input = Array.from(doc.querySelectorAll('input[type="text"]')).find((el) => /dviticketserviceprovider_edit_find_edit_i$/i.test(el.id || ''));
      if (btn && input) return { btn, input };
    }
    return null;
  }

  const providerMatches = (shown, want) => {
    const n = normKey(shown), w = normKey(want), c = normKey(providerCoreTerm(want));
    return !!n && (n === w || (c.length >= 4 && n === c) || (w.length >= 5 && n.includes(w)) || (c.length >= 5 && n.includes(c)) || (n.length >= 5 && w.includes(n)));
  };

  // Sets the Service Provider of the OPEN group form (Ticket Details tab) to the
  // name `provider`. `label` only names the group in the log (its PNR, or "open
  // group"). Does not save. A provider that is already right is left alone; a name
  // with no clear match is logged and the group left unchanged; a provider that
  // came out different from the one wanted STOPS the run before anything is saved.
  async function setTicketServiceProvider(provider, label, stats) {
    await ensureTicketDetailsTab();

    let parts = findTicketProviderParts();
    if (!parts) { log('Service Provider: the field was not found on the Ticket Details tab - left as is'); stats.failed++; return; }
    const cur = (parts.input.value || '').trim();
    if (normKey(cur) === normKey(provider)) {
      log('Service Provider (' + label + '): already "' + cur + '" - nothing to change');
      stats.same++;
      return;
    }

    const before = new Set(visibleTextInputs());
    try { const c = getControlForInput(parts.input); if (c) c.cpLockButtonClick = false; } catch (e) { /* ignore */ }
    log('Service Provider (' + label + '): "' + cur + '" -> "' + provider + '" - opening the Find popup');
    parts.btn.click();

    const lookupInput = await waitForNewLookupInput(before, 15000);
    if (!lookupInput) {
      log('Service Provider: the Find popup did not show a search box. Text boxes now visible:', visibleTextInputs().map((el) => (el.id || '?') + '=' + JSON.stringify((el.value || '').slice(0, 20))).join(' ; '));
      stats.failed++;
      return;
    }
    await sleep(500);

    const hit = await chooseProviderInLookup(lookupInput, provider);
    if (!hit || !hit.row) {
      log('Service Provider (' + label + '): ' + (hit && hit.ambiguous ? 'several providers match equally (' + hit.ambiguous.join(' | ') + ')' : 'no matching provider found for "' + provider + '"') + ' - left as is');
      await cancelLookup(lookupInput);
      stats.failed++;
      return;
    }
    log('Service Provider (' + label + '): choosing "' + rowName(hit.row) + '"' + (hit.viaOnly ? ' (the only result of the search)' : ''));

    if (!(await acceptLookupRow(hit.row, lookupInput))) {
      log('Service Provider (' + label + '): the popup would not close - cancelled, left as is');
      await cancelLookup(lookupInput);
      stats.failed++;
      return;
    }

    // The field is filled by a callback after the popup closes: wait for it.
    let shown = '';
    const t0 = Date.now();
    while (Date.now() - t0 < 8000) {
      parts = findTicketProviderParts();
      shown = parts ? (parts.input.value || '').trim() : '';
      if (shown && shown.toLowerCase() !== 'n/a' && shown !== cur) break;
      await sleep(250);
    }
    if (!shown || shown.toLowerCase() === 'n/a' || shown === cur) {
      log('Service Provider (' + label + '): the field still shows "' + shown + '" after OK - nothing was picked');
      stats.failed++;
      return;
    }
    if (!hit.viaOnly && !providerMatches(shown, provider)) {
      throw new Error('Service Provider came out as "' + shown + '" but "' + provider + '" was wanted - nothing saved for this group.');
    }
    log('Service Provider (' + label + '): now "' + shown + '"');
    stats.changed++;
  }

  const providerSummary = (stats) => log('=== Service Provider done. Changed:', stats.changed, '| already right:', stats.same, '| problems:', stats.failed, '===');

  // ---------------- One-time: Booking End Date = departure date from the Group Title ----------------

  // The title "9P LHE-JED-LHE (31-Dec - 19-Jan)" holds the departure date
  // (the FIRST date, 31 Dec) and the return date. The Booking End Date must be
  // the departure date. The title has no year: it is the next occurrence of
  // that day from today (a date already past this year = next year).
  const TITLE_DATES_RE = /(\d{1,2})\s*-?\s*([A-Za-z]{3})\s*-\s*(\d{1,2})\s*-?\s*([A-Za-z]{3})/;

  function parseDepartureDateFromTitle(text, today = new Date()) {
    const m = String(text || '').match(TITLE_DATES_RE);
    if (!m) return null;
    const mi = MONTH_ABBR[m[2].toUpperCase()];
    if (mi == null) return null;
    const t0 = new Date(today.getFullYear(), today.getMonth(), today.getDate());
    let y = t0.getFullYear();
    if (new Date(y, mi, Number(m[1])) < t0) y++;
    return new Date(y, mi, Number(m[1]));
  }

  function fmtMDY(d) {
    return (d.getMonth() + 1) + '/' + d.getDate() + '/' + d.getFullYear();
  }

  function fmtDMY(d) {
    const p2 = (n) => String(n).padStart(2, '0');
    return p2(d.getDate()) + '/' + p2(d.getMonth() + 1) + '/' + d.getFullYear();
  }

  // The visible text box that sits to the RIGHT of a label (same line),
  // found by position, so it does not matter how the form lays its rows out.
  function findInputRightOfLabel(labelRe) {
    for (const doc of getAllDocuments()) {
      const labels = Array.from(doc.querySelectorAll('td, span, label, div'))
        .filter((el) => el.children.length === 0 && labelRe.test(el.textContent) && isVisible(el));
      const inputs = Array.from(doc.querySelectorAll('input[type="text"], input:not([type])')).filter(isVisible);
      for (const lab of labels) {
        const lr = lab.getBoundingClientRect();
        let best = null, bestGap = Infinity;
        for (const inp of inputs) {
          const ir = inp.getBoundingClientRect();
          const overlap = Math.min(ir.bottom, lr.bottom) - Math.max(ir.top, lr.top);
          const gap = ir.left - lr.right;
          if (overlap > lr.height * 0.5 && gap >= -2 && gap < bestGap) { best = inp; bestGap = gap; }
        }
        if (best) return best;
      }
    }
    return null;
  }

  // The Group Title as shown on the open form (the text box / text area whose value holds the date range).
  function readOpenGroupTitle() {
    for (const doc of getAllDocuments()) {
      const el = Array.from(doc.querySelectorAll('input[type="text"], input:not([type]), textarea'))
        .find((x) => isVisible(x) && TITLE_DATES_RE.test(x.value || ''));
      if (el) return el.value;
    }
    return null;
  }

  const sameDay = (a, b) => !!a && !!b && a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate();

  // The Ticket Date box on the Ticket Details tab (control name ...xaf_dviTicketDate_Edit).
  function findTicketDateInput() {
    for (const doc of getAllDocuments()) {
      const el = Array.from(doc.querySelectorAll('input[type="text"]')).find((x) => /dviticketdate_edit_i$/i.test(x.id || '') && isVisible(x));
      if (el) return el;
    }
    return null;
  }

  // ONE function for every DevExpress date box: sets it to `target` through its
  // own client API (a date box can show d/m/y or m/d/y, the API does not care;
  // `textFor` only builds the text for the log and for the no-API fallback).
  // Already that day = left alone. A value that does not take THROWS (the run
  // stops before anything is saved).
  async function setDateField(input, target, label, textFor, stats) {
    const ctrl = getControlForInput(input);
    const hasApi = !!(ctrl && typeof ctrl.GetDate === 'function' && typeof ctrl.SetDate === 'function');
    const before = hasApi ? ctrl.GetDate() : null;
    if (hasApi ? sameDay(before, target) : input.value.trim() === textFor(target)) {
      log(label + ': already', textFor(target), '- nothing to change');
      stats.same++;
      return;
    }
    if (hasApi) {
      ctrl.SetDate(target);
      if (typeof ctrl.RaiseValueChangedEvent === 'function') ctrl.RaiseValueChangedEvent();
    } else {
      setNativeValue(input, textFor(target));
      input.dispatchEvent(new Event('input', { bubbles: true }));
      input.dispatchEvent(new Event('change', { bubbles: true }));
    }
    await sleep(400);
    const ok = hasApi ? sameDay(ctrl.GetDate(), target) : input.value.trim() === textFor(target);
    if (!ok) throw new Error(label + ' did not take (wanted ' + textFor(target) + ', field shows "' + input.value + '") - nothing saved for this group.');
    log(label + ':', before ? textFor(before) : '?', '->', textFor(target));
    stats.changed++;
  }

  // The OPEN group form: Booking Start Date (= today), Booking End Date and Ticket Date (Ticket Details tab) both
  // become the DEPARTURE date (first date of the Group Title). Does not save (the
  // group loop does). A problem that only concerns this group (no date in the
  // title, a field not found) is logged and that field left as is.
  async function fixBookingEndDateInView(stats) {
    const title = readOpenGroupTitle();
    const target = parseDepartureDateFromTitle(title);
    if (!target) { log('Booking End Date / Ticket Date: no date range found in the Group Title (' + title + ') - left as is'); stats.failed++; return; }
    log('Group title "' + title + '" -> departure date', fmtDMY(target));

    // Booking Start Date = TODAY. Set through the date box own API (setDateField), never
    // by text: typed as m/d into a d/m box, 3 Dec became 12 March.
    const startInput = findInputRightOfLabel(/^\s*booking\s*start\s*date\s*:?\s*\*?\s*$/i);
    if (!startInput) { log('Booking Start Date: field not found on this form - left as is'); stats.failed++; }
    else {
      const now = new Date();
      await setDateField(startInput, new Date(now.getFullYear(), now.getMonth(), now.getDate()), 'Booking Start Date', fmtDMY, stats);
    }

    const endInput = findInputRightOfLabel(/^\s*booking\s*end\s*date\s*:?\s*\*?\s*$/i);
    if (!endInput) { log('Booking End Date: field not found on this form - left as is'); stats.failed++; }
    else await setDateField(endInput, target, 'Booking End Date', fmtDMY, stats);

    try { await ensureTicketDetailsTab(); } catch (e) { log('Ticket Date: the Ticket Details tab did not open - left as is'); stats.failed++; return; }
    const ticketInput = findTicketDateInput();
    if (!ticketInput) { log('Ticket Date: field not found on the Ticket Details tab - left as is'); stats.failed++; return; }
    await setDateField(ticketInput, target, 'Ticket Date', fmtMDY, stats);
  }

  // ---- Baggage (Flight Detail tab): the label sits ABOVE its box there ----

  const DEP_BAGGAGE_RE = /^\s*departure\s*baggage\s*:?\s*$/i;
  const ARR_BAGGAGE_RE = /^\s*arrival\s*baggage\s*:?\s*$/i;

  // Like findInputRightOfLabel, for forms that put the label ABOVE its box: the
  // visible text box whose top edge is just under the label and whose left edge lines up with it.
  function findInputBelowLabel(labelRe) {
    for (const doc of getAllDocuments()) {
      const labels = Array.from(doc.querySelectorAll('td, span, label, div'))
        .filter((el) => el.children.length === 0 && labelRe.test(el.textContent) && isVisible(el));
      const inputs = Array.from(doc.querySelectorAll('input[type="text"], input:not([type])')).filter(isVisible);
      for (const lab of labels) {
        const lr = lab.getBoundingClientRect();
        let best = null, bestGap = Infinity;
        for (const inp of inputs) {
          const ir = inp.getBoundingClientRect();
          const gap = ir.top - lr.bottom;
          if (gap >= -4 && gap < 40 && Math.abs(ir.left - lr.left) < 30 && gap < bestGap) { best = inp; bestGap = gap; }
        }
        if (best) return best;
      }
    }
    return null;
  }

  // Switches the open group form to its "Flight Detail" tab when it is not showing.
  async function ensureFlightDetailTab() {
    if (findInputBelowLabel(DEP_BAGGAGE_RE)) return;
    clickTabByText('Flight Detail');
    const t0 = Date.now();
    while (Date.now() - t0 < 10000) {
      if (findInputBelowLabel(DEP_BAGGAGE_RE)) { await sleep(300); return; }
      await sleep(150);
    }
    throw new Error('the Flight Detail tab did not open');
  }

  // A plain text box: same text (ignoring case / spaces / punctuation) = left alone;
  // a value that does not take THROWS (the run stops before anything is saved).
  async function setTextField(input, text, label, stats) {
    const ctrl = getControlForInput(input);
    const read = () => {
      if (ctrl && typeof ctrl.GetValue === 'function') { const v = ctrl.GetValue(); return v == null ? '' : String(v); }
      return input.value;
    };
    const before = read();
    if (normKey(before) === normKey(text)) {
      log(label + ': already "' + before + '" - nothing to change');
      stats.same++;
      return;
    }
    if (ctrl && typeof ctrl.SetValue === 'function') {
      ctrl.SetValue(text);
      if (typeof ctrl.RaiseValueChangedEvent === 'function') ctrl.RaiseValueChangedEvent();
    } else {
      setNativeValue(input, text);
      input.dispatchEvent(new Event('input', { bubbles: true }));
      input.dispatchEvent(new Event('change', { bubbles: true }));
    }
    await sleep(300);
    if (normKey(read()) !== normKey(text)) throw new Error(label + ' did not take (wanted "' + text + '", field shows "' + read() + '") - nothing saved for this group.');
    log(label + ': "' + before + '" -> "' + text + '"');
    stats.changed++;
  }

  // "20/30 KG", "20 30", "20 KG 30 KG": EXACTLY two numbers - the first is the Departure
  // baggage, the second the Return (Arrival) one - written into the boxes as "<n> KG".
  // Anything else (one number, three numbers, no number) = null: that group is left alone.
  function parseBaggage(text) {
    const nums = String(text || '').match(/\d+(?:\.\d+)?/g);
    if (!nums || nums.length !== 2) return null;
    return { dep: nums[0] + ' KG', arr: nums[1] + ' KG' };
  }

  // The OPEN group form, Flight Detail tab: Departure Baggage and Arrival (return)
  // Baggage from `text` ("20/30 KG"). `label` only names the group in the log. Does not save.
  async function fixBaggageInView(text, label, stats) {
    const bag = parseBaggage(text);
    if (!bag) { log('Baggage (' + label + '): "' + text + '" is not exactly two numbers like 20/30 KG - left as is'); stats.failed++; return; }
    try { await ensureFlightDetailTab(); } catch (e) { log('Baggage (' + label + '): the Flight Detail tab did not open - left as is'); stats.failed++; return; }
    for (const [re, value, name] of [[DEP_BAGGAGE_RE, bag.dep, 'Departure Baggage'], [ARR_BAGGAGE_RE, bag.arr, 'Arrival Baggage']]) {
      const input = findInputBelowLabel(re);
      if (!input) { log(name + ' (' + label + '): field not found on the Flight Detail tab - left as is'); stats.failed++; continue; }
      await setTextField(input, value, name, stats);
    }
  }

  // One visit of a group form in the Dates / Baggage mode. Every part is optional: the dates
  // (Booking End Date + Ticket Date = departure date, when ticked) and the baggage
  // (`baggageText` for THIS group, e.g. "20/30 KG", or null to skip it). Does not save.
  async function datesAndBaggageInView(doDates, baggageText, label, stats) {
    if (doDates) await fixBookingEndDateInView(stats);
    if (baggageText) await fixBaggageInView(baggageText, label, stats);
  }

  // All groups: with baggage rows (PNR or group number -> "20/30 KG") the keys of those rows
  // decide WHICH groups are opened and in WHAT order (the PNR filter box is not used); with the
  // dates only, the groups come from the PNR filter box / every visible group. Sold-out
  // groups are included.
  async function runAllGroupsDatesBaggage(doDates, baggageRows = null, durationFilter = null, sectorDateList = null) {
    const map = baggageRows && baggageRows.length ? buildProviderMap(baggageRows) : null; // key -> "20/30 KG"
    const parts = [];
    if (doDates) parts.push('Booking Start Date = today + Booking End Date + Ticket Date = departure date');
    if (map) parts.push('Baggage by PNR (' + map.size + ' key(s))');
    log('=== DATES / BAGGAGE: ' + parts.join(' + ') + ', all groups ===');
    const stats = { changed: 0, same: 0, failed: 0 };
    await forEachVisibleGroup((ctx) => datesAndBaggageInView(doDates, map && ctx ? map.get(ctx.pnr) : null, ctx && ctx.pnr, stats), {
      durationFilter,
      sectorDateList: map ? Array.from(map.keys()).join('\n') : sectorDateList,
      includeFull: true,
    });
    log('=== Dates / Baggage done. Fields changed:', stats.changed, '| already right:', stats.same, '| problems:', stats.failed, '===');
  }

  // Current view: the open group form; `baggageText` is just the value (no PNR: the group is already open).
  async function runCurrentDatesBaggage(doDates, baggageText) {
    const stats = { changed: 0, same: 0, failed: 0 };
    await datesAndBaggageInView(doDates, baggageText || null, 'open group', stats);
    log('=== Dates / Baggage done. Fields changed:', stats.changed, '| already right:', stats.same, '| problems:', stats.failed, '===');
  }

  // ---------------- Hotkey popup UI (unified: pick mode inside the popup) ----------------

  const LAST_MODE_KEY = 'nebrasLastEditMode';

  function ensureStyles() {
    if (document.getElementById('bpa-styles')) return;
    const style = document.createElement('style');
    style.id = 'bpa-styles';
    style.textContent = `
      #bpa-overlay { position: fixed; inset: 0; background: rgba(0,0,0,0.55); z-index: 999998;
        display: flex; align-items: center; justify-content: center; font-family: 'Segoe UI', Arial, sans-serif; }
      #bpa-box { background: #1e1e1e; color: #eee; border: 1px solid #444; border-radius: 8px;
        padding: 20px 24px; width: 440px; box-shadow: 0 8px 24px rgba(0,0,0,.5); z-index: 999999; }
      #bpa-box h3 { margin: 0 0 12px; font-size: 16px; }
      #bpa-box p { margin: 0 0 12px; font-size: 12px; color: #aaa; line-height: 1.4; }
      #bpa-box label { display: block; font-size: 12px; color: #ccc; margin-bottom: 4px; }
      #bpa-modes { display: flex; gap: 6px; margin-bottom: 12px; }
      .bpa-mode-btn { flex: 1; padding: 8px 4px; border-radius: 4px; border: 1px solid #555;
        background: #2a2a2a; color: #ccc; cursor: pointer; font-size: 12px; }
      .bpa-mode-btn:hover { background: #333; }
      .bpa-mode-btn.active { background: #2f5f9e; border-color: #2f5f9e; color: #fff; }
      .bpa-panel { display: none; }
      .bpa-panel.active { display: block; }
      .bpa-field-input { width: 100%; box-sizing: border-box; padding: 8px; font-size: 14px; border-radius: 4px;
        border: 1px solid #555; background: #2a2a2a; color: #fff; margin-bottom: 12px; }
      #bpa-exact-textarea, #bpa-provider-textarea, #bpa-baggage-textarea { width: 100%; box-sizing: border-box; padding: 8px; font-size: 13px; border-radius: 4px;
        border: 1px solid #555; background: #2a2a2a; color: #fff; margin-bottom: 12px; font-family: monospace;
        resize: vertical; }
      .bpa-checkbox-row { display: flex; gap: 16px; margin-bottom: 12px; }
      .bpa-checkbox-row label { display: flex; align-items: center; gap: 6px; margin: 0; font-size: 13px; color: #ddd; }
      .bpa-checkbox-row input[type="checkbox"] { width: 15px; height: 15px; }
      #bpa-row { display: flex; justify-content: flex-end; gap: 8px; margin-top: 4px; }
      #bpa-row button { padding: 6px 16px; border-radius: 4px; border: none; cursor: pointer; font-size: 13px; }
      #bpa-apply { background: #3a8f3a; color: #fff; }
      #bpa-apply:hover { background: #45a845; }
      #bpa-cancel { background: #555; color: #fff; }
      #bpa-cancel:hover { background: #666; }
      #bpa-fix-order { background: #2f5f9e; color: #fff; }
      #bpa-fix-order:hover { background: #3a6fb5; }
    `;
    document.head.appendChild(style);
  }

  function closePopup() {
    const el = document.getElementById('bpa-overlay');
    if (el) el.remove();
  }

  const MODE_INFO = {
    rooms: {
      label: 'Room Prices',
      current: 'Adjusts whichever field group(s) you check below, in every package visible in the current view.',
      allGroups: 'Opens every group, adjusts the checked field group(s) on every package inside it, Save and Close, next group.',
      common: 'Fields at 0 are left untouched. Positive adds, negative subtracts. Uses the same amount for both groups if both are checked.',
    },
    ticket: {
      label: 'Ticket Costs',
      current: 'In the currently open group: adjusts Basic Fare and Customer Receivable and/or sets the Service Provider (type just the provider name, no PNR needed). Every box is optional - fill any one or more. Does not save automatically.',
      allGroups: 'Opens every group, adjusts Basic Fare and Customer Receivable together, Save and Close, next group. Every box is optional. If you paste provider rows (PNR or group number + name), only the groups of those PNRs are opened, in the order pasted, and each also gets its Service Provider (sold-out groups included; the PNR box above is then not used).',
      common: 'Tick "Exact fare" to SET the fares to exactly the amounts you type (Basic Fare and Customer Receivable both); unticked, the amounts are added / subtracted (fields already at 0 are left untouched). Leave a fare box empty or 0 to skip that fare type; leave the provider box empty to skip providers. A provider that cannot be matched clearly is skipped and logged, never guessed.',
    },
    active: {
      label: 'Activate / Deactivate',
      current: 'Ticks or unticks the "Active" box of the currently open group form. Does not save automatically.',
      allGroups: 'Opens every group (sold-out ones included), ticks or unticks Active, Save and Close, next group.',
      common: 'A group already in the wanted state is left alone. Tick "Also fix Display Order" to do both in one visit (then groups already in the wanted state are still opened, to fix their order).',
    },
    dates: {
      label: 'Dates / Baggage',
      current: 'In the currently open group: tick Dates to set Booking Start Date to today and Booking End Date and Ticket Date to the departure date of the Group Title, and/or type the baggage as two numbers (e.g. 20/30 KG = Departure 20 KG, Return 30 KG; no PNR needed). Does not save automatically.',
      allGroups: 'Opens every group (sold-out ones included), fixes the ticked dates and/or the baggage, Save and Close, next group. With baggage rows (PNR or group number, then e.g. 20/30 KG) only the groups of those keys are opened, in the order pasted (the PNR box above is then not used).',
      common: 'Both parts are optional. Baggage needs exactly two numbers per row (first = Departure, second = Return); the box gets "<number> KG". A row without two numbers is logged and its group left alone. A value that is already right is not changed.',
    },
    exact: {
      label: 'Exact Prices',
      current: 'Choose a CSV file (packages matched by their UP code), or paste room price rows (one per package, same order as on screen) and/or set a flat Child/Infant value applied to every package.',
      allGroups: 'With a CSV file: opens the groups listed in it (sold-out ones included), sets each package by its UP code, Save and Close, next group. Without a file: the pasted rows are applied to every group - only use them if every group has the same packages in the same order.',
      common: 'CSV: Sharing goes into Sharing and Quint Room; a 0 leaves that box as it is. Pasted table: leave it blank to skip room prices; a blank Child/Infant box is skipped.',
    },
  };

  function showUnifiedPopup(scope) {
    if (document.getElementById('bpa-overlay')) return; // already open
    ensureStyles();

    const isAllGroups = scope === 'allGroups';
    const scopeLabel = isAllGroups ? 'All Groups' : 'Current View';
    let mode = localStorage.getItem(LAST_MODE_KEY) || 'rooms';
    if (!MODE_INFO[mode]) mode = 'rooms';

    const overlay = document.createElement('div');
    overlay.id = 'bpa-overlay';
    overlay.innerHTML = `
      <div id="bpa-box">
        <h3>Bulk Edit — ${scopeLabel}</h3>
        <div id="bpa-modes">
          <button class="bpa-mode-btn" data-mode="rooms" type="button">Room Prices</button>
          <button class="bpa-mode-btn" data-mode="ticket" type="button">Ticket Costs</button>
          <button class="bpa-mode-btn" data-mode="exact" type="button">Exact Prices</button>
          <button class="bpa-mode-btn" data-mode="active" type="button">Active</button>
          <button class="bpa-mode-btn" data-mode="dates" type="button">Dates / Baggage</button>
        </div>
        <div id="bpa-duration-section" style="display:none;">
          <label>Filter groups by trip duration, parsed from the Group Title (optional)</label>
          <div style="display:flex; gap:8px; margin-bottom:12px;">
            <select id="bpa-duration-op" style="flex:1; padding:8px; border-radius:4px; border:1px solid #555;
              background:#2a2a2a; color:#fff; font-size:13px;">
              <option value="">No filter</option>
              <option value="gt">Greater than (days)</option>
              <option value="lt">Less than (days)</option>
            </select>
            <input id="bpa-duration-days" type="number" step="1" placeholder="days"
              style="flex:1; box-sizing:border-box; padding:8px; font-size:14px; border-radius:4px;
              border:1px solid #555; background:#2a2a2a; color:#fff;" />
          </div>
        </div>
        <div id="bpa-sectordate-section" style="display:none;">
          <label>Only edit groups with these PNRs or group numbers (optional — paste them in any format, e.g. 4SQ3D4 or UG-101065; blank = all groups)</label>
          <textarea id="bpa-sectordate-textarea" rows="4" spellcheck="false" style="width:100%;box-sizing:border-box;
            padding:8px;font-size:13px;border-radius:4px;border:1px solid #555;background:#2a2a2a;color:#fff;
            margin-bottom:12px;font-family:monospace;resize:vertical;"></textarea>
        </div>
        <p id="bpa-desc"></p>

        <div id="bpa-panel-rooms" class="bpa-panel">
          <label>Amount to add/subtract</label>
          <input class="bpa-field-input" id="bpa-rooms-amount" type="number" step="500" />
          <div class="bpa-checkbox-row" id="bpa-rooms-checks">
            <label><input type="checkbox" id="bpa-rooms-check-room" /> Room Prices</label>
            <label><input type="checkbox" id="bpa-rooms-check-childinfant" /> Child/Infant</label>
          </div>
        </div>

        <div id="bpa-panel-ticket" class="bpa-panel">
          <div class="bpa-checkbox-row">
            <label><input type="checkbox" id="bpa-ticket-exact" /> Exact fare: set these amounts as the new fare (unticked = add / subtract)</label>
          </div>
          <label id="bpa-ticket-adult-l">Adult Basic Fare — add/subtract</label>
          <input class="bpa-field-input" id="bpa-ticket-adult" type="number" step="500" />
          <label id="bpa-ticket-child-l">Child Basic Fare — add/subtract</label>
          <input class="bpa-field-input" id="bpa-ticket-child" type="number" step="500" />
          <label id="bpa-ticket-infant-l">Infant Basic Fare — add/subtract</label>
          <input class="bpa-field-input" id="bpa-ticket-infant" type="number" step="500" />
          <label id="bpa-provider-label">Service Provider — optional</label>
          <textarea id="bpa-provider-textarea" rows="6" spellcheck="false"></textarea>
        </div>

        <div id="bpa-panel-exact" class="bpa-panel">
          <label>Prices from a CSV file — optional (UG, UP, Market Sharing, Market Quad, Market Triple, Market Double)</label>
          <input type="file" id="bpa-csv-file" accept=".csv,.txt" style="margin-bottom:6px;color:#ddd;" />
          <div id="bpa-csv-info" style="font-size:12px;color:#aaa;margin-bottom:12px;white-space:pre-wrap;"></div>
          <div id="bpa-exact-manual">
          <label>Paste room price rows (optional)</label>
          <textarea id="bpa-exact-textarea" rows="8" spellcheck="false"></textarea>
          <label>Child Without Bed — exact (optional)</label>
          <input class="bpa-field-input" id="bpa-exact-child" type="number" step="500" />
          <label>Infant Price — exact (optional)</label>
          <input class="bpa-field-input" id="bpa-exact-infant" type="number" step="500" />
          </div>
        </div>

        <div id="bpa-panel-active" class="bpa-panel">
          <div class="bpa-checkbox-row">
            <label><input type="radio" name="bpa-active" id="bpa-active-on" /> Activate</label>
            <label><input type="radio" name="bpa-active" id="bpa-active-off" /> Deactivate</label>
          </div>
          <div class="bpa-checkbox-row">
            <label><input type="checkbox" id="bpa-active-fixorder" /> Also fix Display Order in each group (same visit, before Save and Close)</label>
          </div>
        </div>

        <div id="bpa-panel-dates" class="bpa-panel">
          <div class="bpa-checkbox-row">
            <label><input type="checkbox" id="bpa-dates-fix" /> Dates: Booking Start Date = today; Booking End Date + Ticket Date = the departure date of the Group Title</label>
          </div>
          <label id="bpa-baggage-label">Baggage — optional</label>
          <textarea id="bpa-baggage-textarea" rows="6" spellcheck="false"></textarea>
        </div>

        <div id="bpa-row">
          <button id="bpa-cancel" type="button">Cancel</button>
          <button id="bpa-fix-order" type="button">Fix Display Order</button>
          <button id="bpa-apply" type="button">Apply</button>
        </div>
      </div>
    `;
    document.body.appendChild(overlay);

    // Pre-fill from whatever was last saved for each mode.
    overlay.querySelector('#bpa-rooms-amount').value = Number(localStorage.getItem(ROOM_STORAGE_KEY)) || '';
    overlay.querySelector('#bpa-rooms-check-room').checked = localStorage.getItem(ROOM_CHECK_ROOM_KEY) !== 'false';
    overlay.querySelector('#bpa-rooms-check-childinfant').checked = localStorage.getItem(ROOM_CHECK_CHILDINFANT_KEY) === 'true';
    overlay.querySelector('#bpa-ticket-adult').value = Number(localStorage.getItem(TICKET_STORAGE.adult)) || '';
    overlay.querySelector('#bpa-ticket-child').value = Number(localStorage.getItem(TICKET_STORAGE.child)) || '';
    overlay.querySelector('#bpa-ticket-infant').value = Number(localStorage.getItem(TICKET_STORAGE.infant)) || '';
    overlay.querySelector('#bpa-ticket-exact').checked = loadTicketExact();
    overlay.querySelector('#bpa-exact-textarea').value = localStorage.getItem(EXACT_PRICE_STORAGE_KEY) || '';
    overlay.querySelector('#bpa-exact-child').value = localStorage.getItem(EXACT_CHILD_STORAGE_KEY) || '';
    overlay.querySelector('#bpa-exact-infant').value = localStorage.getItem(EXACT_INFANT_STORAGE_KEY) || '';
    const activeOff = localStorage.getItem(ACTIVE_VALUE_KEY) === 'off';
    overlay.querySelector('#bpa-active-on').checked = !activeOff;
    overlay.querySelector('#bpa-active-off').checked = activeOff;
    overlay.querySelector('#bpa-active-fixorder').checked = localStorage.getItem(ACTIVE_FIXORDER_KEY) === 'true';
    // Current View: just the provider NAME (the open group gets it). All Groups: rows of PNR + name.
    // Separate saved text for each, so a pasted list is never mistaken for a name.
    const providerKey = PROVIDER_STORAGE_KEY + (isAllGroups ? '' : 'Name');
    overlay.querySelector('#bpa-provider-textarea').value = localStorage.getItem(providerKey) || '';
    overlay.querySelector('#bpa-provider-label').textContent = isAllGroups
      ? 'Service Provider by PNR — optional (one row per line: PNR or group number such as UG-101065, then the provider name)'
      : 'Service Provider — optional (just the provider name; the open group gets it, no PNR needed)';
    // Dates / Baggage: Current View takes just the value ("20/30 KG"), All Groups rows of key + value.
    const baggageKey = BAGGAGE_STORAGE_KEY + (isAllGroups ? '' : 'Value');
    overlay.querySelector('#bpa-baggage-textarea').value = localStorage.getItem(baggageKey) || '';
    overlay.querySelector('#bpa-dates-fix').checked = localStorage.getItem(DATES_FIX_KEY) === 'true';
    overlay.querySelector('#bpa-baggage-label').textContent = isAllGroups
      ? 'Baggage by PNR — optional (one row per line: PNR or group number, then Departure/Return, e.g. 4SQ3D4  20/30 KG)'
      : 'Baggage — optional (just the value, e.g. 20/30 KG = Departure 20 KG, Return 30 KG; the open group gets it)';

    const modeButtons = Array.from(overlay.querySelectorAll('.bpa-mode-btn'));
    const panels = {
      rooms: overlay.querySelector('#bpa-panel-rooms'),
      ticket: overlay.querySelector('#bpa-panel-ticket'),
      exact: overlay.querySelector('#bpa-panel-exact'),
      active: overlay.querySelector('#bpa-panel-active'),
      dates: overlay.querySelector('#bpa-panel-dates'),
    };
    const descEl = overlay.querySelector('#bpa-desc');

    // Duration filter: only meaningful when scoped to the group list itself.
    if (isAllGroups) {
      overlay.querySelector('#bpa-duration-section').style.display = 'block';
      overlay.querySelector('#bpa-duration-op').value = localStorage.getItem(DURATION_OP_KEY) || '';
      overlay.querySelector('#bpa-duration-days').value = localStorage.getItem(DURATION_DAYS_KEY) || '';

      overlay.querySelector('#bpa-sectordate-section').style.display = 'block';
      overlay.querySelector('#bpa-sectordate-textarea').value = localStorage.getItem(SECTORDATE_STORAGE_KEY) || '';
    }
    const durationFilter = () => {
      if (!isAllGroups) return null;
      const op = overlay.querySelector('#bpa-duration-op').value;
      const days = Number(overlay.querySelector('#bpa-duration-days').value);
      localStorage.setItem(DURATION_OP_KEY, op);
      localStorage.setItem(DURATION_DAYS_KEY, overlay.querySelector('#bpa-duration-days').value);
      if (!op || !days) return null;
      return { comparator: op, days };
    };
    const sectorDateFilter = () => {
      if (!isAllGroups) return null;
      const raw = overlay.querySelector('#bpa-sectordate-textarea').value;
      localStorage.setItem(SECTORDATE_STORAGE_KEY, raw);
      return raw.trim() ? raw.toUpperCase() : null; // pasted text, matched as whole words
    };

    function focusFirstField() {
      const panel = panels[mode];
      const first = panel.querySelector('input:checked, input, textarea');
      if (first) { first.focus(); if (first.select) first.select(); }
    }

    let csvData = null, csvName = ''; // the CSV chosen in Exact Prices (parsed), if any

    // Ticket Costs with provider rows: THEIR PNRs decide the groups, so the PNR filter box is not used.
    function syncPnrBox() {
      if (!isAllGroups) return;
      const sec = overlay.querySelector('#bpa-sectordate-section');
      const rowsBox = mode === 'ticket' ? '#bpa-provider-textarea' : mode === 'dates' ? '#bpa-baggage-textarea' : null;
      const csvDecides = mode === 'exact' && !!csvData; // the file also replaces the duration filter
      const used = !csvDecides && !(rowsBox && overlay.querySelector(rowsBox).value.trim());
      sec.style.opacity = used ? '1' : '0.4';
      sec.title = used ? '' : csvDecides ? 'Not used: the CSV file decides the groups.' : 'Not used: the PNRs of the rows below decide the groups.';
      overlay.querySelector('#bpa-duration-section').style.opacity = csvDecides ? '0.4' : '1';
    }
    overlay.querySelector('#bpa-provider-textarea').addEventListener('input', syncPnrBox);
    overlay.querySelector('#bpa-baggage-textarea').addEventListener('input', syncPnrBox);
    overlay.querySelector('#bpa-csv-file').addEventListener('change', async (e) => {
      const file = e.target.files && e.target.files[0];
      const info = overlay.querySelector('#bpa-csv-info');
      csvData = null;
      csvName = '';
      info.textContent = '';
      if (file) {
        csvData = parsePriceCsv(await file.text());
        csvName = file.name;
        const errs = csvData.errors;
        info.textContent = errs.length
          ? 'Cannot use this file:\n' + errs.slice(0, 8).join('\n') + (errs.length > 8 ? '\n… and ' + (errs.length - 8) + ' more' : '')
          : csvData.groups.size + ' group(s), ' + csvData.packages + ' package(s) read. ' + csvData.zeros + ' price(s) are 0 and will be left as they are. The table and the Child / Infant boxes below are not used.';
        info.style.color = errs.length ? '#e57373' : '#8fd18f';
      }
      overlay.querySelector('#bpa-exact-manual').style.opacity = csvData ? '0.4' : '1';
      syncPnrBox();
    });

    // The three fare boxes say what they mean: exact fare, or add / subtract.
    function syncTicketLabels() {
      const word = overlay.querySelector('#bpa-ticket-exact').checked ? 'exact fare' : 'add/subtract';
      overlay.querySelector('#bpa-ticket-adult-l').textContent = 'Adult Basic Fare — ' + word;
      overlay.querySelector('#bpa-ticket-child-l').textContent = 'Child Basic Fare — ' + word;
      overlay.querySelector('#bpa-ticket-infant-l').textContent = 'Infant Basic Fare — ' + word;
    }
    overlay.querySelector('#bpa-ticket-exact').addEventListener('change', syncTicketLabels);
    syncTicketLabels();

    function selectMode(m) {
      mode = m;
      localStorage.setItem(LAST_MODE_KEY, m);
      modeButtons.forEach((b) => b.classList.toggle('active', b.dataset.mode === m));
      Object.keys(panels).forEach((k) => panels[k].classList.toggle('active', k === m));
      syncPnrBox();
      const info = MODE_INFO[m];
      descEl.textContent = (isAllGroups ? info.allGroups : info.current) + ' ' + info.common;
      focusFirstField();
    }

    modeButtons.forEach((b) => b.addEventListener('click', () => selectMode(b.dataset.mode)));
    selectMode(mode);

    const flashError = (el) => { el.style.borderColor = '#c0392b'; };

    const apply = () => {
      if (mode === 'rooms') {
        const amountEl = overlay.querySelector('#bpa-rooms-amount');
        const amount = Number(amountEl.value) || 0;
        const includeRooms = overlay.querySelector('#bpa-rooms-check-room').checked;
        const includeChildInfant = overlay.querySelector('#bpa-rooms-check-childinfant').checked;

        if (!includeRooms && !includeChildInfant) {
          overlay.querySelector('#bpa-rooms-checks').style.outline = '1px solid #c0392b';
          return;
        }
        if (!amount) { flashError(amountEl); return; }

        localStorage.setItem(ROOM_STORAGE_KEY, String(amount));
        localStorage.setItem(ROOM_CHECK_ROOM_KEY, String(includeRooms));
        localStorage.setItem(ROOM_CHECK_CHILDINFANT_KEY, String(includeChildInfant));
        ROOM_ADJUSTMENT = amount;
        closePopup();
        if (isAllGroups) runWithLogDownload('room-prices-all-groups', () => runAllGroupsRoomPrices(includeRooms, includeChildInfant, durationFilter(), sectorDateFilter()));
        else runWithLogDownload('room-prices-current', () => adjustPackagesInView(includeRooms, includeChildInfant));
      } else if (mode === 'ticket') {
        const adult = Number(overlay.querySelector('#bpa-ticket-adult').value) || 0;
        const child = Number(overlay.querySelector('#bpa-ticket-child').value) || 0;
        const infant = Number(overlay.querySelector('#bpa-ticket-infant').value) || 0;
        const provEl = overlay.querySelector('#bpa-provider-textarea');
        // All Groups: rows of PNR + name. Current View: the first line is the name.
        const providerRows = isAllGroups ? parseProviderRows(provEl.value) : [];
        const providerName = isAllGroups ? '' : provEl.value.trim().split(/\r?\n/)[0].trim();
        if (!adult && !child && !infant && !providerRows.length && !providerName) {
          ['#bpa-ticket-adult', '#bpa-ticket-child', '#bpa-ticket-infant', '#bpa-provider-textarea'].forEach(
            (sel) => flashError(overlay.querySelector(sel))
          );
          return;
        }
        localStorage.setItem(TICKET_STORAGE.adult, String(adult));
        localStorage.setItem(TICKET_STORAGE.child, String(child));
        localStorage.setItem(TICKET_STORAGE.infant, String(infant));
        localStorage.setItem(TICKET_EXACT_KEY, String(overlay.querySelector('#bpa-ticket-exact').checked));
        localStorage.setItem(providerKey, provEl.value);
        closePopup();
        if (isAllGroups) runWithLogDownload('ticket-costs-all-groups', () => runAllGroupsTicketCosts(durationFilter(), sectorDateFilter(), providerRows));
        else runWithLogDownload('ticket-costs-current', () => runCurrentTicket(providerName));
      } else if (mode === 'active') {
        const wantActive = !overlay.querySelector('#bpa-active-off').checked;
        localStorage.setItem(ACTIVE_VALUE_KEY, wantActive ? 'on' : 'off');
        const alsoFixOrder = overlay.querySelector('#bpa-active-fixorder').checked;
        localStorage.setItem(ACTIVE_FIXORDER_KEY, String(alsoFixOrder));
        const what = wantActive ? 'ACTIVATE' : 'DEACTIVATE';
        if (!confirm(what + (alsoFixOrder ? ' + FIX DISPLAY ORDER' : '') + ' ' + (isAllGroups ? 'every visible group' : 'the open group') + '?')) return;
        closePopup();
        if (isAllGroups) runWithLogDownload('active-all-groups', () => runAllGroupsActive(wantActive, durationFilter(), sectorDateFilter(), alsoFixOrder));
        else runWithLogDownload('active-current', () => setActiveAndMaybeOrder(wantActive, alsoFixOrder));
      } else if (mode === 'dates') {
        const doDates = overlay.querySelector('#bpa-dates-fix').checked;
        const bagEl = overlay.querySelector('#bpa-baggage-textarea');
        // All Groups: rows of key + baggage. Current View: the first line is the value.
        const baggageRows = isAllGroups ? parseProviderRows(bagEl.value) : [];
        const baggageText = isAllGroups ? '' : bagEl.value.trim().split(/\r?\n/)[0].trim();
        if (!doDates && !baggageRows.length && !baggageText) {
          flashError(bagEl);
          overlay.querySelector('#bpa-dates-fix').parentElement.style.outline = '1px solid #c0392b';
          return;
        }
        localStorage.setItem(DATES_FIX_KEY, String(doDates));
        localStorage.setItem(baggageKey, bagEl.value);
        closePopup();
        if (isAllGroups) runWithLogDownload('dates-baggage-all-groups', () => runAllGroupsDatesBaggage(doDates, baggageRows, durationFilter(), sectorDateFilter()));
        else runWithLogDownload('dates-baggage-current', () => runCurrentDatesBaggage(doDates, baggageText));
      } else if (mode === 'exact') {
        if (csvData) { // a CSV file was chosen: it alone decides groups, packages and prices
          if (csvData.errors.length) { flashError(overlay.querySelector('#bpa-csv-file')); return; }
          const csv = csvData, name = csvName;
          const what = isAllGroups
            ? csv.packages + ' package(s) in ' + csv.groups.size + ' group(s)'
            : 'the packages of the OPEN group that are in the file';
          if (!confirm('Write the prices of "' + name + '" to ' + what + '?')) return;
          closePopup();
          if (isAllGroups) runWithLogDownload('csv-prices-all-groups', () => runAllGroupsCsvPrices(csv, name));
          else runWithLogDownload('csv-prices-current', () => runCurrentCsvPrices(csv, name));
          return;
        }
        const textareaEl = overlay.querySelector('#bpa-exact-textarea');
        const childEl = overlay.querySelector('#bpa-exact-child');
        const infantEl = overlay.querySelector('#bpa-exact-infant');

        const raw = textareaEl.value;
        const rows = raw.trim() ? parsePriceTable(raw) : [];
        const childValue = childEl.value.trim() === '' ? null : Number(childEl.value);
        const infantValue = infantEl.value.trim() === '' ? null : Number(infantEl.value);

        if (!rows.length && childValue == null && infantValue == null) {
          flashError(textareaEl); flashError(childEl); flashError(infantEl);
          return;
        }

        localStorage.setItem(EXACT_PRICE_STORAGE_KEY, raw);
        localStorage.setItem(EXACT_CHILD_STORAGE_KEY, childEl.value);
        localStorage.setItem(EXACT_INFANT_STORAGE_KEY, infantEl.value);
        closePopup();
        if (isAllGroups) runWithLogDownload('exact-prices-all-groups', () => runAllGroupsExactPrices(rows, childValue, infantValue, durationFilter(), sectorDateFilter()));
        else runWithLogDownload('exact-prices-current', () => applyExactPricesInView(rows, childValue, infantValue));
      }
    };

    overlay.querySelector('#bpa-apply').addEventListener('click', apply);
    overlay.querySelector('#bpa-cancel').addEventListener('click', closePopup);
    overlay.querySelector('#bpa-fix-order').addEventListener('click', () => {
      closePopup();
      if (isAllGroups) runWithLogDownload('fix-display-order-all-groups', () => runAllGroupsFixDisplayOrder(durationFilter(), sectorDateFilter()));
      else runWithLogDownload('fix-display-order-current', () => fixDisplayOrderInView());
    });

    // Ctrl+Enter = Apply from ANYWHERE in the popup (any box, any mode); Enter in a
    // single-line number box = Apply; Esc = close.
    overlay.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') { e.preventDefault(); closePopup(); }
      else if (e.key === 'Enter' && (e.ctrlKey || e.target.matches('input.bpa-field-input'))) { e.preventDefault(); apply(); }
    });
    overlay.addEventListener('mousedown', (e) => { if (e.target === overlay) closePopup(); });
  }

  // The page's own address says where we are:
  //   ...#ViewID=UmrGroup_ListView&...    -> the group list      -> all groups
  //   ...#ViewID=UmrGroup_DetailView&...  -> inside one group    -> that group only
  function detectScope() {
    let h = location.hash || '';
    try { h = decodeURIComponent(h); } catch (e) { /* keep as is */ }
    const m = h.match(/ViewID=([^&]+)/i);
    const view = m ? m[1] : '';
    if (/UmrGroup_ListView/i.test(view)) return 'allGroups';
    if (/UmrGroup_DetailView/i.test(view)) return 'current';
    return null;
  }

  function toast(msg) {
    const old = document.getElementById('bpa-toast');
    if (old) old.remove();
    const el = document.createElement('div');
    el.id = 'bpa-toast';
    el.textContent = msg;
    el.style.cssText = 'position:fixed;left:50%;top:24px;transform:translateX(-50%);z-index:999999;background:#1e1e1e;color:#eee;border:1px solid #c0392b;border-radius:6px;padding:10px 16px;font:13px "Segoe UI",Arial,sans-serif;box-shadow:0 4px 16px rgba(0,0,0,.5)';
    document.body.appendChild(el);
    setTimeout(() => el.remove(), 4000);
  }

  document.addEventListener('keydown', (e) => {
    if (!e.altKey || !e.shiftKey) return;
    const key = (e.key || '').toLowerCase();
    if (e.code === 'KeyG' || key === 'g') {
      e.preventDefault();
      const scope = detectScope();
      if (scope) showUnifiedPopup(scope);
      else toast('Open the Umr Group list (edits all groups) or open one group (edits only that group), then press Alt+Shift+G.');
    }
  });

  // Console fallbacks.
  window.runBulkPriceAdjust = adjustPackagesInView;
  window.runBulkPriceAdjustAllGroups = runAllGroupsRoomPrices;
  window.runTicketCostAdjust = adjustTicketCostsInView;
  window.runTicketCostAdjustAllGroups = runAllGroupsTicketCosts;
  window.applyExactPricesFromText = (text, childValue, infantValue) =>
    applyExactPricesInView(text && text.trim() ? parsePriceTable(text) : [], childValue ?? null, infantValue ?? null);
  window.applyExactPricesFromTextAllGroups = (text, childValue, infantValue) =>
    runAllGroupsExactPrices(text && text.trim() ? parsePriceTable(text) : [], childValue ?? null, infantValue ?? null);
  window.setGroupActive = setActiveInView;
  window.setGroupActiveAllGroups = runAllGroupsActive;
  window.fixDisplayOrder = fixDisplayOrderInView;
  window.fixDisplayOrderAllGroups = runAllGroupsFixDisplayOrder;
  window.fixDatesBaggageAllGroups = runAllGroupsDatesBaggage;

  log('Ready (v21.2). Dates mode now also sets Booking Start Date = TODAY (through the date box own API, so day and month can never swap). A group run now WAITS for the group list to come back after each save (it could end early and miss groups). Exact Prices can read a CSV file (UG, UP, Market Sharing / Quad / Triple / Double). Package work (room prices, exact prices, display order) now opens the Packages tab by itself, like the provider / baggage modes open theirs. The one-time dates / baggage fixes are now the Dates / Baggage mode of the Alt+Shift+G popup (Alt+Shift+B is gone); baggage per PNR: 4SQ3D4 <tab> 20/30 KG. A PNR can be ANY length now (matched against the real PNR column, no length limit). The PNR box and the provider rows also accept GROUP NUMBERS (UG-101065, 101065). Ticket Costs: tick Exact fare to SET the fares instead of adding/subtracting. Ticket Costs can also set the Service Provider by PNR; Ctrl+Enter applies from anywhere in the popup. Alt+Shift+B = one-time fix of Booking End Date AND Ticket Date (both = departure date from the Group Title) for every visible group. Alt+Shift+G = bulk edit - on the Umr Group list it edits all groups, inside a group only that group (skips 0-seat groups; optional day-duration filter parsed from the Group Title, and optional PNR filter: paste PNRs in any format, groups are opened in the order you pasted them). Exact Prices and Fix Display Order both skip packages that already match. Every run auto-downloads a full log .txt when it finishes.');
})();