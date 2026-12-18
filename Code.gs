// Room Booking — Google Apps Script
// Deploy as: Web app / Execute as: Me / Who has access: Anyone

const SHEET_NAME = 'Data';
const TM = 'https://rest.textmagic.com/api/v2';

const LINK_FORMS = {
    individual: { id: '263006795316358', prefix: 'I' },
    couple:     { id: '263016015485351', prefix: 'C' },
    household:  { id: '263016348192355', prefix: 'H' }
};

function getSheet() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) sheet = ss.getSheetByName('Sheet1');
    if (!sheet) {
        sheet = ss.insertSheet(SHEET_NAME);
        sheet.getRange('A1').setValue(JSON.stringify({
            bookings: [], people: ['Rosswell', 'Donna', 'Helen']
        }));
    }
    return sheet;
}

// ── Chunked record storage ────────────────────────────────────────────────
const CHUNK_SIZE = 45000;   // safely under the 50,000-char cell limit
const MAX_CHUNK_ROWS = 300; // upper bound on chunks ever cleared/written

function readRecord() {
    const sheet = getSheet();
    const values = sheet.getRange(1, 1, MAX_CHUNK_ROWS, 1).getValues();
    var combined = '';
    for (var i = 0; i < values.length; i++) {
        const cell = values[i][0];
        if (cell === '' || cell === null || cell === undefined) break;
        combined += String(cell);
    }
    if (!combined) {
        throw new Error('readRecord: sheet returned no data — refusing to continue so nothing gets overwritten');
    }
    try { return JSON.parse(combined); }
    catch (e) {
        throw new Error('readRecord: stored data could not be parsed (' + combined.length + ' chars) — refusing to continue so nothing gets overwritten');
    }
}

function writeRecord(record) {
    const sheet = getSheet();
    const json = JSON.stringify(record);
    const chunks = [];
    for (var i = 0; i < json.length; i += CHUNK_SIZE) {
        chunks.push(json.slice(i, i + CHUNK_SIZE));
    }
    if (!chunks.length) chunks.push('{}');
    if (chunks.length > MAX_CHUNK_ROWS) {
        throw new Error('Record too large: needs ' + chunks.length + ' chunks, max is ' + MAX_CHUNK_ROWS);
    }

    // Find how many rows currently hold data, so we only need to touch that many
    // rows (or the new chunk count, whichever is larger) instead of always writing
    // all MAX_CHUNK_ROWS. Keeps normal writes small and fast.
    const existing = sheet.getRange(1, 1, MAX_CHUNK_ROWS, 1).getValues();
    var previousUsedRows = 0;
    for (var p = 0; p < existing.length; p++) {
        const cell = existing[p][0];
        if (cell === '' || cell === null || cell === undefined) break;
        previousUsedRows++;
    }
    const rowsToWrite = Math.max(chunks.length, previousUsedRows);

    // Single atomic write covering just the rows that need to change: real data in
    // the rows we need, blank strings in any old leftover rows beyond that. This
    // replaces any leftover chunks from a previous, larger write in the SAME call as
    // writing the new data — so there is no separate "clear" step and therefore no
    // gap where a concurrent read can see an empty sheet. Sheets applies one
    // setValues() range write as a single operation, so a read always sees either
    // the complete old data or the complete new data, never a partial/cleared state.
    const out = [];
    for (var r = 0; r < rowsToWrite; r++) {
        out.push([r < chunks.length ? chunks[r] : '']);
    }
    sheet.getRange(1, 1, rowsToWrite, 1).setValues(out);
}

function corsOutput(data) {
    const output = ContentService.createTextOutput(JSON.stringify(data));
    output.setMimeType(ContentService.MimeType.JSON);
    return output;
}

function ok(data) { return corsOutput(Object.assign({ ok: true }, data)); }
function fail(msg) { return corsOutput({ ok: false, error: msg }); }

// ── Trim helpers ─────────────────────────────────────────────────────────
function trimRecord(record) {
   // Old bookings are no longer dropped here. archiveOldBookings() (Archive.gs)
    // moves them to the archive spreadsheet each month, so nothing is lost.
    if (record.smsLog) record.smsLog = record.smsLog.slice(0, 20);
    return record;
}

// ── MONTHLY INVOICE FEATURE — top-level functions ──────────────────────────
// Hourly rate per practitioner (£ per hour of room time) — invoices charge
// hours × rate, see buildInvoiceHtml_. Edit these to your real rates.
const INVOICE_RATES = {
    'Rosswell': 12,
    'Donna': 12,
    'Helen': 12
};
function getAllBookings_() {
    const record = readRecord();
    return record.bookings || [];
}

function getBookingsForInvoice(practitioner, year, month, client, category) {
    const allBookings = getAllBookings_();
    return allBookings.filter(function (b) {
        const d = new Date(b.date);
        const matchesPractitioner = b.who === practitioner;
        const matchesDate = d.getFullYear() === Number(year) && (d.getMonth() + 1) === Number(month);
        const matchesClient = !client || client === 'All' || b.note === client;
        const matchesCategory = !category || category === 'All' || b.category === category;
        return matchesPractitioner && matchesDate && matchesClient && matchesCategory;
    }).sort(function (a, b) { return new Date(a.date) - new Date(b.date); });
}

function handleInvoiceMetaRequest(e) {
    const practitioner = e.parameter.practitioner;
    const allBookings = getAllBookings_();
    const filtered = practitioner ? allBookings.filter(function (b) { return b.who === practitioner; }) : allBookings;
    const clients = Array.from(new Set(filtered.map(function (b) { return b.note; }).filter(Boolean))).sort();
    const categories = Array.from(new Set(filtered.map(function (b) { return b.category; }).filter(Boolean))).sort();
    return ContentService.createTextOutput(JSON.stringify({ clients: clients, categories: categories }))
        .setMimeType(ContentService.MimeType.JSON);
}

function handleInvoiceRequest(e) {
    const practitioner = e.parameter.practitioner;
    const year = e.parameter.year;
    const month = e.parameter.month;
    const client = e.parameter.client;
    const category = e.parameter.category;
    const rate = INVOICE_RATES[practitioner] || 0;

    const bookings = getBookingsForInvoice(practitioner, year, month, client, category);
    const html = buildInvoiceHtml_(practitioner, year, month, bookings, rate, client, category);

    let filename = practitioner + '-invoice-' + year + '-' + String(month).padStart(2, '0');
    if (client && client !== 'All') filename += '-' + client.replace(/[^a-z0-9]+/gi, '');
    if (category && category !== 'All') filename += '-' + category.replace(/[^a-z0-9]+/gi, '');
    filename += '.pdf';

    const pdfBlob = htmlToPdfBlob_(html, filename);

    const folder = getOrCreateInvoiceFolder_();
    const savedFile = folder.createFile(pdfBlob);

    MailApp.sendEmail({
        to: INVOICE_RECIPIENT,
        subject: 'Invoice: ' + filename,
        body: 'Attached is the invoice for ' + practitioner + ' (' + year + '-' + month + ').',
        attachments: [pdfBlob]
    });

    return ok({
        message: 'Invoice created and emailed',
        fileUrl: savedFile.getUrl(),
        filename: filename
    });
}

// ── END MONTHLY INVOICE FEATURE top-level functions ────────────────────────

function calcDurationHours_(start, end) {
    var s = start.split(':'), e = end.split(':');
    var startMins = parseInt(s[0]) * 60 + parseInt(s[1]);
    var endMins = parseInt(e[0]) * 60 + parseInt(e[1]);
    return (endMins - startMins) / 60;
}

function buildInvoiceHtml_(practitioner, year, month, bookings, rate, client, category) {
    const monthName = Utilities.formatDate(new Date(year, month - 1, 1), Session.getScriptTimeZone(), 'MMMM yyyy');
    const filterBits = [];
    if (client && client !== 'All') filterBits.push('Client: ' + client);
    if (category && category !== 'All') filterBits.push('Category: ' + category);
    const filterLine = filterBits.length ? '<div style="color:#666;">' + filterBits.join(' &middot; ') + '</div>' : '';

    var runningTotal = 0;
    const rows = bookings.map(function (b) {
        const dateStr = Utilities.formatDate(new Date(b.date), Session.getScriptTimeZone(), 'dd MMM yyyy');
        const hours = calcDurationHours_(b.start, b.end);
        const cost = hours * rate;
        runningTotal += cost;
        return '<tr>' +
            '<td style="padding:6px 10px;border-bottom:1px solid #eee;">' + dateStr + '</td>' +
            '<td style="padding:6px 10px;border-bottom:1px solid #eee;">' + (b.note || '') + '</td>' +
            '<td style="padding:6px 10px;border-bottom:1px solid #eee;">' + (b.category || '') + '</td>' +
            '<td style="padding:6px 10px;border-bottom:1px solid #eee;text-align:right;">' + b.start + '\u2013' + b.end + ' (' + hours.toFixed(2) + 'h)</td>' +
            '<td style="padding:6px 10px;border-bottom:1px solid #eee;text-align:right;">£' + cost.toFixed(2) + '</td>' +
            '</tr>';
    }).join('');

    return '<html><body style="font-family:Arial,sans-serif;color:#222;padding:24px;">' +
        '<h2 style="margin-bottom:0;">Invoice — ' + practitioner + '</h2>' +
        '<div style="color:#666;">' + monthName + '</div>' +
        filterLine +
        '<div style="margin-bottom:20px;"></div>' +
        '<table style="border-collapse:collapse;width:100%;">' +
        '<thead><tr>' +
        '<th style="text-align:left;padding:6px 10px;border-bottom:2px solid #333;">Date</th>' +
        '<th style="text-align:left;padding:6px 10px;border-bottom:2px solid #333;">Client</th>' +
        '<th style="text-align:left;padding:6px 10px;border-bottom:2px solid #333;">Category</th>' +
        '<th style="text-align:right;padding:6px 10px;border-bottom:2px solid #333;">Time</th>' +
        '<th style="text-align:right;padding:6px 10px;border-bottom:2px solid #333;">Cost</th>' +
        '</tr></thead><tbody>' + rows + '</tbody>' +
        '<tfoot><tr>' +
        '<td colspan="4" style="padding:10px 10px 0;text-align:right;font-weight:bold;border-top:2px solid #333;">Total (' + bookings.length + ' sessions):</td>' +
        '<td style="padding:10px 10px 0;text-align:right;font-weight:bold;border-top:2px solid #333;">£' + runningTotal.toFixed(2) + '</td>' +
        '</tr></tfoot>' +
        '</table>' +
        '<div style="margin-top:32px;padding-top:16px;border-top:1px solid #ccc;font-size:13px;color:#444;">' +
        '<div style="font-weight:bold;margin:0;">Payment details</div>' +
        '<div style="margin:0;">Account Name: GADSDEN R &amp; D</div>' +
        '<div style="margin:0;">Account Number: 40791181</div>' +
        '<div style="margin:0;">Sort Code: 52-41-07</div>' +
        '</div>' +
        '</body></html>';
}

function htmlToPdfBlob_(html, filename) {
    const htmlBlob = Utilities.newBlob(html, 'text/html', filename + '.html');
    const tempFile = Drive.Files.create(
        { name: filename, mimeType: MimeType.GOOGLE_DOCS },
        htmlBlob
    );
    const pdfBlob = DriveApp.getFileById(tempFile.id)
        .getAs('application/pdf')
        .setName(filename);
    DriveApp.getFileById(tempFile.id).setTrashed(true);
    return pdfBlob;
}

// Returns a cached Zettle access token, only calling Zettle's token
// endpoint when the cached one is missing or expired. Zettle tokens
// last ~2 hours; we cache for 100 minutes to stay safely inside that.
function getZettleAccessTokenCached() {
  var cache = CacheService.getScriptCache();
  var token = cache.get('zettle_access_token');
  if (token) return token;
  token = getZettleAccessToken();
  cache.put('zettle_access_token', token, 6000); // 6000s = 100 min
  return token;
}

// ── Households (couples / families) ─────────────────────────────────────
// The intake Worker stores each adult's householdRef (e.g. C-2026-010) in
// their TextMagic contact's Company field. Everyone sharing a ref is one
// household; confirmations and reminders go to each of them.
// Returns [{ id, name, firstName, phone, email }].
var _householdCache_ = {};
function findHouseholdContacts_(ref, tmUser, tmKey) {
    const want = String(ref || '').trim().toLowerCase();
    if (!want || !tmUser || !tmKey) return [];
    const cacheKey = tmUser + '|' + want;
    if (_householdCache_[cacheKey]) return _householdCache_[cacheKey];

    const headers = { 'X-TM-Username': tmUser, 'X-TM-Key': tmKey };
    const matches = function (c) { return String(c.companyName || '').trim().toLowerCase() === want; };
    var found = [];

    // 1. Quick search (TextMagic's search may or may not cover Company)
    try {
        const r = UrlFetchApp.fetch(TM + '/contacts/search?limit=50&page=1&query=' + encodeURIComponent(ref), {
            method: 'GET', headers: headers, muteHttpExceptions: true
        });
        if (r.getResponseCode() === 200) found = (JSON.parse(r.getContentText()).resources || []).filter(matches);
    } catch (err) { Logger.log('Household search error: ' + err.message); }

    // 2. Page through all contacts and match Company exactly. TextMagic's search
    //    can miss a newly added contact (e.g. the second partner whose intake form
    //    arrived late), so do this whenever fewer than two members were found —
    //    not only when the search found nobody. Duplicates are removed below.
        if (found.length < 2 && /^[a-z]-\d{4}-\d{3}$/i.test(String(ref).trim())) {
        for (var page = 1; page <= 30; page++) {
            try {
                const r2 = UrlFetchApp.fetch(TM + '/contacts?limit=100&page=' + page, {
                    method: 'GET', headers: headers, muteHttpExceptions: true
                });
                if (r2.getResponseCode() !== 200) break;
                const d = JSON.parse(r2.getContentText());
                found = found.concat((d.resources || []).filter(matches));
                if (!d.pageCount || page >= d.pageCount) break;
            } catch (err) { Logger.log('Household list error: ' + err.message); break; }
        }
    }

    const seen = {};
    const people = found
        .filter(function (c) { return c.phone || c.email; })
        .filter(function (c) { if (seen[c.id]) return false; seen[c.id] = true; return true; })
        .map(function (c) {
            const first = (c.firstName || '').trim();
            return {
                id: c.id,
                name: (first + ' ' + (c.lastName || '').trim()).trim(),
                firstName: first || 'there',
                phone: c.phone || '',
                email: c.email || ''
            };
        });
    _householdCache_[cacheKey] = people;
    return people;
}

// Finds the household ref for a client by name (their contact's Company).
// For "Terry & Sam" style names, the first name in the pair is used.
function findHouseholdRefForName_(name, tmUser, tmKey) {
    const first = String(name || '').split('&')[0].trim();
    if (!first) return '';
    const r = UrlFetchApp.fetch(TM + '/contacts/search?limit=10&page=1&query=' + encodeURIComponent(first), {
        method: 'GET', headers: { 'X-TM-Username': tmUser, 'X-TM-Key': tmKey }, muteHttpExceptions: true
    });
    if (r.getResponseCode() !== 200) return '';
    const c = (JSON.parse(r.getContentText()).resources || []).find(function (x) {
        return nameMatches(x, first) && String(x.companyName || '').trim();
    });
    return c ? String(c.companyName).trim() : '';
}

// ── Main GET handler ─────────────────────────────────────────────────────
function doGet(e) {
    try {
        return doGetInner(e);
    } catch (outerErr) {
        try {
            PropertiesService.getScriptProperties().setProperty(
                'lastFatalError',
                new Date().toISOString() + ' | ' + outerErr.message + ' | ' + (outerErr.stack || '')
            );
        } catch (logErr) { }
        return fail('FATAL: ' + outerErr.message);
    }
}

// ── Config ──────────────────────────────────────────────
const INVOICE_FOLDER_NAME = 'Room Booking Invoices';
const INVOICE_RECIPIENT = 'rosswell.gadsden@tuta.io';

/**
 * action=invoiceMeta — cheap preview, no PDF/Drive/email work.
 * Params: year, month (1-12)
 */

/**
 * action=invoice — generates PDFs, saves to Drive, emails combined to INVOICE_RECIPIENT.
 * Params: year, month (1-12)
 */

function getOrCreateInvoiceFolder_() {
    const folders = DriveApp.getFoldersByName(INVOICE_FOLDER_NAME);
    return folders.hasNext() ? folders.next() : DriveApp.createFolder(INVOICE_FOLDER_NAME);
}

function doGetInner(e) {
    if (!e || !e.parameter) return ok({ status: 'alive' });
    const action = (e.parameter.action || 'load');

    if (action === 'lastError') {
        const msg = PropertiesService.getScriptProperties().getProperty('lastFatalError') || 'No fatal error recorded';
        return ok({ lastFatalError: msg });
    }

    if (action === 'load') {
        try {
            var record = readRecord();
            if (!record.bookings) record.bookings = [];
            if (!record.people) record.people = [];
            return ok({ record: record });
        } catch (err) { return fail(err.message); }
    }

    if (action === 'addBooking') {
        try {
            const lock = LockService.getScriptLock();
            lock.waitLock(10000);
            try {
                var record = readRecord();
                if (!record.bookings) record.bookings = [];
                const newBooking = JSON.parse(decodeURIComponent(e.parameter.booking || '{}'));
                const clash = record.bookings.find(function (b) {
                    return b.date === newBooking.date &&
                        !(newBooking.end <= b.start || newBooking.start >= b.end);
                });
                if (clash) return fail('Clash with ' + clash.who + ' (' + clash.start + '-' + clash.end + ')');
                record.bookings.push(newBooking);
                record = trimRecord(record);
                writeRecord(record);
                return ok({ count: record.bookings.length, record: { bookings: record.bookings } });
            } finally {
                lock.releaseLock();
            }
        } catch (err) { return fail(err.message); }
    }

    if (action === 'deleteBooking') {
        try {
            const lock = LockService.getScriptLock();
            lock.waitLock(10000);
            try {
                var record = readRecord();
                if (!record.bookings) record.bookings = [];
                const delId = parseInt(e.parameter.id || '0');
                const before = (record.bookings || []).length;
                record.bookings = (record.bookings || []).filter(function (b) { return b.id !== delId; });
                writeRecord(record);
                return ok({ count: record.bookings.length, deleted: before - record.bookings.length });
            } finally {
                lock.releaseLock();
            }
        } catch (err) { return fail(err.message); }
    }

    if (action === 'updateBooking') {
        try {
            const lock = LockService.getScriptLock();
            lock.waitLock(10000);
            try {
                var record = readRecord();
                if (!record.bookings) record.bookings = [];
                const updated = JSON.parse(decodeURIComponent(e.parameter.booking || '{}'));
                const clash = (record.bookings || []).find(function (b) {
                    return b.id !== updated.id && b.date === updated.date &&
                        !(updated.end <= b.start || updated.start >= b.end);
                });
                if (clash) return fail('Clash with ' + clash.who + ' (' + clash.start + '-' + clash.end + ')');
                record.bookings = (record.bookings || []).map(function (b) {
                    return b.id === updated.id ? updated : b;
                });
                writeRecord(record);
                return ok({ count: record.bookings.length });
            } finally {
                lock.releaseLock();
            }
        } catch (err) { return fail(err.message); }
    }

    if (action === 'saveSettings') {
        try {
            const lock = LockService.getScriptLock();
            lock.waitLock(10000);
            try {
                var record = readRecord();
                const settings = JSON.parse(decodeURIComponent(e.parameter.data || '{}'));
                if (settings.people) record.people = settings.people;
                if (settings.rate != null) record.rate = settings.rate;
                if (settings.smsLog) record.smsLog = settings.smsLog;
                if (settings.waitingList) record.waitingList = settings.waitingList;
                if (settings.appPin) record.appPin = settings.appPin;
                if (settings.zoomBookings) {
                    const existing = record.zoomBookings || [];
                    const existingById = {};
                    existing.forEach(function (b) { existingById[String(b.id)] = b; });
                    settings.zoomBookings.forEach(function (b) {
                        // Payment/receipt fields are only ever set by the server
                        // (checkZettlePayments, markZoomPaid, sendReceipt etc). A
                        // stale copy from the browser must never reset them —
                        // otherwise a paid booking could flip back to 'awaiting'
                        // and get matched, confirmed and receipted a second time.
                        var prev = existingById[String(b.id)];
                        if (prev) {
                            SERVER_OWNED_ZOOM_FIELDS.forEach(function (f) {
                                if (prev[f] !== undefined && prev[f] !== null && prev[f] !== '') b[f] = prev[f];
                            });
                        }
                        existingById[String(b.id)] = b;
                    });
                    record.zoomBookings = Object.values(existingById);
                }
                record = trimRecord(record);
                writeRecord(record);
                return ok({});
            } finally {
                lock.releaseLock();
            }
        } catch (err) { return fail(err.message); }
    }

    if (action === 'save') {
        try {
            const lock = LockService.getScriptLock();
            lock.waitLock(10000);
            try {
                const body = JSON.parse(decodeURIComponent(e.parameter.data || '{}'));
                const current = readRecord();
                const currentCount = (current.bookings || []).length;
                const incomingCount = (body.bookings || []).length;
                if (currentCount > 10 && incomingCount < currentCount * 0.5) {
                    Logger.log('save BLOCKED: would drop bookings from ' + currentCount + ' to ' + incomingCount);
                    return fail('Save blocked: would reduce bookings from ' + currentCount + ' to ' + incomingCount);
                }
                // Keep anything the caller did not send (above all zoomBookings,
                // which the room-booking fallback never includes). Without this,
                // a full save replaced the whole sheet and wiped every Zoom booking.
                writeRecord(Object.assign({}, current, body));
                return ok({});
            } finally {
                lock.releaseLock();
            }
        } catch (err) { return fail(err.message); }
    }

    if (action === 'tmMe') {
        try {
            const r = tmGet(e, '/user');
            const d = JSON.parse(r.getContentText());
            const code = r.getResponseCode();
            return code === 200
                ? ok({ firstName: d.firstName, lastName: d.lastName, balance: d.balance })
                : fail('HTTP ' + code + ': ' + JSON.stringify(d));
        } catch (err) { return fail(err.message); }
    }

    if (action === 'tmContacts') {
        try {
            const search = e.parameter.search || '';
            const limit = e.parameter.limit || 50;
            var path = '/contacts/search?limit=' + limit + '&page=1';
            if (search) path += '&query=' + encodeURIComponent(search);
            const r = tmGet(e, path);
            const d = JSON.parse(r.getContentText());
            return r.getResponseCode() === 200
                ? ok({ resources: d.resources || [] })
                : fail(d.message || 'Could not fetch contacts');
        } catch (err) { return fail(err.message); }
    }

    if (action === 'smsOff') {
        try {
            const op = e.parameter.op || 'list';
            if (op === 'list') return ok({ list: smsOffEntries_() });
            const lock = LockService.getScriptLock();
            lock.waitLock(10000);
            try {
                const props = PropertiesService.getScriptProperties();
                var list = [];
                try { list = JSON.parse(props.getProperty('SMS_OFF_LIST') || '[]'); } catch (x) { list = []; }
                const phone = (e.parameter.phone || '').trim();
                const key = smsDigits_(phone);
                if (!key) return fail('Missing phone number');
                if (op === 'add') {
                    if (!list.some(function (o) { return smsDigits_(o.phone) === key; }))
                        list.push({ name: (e.parameter.name || '').trim(), phone: phone,
                                    addedAt: new Date().toISOString(), addedBy: e.parameter.who || '' });
                } else if (op === 'remove') {
                    list = list.filter(function (o) { return smsDigits_(o.phone) !== key; });
                    // also clear it from the editor-entered SMS_OFF, if it's there
                    const legacy = (props.getProperty('SMS_OFF') || '').split(',')
                        .map(function (x) { return x.trim(); })
                        .filter(function (x) { return x && smsDigits_(x) !== key; });
                    props.setProperty('SMS_OFF', legacy.join(', '));
                } else return fail('Unknown op');
                props.setProperty('SMS_OFF_LIST', JSON.stringify(list));
                _smsOffCache = null;
                return ok({ list: smsOffEntries_() });
            } finally { lock.releaseLock(); }
        } catch (err) { return fail(err.message); }
    }

    if (action === 'tmSend') {
        try {
            const text = e.parameter.text || '';
            const rawPhones = e.parameter.phones || '';
            if (!text || !rawPhones) return fail('Missing text or phone');
            const phones = rawPhones.split(',').map(function (x) { return x.trim(); }).filter(smsAllowed_).join(',');
            if (!phones) return fail('Texts are switched off for this client - SMS not sent');
            const r = tmPost(e, '/messages', { text: text, phones: phones });
            const d = JSON.parse(r.getContentText());
            const code = r.getResponseCode();
            Logger.log('tmSend HTTP ' + code + ': ' + r.getContentText().slice(0, 200));
            return code === 201
                ? ok({ id: d.id })
                : fail('HTTP ' + code + ': ' + (d.message || d.error || JSON.stringify(d)));
        } catch (err) { return fail(err.message); }
    }

    if (action === 'tmContactEmail') {
        try {
            const search = e.parameter.search || '';
            const limit = e.parameter.limit || 5;
            var path = '/contacts/search?limit=' + limit + '&page=1';
            if (search) path += '&query=' + encodeURIComponent(search);
            const r = tmGet(e, path);
            const d = JSON.parse(r.getContentText());
            if (r.getResponseCode() !== 200) return fail(d.message || 'Failed');
            const contacts = (d.resources || [])
                .filter(function (c) { return nameMatches(c, search); })
                .map(function (c) {
                    return {
                        name: ((c.firstName || '') + ' ' + (c.lastName || '')).trim(),
                        phone: c.phone || '',
                        email: c.email || ''
                    };
                });
            return ok({ contacts: contacts });
        } catch (err) { return fail(err.message); }
    }

    if (action === 'tmIncrementAppts') {
        try {
            const contactId = e.parameter.contactId || '';
            if (!contactId) return fail('No contactId');
            const r = tmGet(e, '/contacts/' + contactId);
            if (r.getResponseCode() !== 200) return fail('Contact not found');
            const contact = JSON.parse(r.getContentText());
            const fields = contact.customFields || [];
            const apptField = fields.find(function (f) { return f.name === 'Appointments'; });
            const current = apptField ? parseInt(apptField.value || '0') : 0;
            const newCount = current + 1;
            if (apptField) {
                var apptPayload = {};
                apptPayload['customFieldValues[' + apptField.userCustomFieldId + ']'] = String(newCount);
                tmPost(e, '/contacts/' + contactId, apptPayload);
            }
            return ok({ appointments: newCount });
        } catch (err) { return fail(err.message); }
    }

    // Adjusts the TextMagic "Appointments" count by delta (-1 when a counted
    // session is marked Did Not Attend, +1 when that DNA is removed).
    // Separate from tmIncrementAppts so an older index.html can never send
    // a delta that an older Code.gs would mistake for a plain increment.
    if (action === 'tmAdjustAppts') {
        try {
            const contactIdA = e.parameter.contactId || '';
            const deltaA = parseInt(e.parameter.delta || '0', 10);
            if (!contactIdA) return fail('No contactId');
            if (deltaA !== 1 && deltaA !== -1) return fail('delta must be 1 or -1');
            const rA = tmGet(e, '/contacts/' + contactIdA);
            if (rA.getResponseCode() !== 200) return fail('Contact not found');
            const contactA = JSON.parse(rA.getContentText());
            const apptFieldA = (contactA.customFields || []).find(function (f) { return f.name === 'Appointments'; });
            if (!apptFieldA) return fail('No Appointments field on contact');
            const currentA = parseInt(apptFieldA.value || '0', 10) || 0;
            const newCountA = Math.max(0, currentA + deltaA);
            var apptPayloadA = {};
            apptPayloadA['customFieldValues[' + apptFieldA.userCustomFieldId + ']'] = String(newCountA);
            tmPost(e, '/contacts/' + contactIdA, apptPayloadA);
            return ok({ appointments: newCountA });
        } catch (err) { return fail(err.message); }
    }

    // ── MONTHLY INVOICE FEATURE — doGet wiring ──────────────────────────
    if (action === 'invoice') {
        try {
            return handleInvoiceRequest(e);
        } catch (err) { return fail(err.message); }
    }

    if (action === 'invoiceMeta') {
        try {
            return handleInvoiceMetaRequest(e);
        } catch (err) { return fail(err.message); }
    }
    // ── END MONTHLY INVOICE FEATURE doGet wiring ────────────────────────

if (action === 'ical' || action === 'zoomical') {
  const calKey = PropertiesService.getScriptProperties().getProperty('CAL_KEY');
  if (!calKey || e.parameter.key !== calKey) {
    return ContentService.createTextOutput('Forbidden');
  }
}

    if (action === 'ical') {
        try {
            const who = e.parameter.who || '';
            var record = readRecord();
            const bookings = (record.bookings || []).filter(function (b) {
                return !who || b.who === who;
            });
            const lines = [
                'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//Room Booking//EN',
                'CALSCALE:GREGORIAN', 'METHOD:PUBLISH',
                'X-WR-CALNAME:Room Booking' + (who ? ' - ' + who : ''),
                'X-WR-TIMEZONE:Europe/London',
                'REFRESH-INTERVAL;VALUE=DURATION:PT1H', 'X-PUBLISHED-TTL:PT1H'
            ];
            bookings.forEach(function (b) {
                lines.push('BEGIN:VEVENT');
                lines.push('UID:' + b.id + '@roombooking.gas');
                lines.push('DTSTAMP:' + icsDateGAS(
                    Utilities.formatDate(new Date(), 'Europe/London', 'yyyy-MM-dd'),
                    Utilities.formatDate(new Date(), 'Europe/London', 'HH:mm')
                ));
                lines.push('DTSTART;TZID=Europe/London:' + icsDateGAS(b.date, b.start));
                lines.push('DTEND;TZID=Europe/London:' + icsDateGAS(b.date, b.end));
                lines.push('SUMMARY:' + icsEscapeGAS(b.who + ' - Room 34' + (b.note ? ' (' + b.note + ')' : '')));
                lines.push('LOCATION:' + icsEscapeGAS('Room 34, Canute Suite, Royal Mail House, Terminus Ter, Southampton SO14 3FD'));
                lines.push('DESCRIPTION:' + icsEscapeGAS(b.note ? 'Client: ' + b.note : 'Room booking for ' + b.who));
                lines.push('STATUS:CONFIRMED');
                lines.push('END:VEVENT');
            });
            lines.push('END:VCALENDAR');
            return ContentService.createTextOutput(lines.join('\r\n'))
                .setMimeType(ContentService.MimeType.ICAL);
        } catch (err) { return fail(err.message); }
    }

    if (action === 'shortenUrl') {
        try {
            const who = e.parameter.who || '';
            const longUrl = decodeURIComponent(e.parameter.url || '');
            if (!longUrl) return fail('No URL provided');
            const shortUrl = shortenUrl(who, longUrl);
            return ok({ shortUrl: shortUrl });
        } catch (err) { return fail(err.message); }
    }


if (action === 'createZoom') {
    try {
      const who       = e.parameter.who||'';
      const topic     = decodeURIComponent(e.parameter.topic||'Session');
      const date      = e.parameter.date||'';
      const start     = e.parameter.start||'09:00';
      const duration  = parseInt(e.parameter.duration||'60');
      const pendingId = parseInt(e.parameter.pendingId||'0');
      const client    = decodeURIComponent(e.parameter.client||'');
      const client2   = decodeURIComponent(e.parameter.client2||'');
      const couples   = e.parameter.couples==='1';
      const category  = e.parameter.category||'';
      const requirePrepay  = e.parameter.requirePrepay==='1';
      const expectedAmount = requirePrepay ? parseFloat(e.parameter.expectedAmount||'0') : null;
      const clientEmail    = requirePrepay ? decodeURIComponent(e.parameter.clientEmail||'') : '';
      const receiptMethod  = requirePrepay ? normaliseReceiptMethod_(e.parameter.receiptMethod) : 'none';
      const householdRef   = String(e.parameter.householdRef||'').trim();
      if (!who||!date) return fail('Missing who or date');
      if (requirePrepay && (!expectedAmount || expectedAmount<=0)) return fail('Missing expectedAmount for prepayment booking');
      if (requirePrepay && !clientEmail) return fail('Missing clientEmail for prepayment booking');

      const lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try {
        var record2 = readRecord();
        if (!record2.zoomBookings) record2.zoomBookings = [];

        // Idempotency guard: if this pendingId already has a meeting
        // (e.g. this is a retry after a dropped or garbled response),
        // return the existing booking instead of creating a duplicate
        // Zoom meeting.
        if (pendingId) {
          var existing = record2.zoomBookings.find(function(b){ return b.pendingId === pendingId; });
          if (existing) {
            Logger.log('createZoom: pendingId '+pendingId+' already has a meeting, returning existing (no new Zoom meeting created)');
            return ok(existing);
          }
        }

        Logger.log('Creating Zoom meeting for '+who+' on '+date+' at '+start);
        const meeting = createZoomMeeting(who, topic, date, start, duration);
        Logger.log('Meeting created: '+meeting.joinUrl);

        var timeParts = start.split(':');
        var startMins = parseInt(timeParts[0])*60+parseInt(timeParts[1]);
        var endMins   = startMins+duration;
        var endTime   = ('0'+Math.floor(endMins/60)%24).slice(-2)+':'+('0'+endMins%60).slice(-2);

        const note = couples&&client2 ? client+' & '+client2 : client;
        const zb = {
          id:           Date.now(),
          pendingId:    pendingId,
          who:          who,
          date:         date,
          start:        start,
          end:          endTime,
          note:         note,
          topic:        topic,
          ...(category ? {category: category} : {}),
          client1:      client,
          client2:      client2,
          couples:      couples&&!!client2,
          zoomMeetingId:meeting.meetingId,
          zoomJoinUrl:  meeting.joinUrl,
          zoomShortUrl: meeting.shortUrl,
          zoomPassword: meeting.password,
          zoomStartUrl: meeting.startUrl,
          isZoom:       true,
          updated:      new Date().toISOString(),
          ...(householdRef ? { householdRef: householdRef } : {}),
          // Prepayment fields — omitted entirely when requirePrepay is off,
          // so existing bookings/behaviour are completely unaffected.
          ...(requirePrepay ? {
            requirePrepay:  true,
            expectedAmount: expectedAmount,
            clientEmail:    clientEmail,
            receiptMethod:  receiptMethod,
            paymentStatus:  'awaiting'
          } : {})
        };

        record2.zoomBookings.push(zb);
        record2 = trimRecord(record2);
        writeRecord(record2);
        Logger.log('Saved to sheet, pendingId: '+pendingId+(requirePrepay?' (awaiting payment, £'+expectedAmount+')':''));
        return ok(zb);
      } finally {
        lock.releaseLock();
      }
    } catch(err) {
      Logger.log('createZoom error: '+err.message);
      return fail(err.message);
    }
  }

  if (action === 'sendPaymentLinkEmail') {
    try {
      const id        = parseInt(e.parameter.id||'0');
      const to        = e.parameter.to||'';
      const firstName = e.parameter.firstName||'there';
      const who       = e.parameter.who||'';
      const date      = e.parameter.date||'';
      const start     = e.parameter.start||'';
      const paymentLinkRaw = e.parameter.paymentLink||'';
      const linkMatch = paymentLinkRaw.match(/https?:\/\/\S+/);
      const paymentLink = linkMatch ? linkMatch[0].replace(/[.,;:!?)\]]+$/,'') : '';
      const amount    = e.parameter.amount||'';
      const mobile    = e.parameter.mobile||'';
      if (!to) return fail('No email address');
      if (!paymentLink) return fail('No payment link');

      sendPaymentRequestEmailInternal({to, firstName, who, date, start, paymentLink, amount, mobile, reminderNumber: 0});

      // Persist the link + first-sent timestamp on the booking so the
      // automated chase (checkZettlePayments) can reuse the exact same
      // link later without needing you to paste it again.
      if (id) {
        const lock = LockService.getScriptLock();
        lock.waitLock(10000);
        try {
          var record4 = readRecord();
          var zb4 = (record4.zoomBookings||[]).find(function(b){ return b.id === id; });
          if (zb4) {
            zb4.paymentLink = paymentLink;
            if (firstName && firstName !== 'there') zb4.payerFirstName = firstName;
            if (!zb4.paymentLinkSentAt) zb4.paymentLinkSentAt = new Date().toISOString();
            zb4.chaseCount = zb4.chaseCount || 0;
            writeRecord(trimRecord(record4));
          }
        } finally {
          lock.releaseLock();
        }
      }
      return ok({sent:true});
    } catch(err) { return fail(err.message); }
  }

  if (action === 'markZoomPaid') {
    // Manual override — used for the ambiguous-match case, or any payment
    // taken outside the automatic Zettle matching (cash, bank transfer, etc).
    try {
      const id = parseInt(e.parameter.id||'0');
      if (!id) return fail('Missing id');
      const lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try {
        var record3 = readRecord();
        var zb2 = (record3.zoomBookings||[]).find(function(b){ return b.id === id; });
        if (!zb2) return fail('Booking not found');

        zb2.paymentStatus = 'paid';
        zb2.paidAt = new Date().toISOString();
        zb2.manualPaymentOverride = true;
        delete zb2.paymentAmbiguous;
        delete zb2.paymentCandidates;

        if (zb2.clientEmail) {
          try {
            sendZoomConfirmationEmailInternal(zb2);
            zb2.confirmationSentAt = new Date().toISOString();
          } catch (e2) {
            Logger.log('markZoomPaid: confirmation email failed for '+id+': '+e2.message);
          }
        }

        if (!zb2.receiptSentAt) {
          try { sendPaymentReceiptInternal(zb2, record3); }
          catch (e3) { Logger.log('markZoomPaid: receipt failed for '+id+': '+e3.message); }
        }

        record3 = trimRecord(record3);
        writeRecord(record3);
        return ok(zb2);
      } finally {
        lock.releaseLock();
      }
    } catch(err) { return fail(err.message); }
  }

  if (action === 'sendReceipt') {
    // Manual resend from the Zoom card. Ignores receiptSentAt on purpose —
    // you pressed the button, so it sends again.
    try {
      const id = parseInt(e.parameter.id||'0');
      if (!id) return fail('Missing id');
      const lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try {
        var record5 = readRecord();
        var zb5 = (record5.zoomBookings||[]).find(function(b){ return b.id === id; });
        if (!zb5) return fail('Booking not found');
        if (zb5.paymentStatus !== 'paid') return fail('Booking is not marked as paid yet');
        if (e.parameter.receiptMethod) zb5.receiptMethod = normaliseReceiptMethod_(e.parameter.receiptMethod);
        if ((zb5.receiptMethod||'none') === 'none') return fail('No receipt method set for this booking');
        const res = sendPaymentReceiptInternal(zb5, record5);
        writeRecord(trimRecord(record5));
        if (!res || (!res.email && !res.phone)) return fail('Receipt not sent: ' + ((res && res.errors.join('; ')) || 'unknown error'));
        return ok(zb5);
      } finally {
        lock.releaseLock();
      }
    } catch(err) { return fail(err.message); }
  }

    if (action === 'deleteZoom') {
        try {
            const who = e.parameter.who || '';
            const meetingId = e.parameter.meetingId || '';
            if (!who || !meetingId) return fail('Missing who or meetingId');
            deleteZoomMeeting(who, meetingId);
            return ok({});
        } catch (err) { return fail(err.message); }
    }

    // Changes the real Zoom meeting (topic, date, time, length) after an edit in
    // the app. The join link stays the same, so clients keep the link they have.
    if (action === 'updateZoom') {
        try {
            const who = e.parameter.who || '';
            const meetingId = e.parameter.meetingId || '';
            const topic = e.parameter.topic || '';
            const date = e.parameter.date || '';
            const start = e.parameter.start || '';
            const duration = parseInt(e.parameter.duration, 10) || 0;
            if (!who || !meetingId || !date || !start || !duration) return fail('Missing details for the Zoom update');
            updateZoomMeeting(who, meetingId, topic, date, start, duration);
            return ok({});
        } catch (err) { return fail(err.message); }
    }

    // Saves ONE Zoom booking (an edit made in the app). The old way sent the
    // whole zoomBookings list in a single web address, which went over the
    // 16 KB limit once there were about a dozen bookings and failed silently.
    // Updates an existing booking only: it never creates one, so a stale
    // browser cannot bring back a booking that was deleted.
    if (action === 'saveZoomBooking') {
        try {
            const incomingZ = JSON.parse(decodeURIComponent(e.parameter.booking || '{}'));
            if (!incomingZ || !incomingZ.id) return fail('Missing booking id');
            const lock = LockService.getScriptLock();
            lock.waitLock(10000);
            try {
                var recZ = readRecord();
                var listZ = recZ.zoomBookings || [];
                var idxZ = -1;
                for (var iz = 0; iz < listZ.length; iz++) {
                    if (String(listZ[iz].id) === String(incomingZ.id)) { idxZ = iz; break; }
                }
                if (idxZ === -1) return fail('Booking not found on the server (it may have been deleted)');
                var prevZ = listZ[idxZ];
                // Payment and receipt fields belong to the server. A copy held
                // by the browser may be out of date and must never reset them.
                SERVER_OWNED_ZOOM_FIELDS.forEach(function (f) {
                    if (prevZ[f] !== undefined && prevZ[f] !== null && prevZ[f] !== '') incomingZ[f] = prevZ[f];
                });
                delete incomingZ.pending; // browser-only flag
                listZ[idxZ] = incomingZ;
                recZ.zoomBookings = listZ;
                writeRecord(trimRecord(recZ));
                return ok({ booking: incomingZ });
            } finally {
                lock.releaseLock();
            }
        } catch (err) { return fail(err.message); }
    }

    // Really removes a Zoom booking from the sheet. Before this existed the app
    // only hid a deleted booking on that one device, so it stayed in the sheet:
    // still chased for payment, still in the calendar feed, and it came back
    // on other devices. Removing an id that is already gone is not an error.
    if (action === 'removeZoomBooking') {
        try {
            const rid = String(e.parameter.id || '');
            if (!rid) return fail('Missing id');
            const lock = LockService.getScriptLock();
            lock.waitLock(10000);
            try {
                var recR = readRecord();
                var beforeR = (recR.zoomBookings || []).length;
                recR.zoomBookings = (recR.zoomBookings || []).filter(function (b) { return String(b.id) !== rid; });
                var removedR = beforeR - recR.zoomBookings.length;
                if (removedR) writeRecord(trimRecord(recR));
                return ok({ removed: removedR, count: recR.zoomBookings.length });
            } finally {
                lock.releaseLock();
            }
        } catch (err) { return fail(err.message); }
    }

    if (action === 'sendZoomEmail') {
        try {
            const to = e.parameter.to || '';
            const firstName = e.parameter.firstName || 'there';
            const who = e.parameter.who || '';
            const date = e.parameter.date || '';
            const start = e.parameter.start || '';
            const joinUrl = e.parameter.joinUrl || '';
            const mobile = e.parameter.mobile || '';
            if (!to) return fail('No email address');
            const subject = 'Your Zoom session with ' + who + ' is confirmed';
            const html =
                '<div style="font-family:Arial,sans-serif;max-width:560px;margin:0 auto;color:#1A1814;">' +
                '<div style="background:#1A1814;padding:24px 28px;border-radius:8px 8px 0 0;">' +
                '<h2 style="color:#fff;margin:0;font-size:18px;">📹 Zoom Session Confirmed</h2>' +
                '</div>' +
                '<div style="background:#f9f8f6;padding:28px;border-radius:0 0 8px 8px;border:1px solid #E5E0D8;border-top:none;">' +
                '<p style="margin:0 0 8px;">Hi ' + firstName + ',</p>' +
                '<p style="margin:0 0 20px;">Your Zoom session with <strong>' + who + '</strong> is confirmed for:</p>' +
                '<div style="background:#fff;border:1px solid #E5E0D8;border-radius:8px;padding:16px 20px;margin-bottom:20px;">' +
                '<div style="font-size:20px;font-weight:bold;color:#1A1814;">' + date + '</div>' +
                '<div style="font-size:16px;color:#5C564E;margin-top:4px;">at ' + start + '</div>' +
                '</div>' +
                '<div style="background:#FFF8E7;border:1px solid #C9A84C;border-radius:8px;padding:14px 18px;margin-bottom:20px;">' +
                '<p style="margin:0;font-size:14px;color:#6B4C00;">⏰ <strong>Please join 5 minutes early</strong> so we can test your audio, microphone and speaker before we begin.</p>' +
                '</div>' +
                '<p style="margin:0 0 8px;font-size:14px;color:#5C564E;">Join the meeting here:</p>' +
                '<a href="' + joinUrl + '" style="display:inline-block;background:#1A1814;color:#fff;text-decoration:none;padding:12px 24px;border-radius:8px;font-weight:bold;font-size:14px;margin-bottom:20px;">Join Zoom Meeting</a>' +
                '<p style="margin:0 0 20px;font-size:13px;color:#8A8479;">Or copy this link: <a href="' + joinUrl + '" style="color:#1A1814;">' + joinUrl + '</a></p>' +
                '<hr style="border:none;border-top:1px solid #E5E0D8;margin:20px 0;">' +
                '<p style="margin:0;font-size:13px;color:#8A8479;">If you need to cancel please call <strong>' + mobile + '</strong>.</p>' +
                '<p style="margin:16px 0 0;font-size:14px;">Kind regards,<br><strong>' + who + '</strong></p>' +
                '</div>' +
                '</div>';
            const plain =
                'Hi ' + firstName + ',\n\n' +
                'Your Zoom session with ' + who + ' is confirmed for ' + date + ' at ' + start + '.\n\n' +
                'Please join 5 minutes early so we can test your audio, microphone and speaker before we begin.\n\n' +
                'Join the meeting here:\n' + joinUrl + '\n\n' +
                'If you need to cancel please call ' + mobile + '.\n\n' +
                'Kind regards,\n' + who;
            GmailApp.sendEmail(to, subject, plain, { htmlBody: html });
            return ok({ sent: true });
        } catch (err) { return fail(err.message); }
    }

    if (action === 'zoomical') {
        try {
            const who = e.parameter.who || '';
            var record = readRecord();
            const zoomBookings = (record.zoomBookings || []).filter(function (b) {
                return !who || b.who === who;
            });
            const lines = [
                'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//Room Booking Zoom//EN',
                'CALSCALE:GREGORIAN', 'METHOD:PUBLISH',
                'X-WR-CALNAME:Zoom Sessions' + (who ? ' - ' + who : ''),
                'X-WR-TIMEZONE:Europe/London',
                'REFRESH-INTERVAL;VALUE=DURATION:PT1H', 'X-PUBLISHED-TTL:PT1H'
            ];
            zoomBookings.forEach(function (b) {
                var joinUrl = b.zoomShortUrl || b.zoomJoinUrl || '';
                var pwd = b.zoomPassword ? '\nPassword: ' + b.zoomPassword : '';
                lines.push('BEGIN:VEVENT');
                lines.push('UID:zoom-' + b.id + '@roombooking.gas');
                lines.push('DTSTAMP:' + icsDateGAS(
                    Utilities.formatDate(new Date(), 'Europe/London', 'yyyy-MM-dd'),
                    Utilities.formatDate(new Date(), 'Europe/London', 'HH:mm')
                ));
                lines.push('DTSTART;TZID=Europe/London:' + icsDateGAS(b.date, b.start));
                lines.push('DTEND;TZID=Europe/London:' + icsDateGAS(b.date, b.end));
                lines.push('SUMMARY:' + icsEscapeGAS(b.topic || b.note || 'Zoom Session'));
                lines.push('DESCRIPTION:' + icsEscapeGAS('Client: ' + (b.note || '') + (joinUrl ? '\nJoin: ' + joinUrl : '') + pwd));
                lines.push('LOCATION:' + icsEscapeGAS(joinUrl));
                lines.push('URL:' + icsEscapeGAS(joinUrl));
                lines.push('STATUS:CONFIRMED');
                lines.push('END:VEVENT');
            });
            lines.push('END:VCALENDAR');
            return ContentService.createTextOutput(lines.join('\r\n'))
                .setMimeType(ContentService.MimeType.ICAL);
        } catch (err) { return fail(err.message); }
    }

    if (action === 'clearLog') {
        try {
            const lock = LockService.getScriptLock();
            lock.waitLock(10000);
            try {
                var rec = readRecord();
                const logId = parseInt(e.parameter.logId || '0');
                if (rec.smsLog) rec.smsLog = rec.smsLog.filter(function (l) { return l.id !== logId; });
                writeRecord(rec);
                return ok({});
            } finally {
                lock.releaseLock();
            }
        } catch (err) { return fail(err.message); }
    }

    // action=householdMembers — params: tmUser, tmKey, and ref OR name.
    // Returns { ref, members: [{ name, firstName, phone, email }] }.
    if (action === 'householdMembers') {
        try {
            const tmUser = e.parameter.tmUser || '', tmKey = e.parameter.tmKey || '';
            if (!tmUser || !tmKey) return fail('Missing TextMagic credentials');
            var ref = String(e.parameter.ref || '').trim();
            if (!ref && e.parameter.name) ref = findHouseholdRefForName_(e.parameter.name, tmUser, tmKey);
            if (!ref) return ok({ ref: '', members: [] });
            return ok({ ref: ref, members: findHouseholdContacts_(ref, tmUser, tmKey) });
        } catch (err) { return fail(err.message); }
    }

    if (action === 'tmClientHousehold') {
        try {
            const name = e.parameter.name || '';
            if (!name) return fail('No name');
            const sr = tmGet(e, '/contacts/search?limit=5&page=1&query=' + encodeURIComponent(name));
            if (sr.getResponseCode() !== 200) return fail('Contact search failed');
            var contacts = (JSON.parse(sr.getContentText()).resources || []).filter(function (c) {
                return nameMatches(c, name);
            });
            // Fallback 1: search on each part of the name separately — TextMagic's
            // search often misses a full "First Last" query for new contacts.
            if (!contacts.length) {
                const parts = name.trim().split(/\s+/).filter(function (p) { return p.length > 1; });
                const byId = {};
                parts.forEach(function (p) {
                    const r = tmGet(e, '/contacts/search?limit=20&page=1&query=' + encodeURIComponent(p));
                    if (r.getResponseCode() !== 200) return;
                    (JSON.parse(r.getContentText()).resources || []).forEach(function (c) {
                        if (nameMatches(c, name)) byId[c.id] = c;
                    });
                });
                contacts = Object.keys(byId).map(function (k) { return byId[k]; });
            }
            // Fallback 2: the booking carries a household ref — find the household
            // members by their Company field and pick this person by first name.
            const hhRef = String(e.parameter.ref || '').trim();
            if (!contacts.length && hhRef) {
                const first = name.trim().split(/\s+/)[0].toLowerCase();
                contacts = findHouseholdContacts_(hhRef, e.parameter.tmUser || '', e.parameter.tmKey || '')
                    .filter(function (m) { return String(m.firstName || '').toLowerCase() === first; })
                    .map(function (m) { return { id: m.id, firstName: m.firstName, companyName: hhRef }; });
            }
            if (!contacts.length) return ok({ found: false, items: [] });

            // Check every matching contact, not just the first: a client can have an
            // older contact (e.g. from booking SMS) alongside the one the intake
            // Worker wrote to, and the notes/Company may only be on the newer one.
            const seen = {};
            const items = [];
            var noteErr = '';
            contacts.forEach(function (c) {
                const nr = tmGet(e, '/contacts/' + c.id + '/notes?limit=50&page=1');
                if (nr.getResponseCode() !== 200) { noteErr = 'HTTP ' + nr.getResponseCode(); return; }
                (JSON.parse(nr.getContentText()).resources || []).forEach(function (n) {
                    const text = String(n.note || n.text || '');
                    const head = text.match(/^(.+?) intake form/m);
                    if (!head) return; // not a note written by the Worker
                    const refM = text.match(/^Household reference: (.+?)\.?$/m);
                    const alsoM = text.match(/^Also on this form: (.+?)\.?$/m);
                    const key = head[1] + '|' + (refM ? refM[1] : '');
                    if (seen[key]) return;
                    seen[key] = true;
                    items.push({
                        type: head[1].trim(),
                        ref: refM ? refM[1].trim() : '',
                        also: alsoM ? alsoM[1].trim() : ''
                    });
                });
            });
            // The ref that drives household SMS lives in the Company field — show it
            // even if no intake note carries it.
            contacts.forEach(function (c) {
                const ref = String(c.companyName || '').trim();
                if (!ref || items.some(function (it) { return it.ref === ref; })) return;
                const blank = items.find(function (it) { return !it.ref; });
                if (blank) blank.ref = ref;
                else items.push({ type: 'Household', ref: ref, also: '' });
            });
            if (!items.length && noteErr) return fail('Could not read notes (' + noteErr + ')');
            return ok({ found: true, items: items });
        } catch (err) { return fail(err.message); }
    }

    if (action === 'createLink') {
        try {
            const type = String(e.parameter.type || '').toLowerCase();
            const form = LINK_FORMS[type];
            if (!form) return fail('Unknown form type');
            const note = String(e.parameter.note || '').slice(0, 120);
            const who = String(e.parameter.who || '');
            const lock = LockService.getScriptLock();
            lock.waitLock(10000);
            try {
                var recL = readRecord();
                if (!recL.links) recL.links = [];
                if (!recL.linkCounters) recL.linkCounters = {};
                const year = Utilities.formatDate(new Date(), 'Europe/London', 'yyyy');
                const key = form.prefix + '-' + year;
                var n = recL.linkCounters[key] || 0;
                var ref;
                do {
                    n++;
                    ref = key + '-' + String(n).padStart(3, '0');
                } while (recL.links.some(function (l) { return l.ref === ref; }));
                recL.linkCounters[key] = n;
                const link = {
                    id: Date.now(), ref: ref, type: type, note: note, who: who,
                    createdAt: new Date().toISOString(), sent: false,
                    url: 'https://form.jotform.com/' + form.id + '?householdRef=' + encodeURIComponent(ref)
                };
                recL.links.unshift(link);
                writeRecord(recL);
                return ok({ link: link });
            } finally { lock.releaseLock(); }
        } catch (err) { return fail(err.message); }
    }

    if (action === 'listLinks') {
        try {
            const recL2 = readRecord();
            return ok({ links: (recL2.links || []).slice(0, 300) });
        } catch (err) { return fail(err.message); }
    }

    // action=updateLinkNote — params: id, note. Corrects the "Note for your records".
    if (action === 'updateLinkNote') {
        try {
            const id = parseInt(e.parameter.id || '0');
            const note = String(e.parameter.note || '').trim().slice(0, 120);
            const lock = LockService.getScriptLock();
            lock.waitLock(10000);
            try {
                var recL4 = readRecord();
                const l = (recL4.links || []).find(function (x) { return x.id === id; });
                if (!l) return fail('Link not found');
                l.note = note;
                writeRecord(recL4);
                return ok({ link: l });
            } finally { lock.releaseLock(); }
        } catch (err) { return fail(err.message); }
    }

    if (action === 'markLinkSent') {
        try {
            const id = parseInt(e.parameter.id || '0');
            const sent = e.parameter.sent === '1';
            const lock = LockService.getScriptLock();
            lock.waitLock(10000);
            try {
                var recL3 = readRecord();
                const l = (recL3.links || []).find(function (x) { return x.id === id; });
                if (!l) return fail('Link not found');
                l.sent = sent;
                l.sentAt = sent ? new Date().toISOString() : undefined;
                writeRecord(recL3);
                return ok({ link: l });
            } finally { lock.releaseLock(); }
        } catch (err) { return fail(err.message); }
    }


    if (action === 'searchArchive') {
        try { return ok(searchArchive_(e.parameter)); }
        catch (err) { return fail(err.message); }
    }
    return fail('Unknown action: ' + action);
}

function doPost(e) { return doGet(e); }

// ── TextMagic helpers ────────────────────────────────────────────────────
// SMS opt-out list. Script Property SMS_OFF holds mobile numbers (comma-
// separated, any format, e.g. "07911 123456, +852 5123 4567") that must never
// be texted. Every SMS send in this file checks it; email still goes out.
var _smsOffCache = null;
function smsDigits_(p) {
    var n = String(p || '').replace(/\D/g, '');
    if (n.indexOf('00') === 0) n = n.slice(2);
    if (n.indexOf('440') === 0) n = '44' + n.slice(3);
    if (n.charAt(0) === '0') n = '44' + n.slice(1);
    return n;
}
// The app's Opt-out list (My SMS settings) is stored in SMS_OFF_LIST as JSON
// [{name, phone, addedAt, addedBy}]. Numbers typed straight into SMS_OFF in
// the editor still count too.
function smsOffEntries_() {
    var props = PropertiesService.getScriptProperties();
    var list = [];
    try { list = JSON.parse(props.getProperty('SMS_OFF_LIST') || '[]'); } catch (e) { list = []; }
    (props.getProperty('SMS_OFF') || '').split(',').forEach(function (p) {
        p = p.trim();
        if (p && !list.some(function (o) { return smsDigits_(o.phone) === smsDigits_(p); }))
            list.push({ name: '', phone: p, addedAt: '', addedBy: 'editor' });
    });
    return list;
}
function smsOffList_() {
    if (_smsOffCache === null) {
        _smsOffCache = smsOffEntries_().map(function (o) { return smsDigits_(o.phone); }).filter(Boolean);
    }
    return _smsOffCache;
}
function smsAllowed_(phone) {
    if (!phone) return false;
    if (smsOffList_().indexOf(smsDigits_(phone)) > -1) {
        Logger.log('SMS off for ' + phone + ' - not sent');
        return false;
    }
    return true;
}
function tmAuth(e) {
    return { 'X-TM-Username': e.parameter.tmUser || '', 'X-TM-Key': e.parameter.tmKey || '' };
}
function tmGet(e, path) {
    return UrlFetchApp.fetch(TM + path, { method: 'GET', headers: tmAuth(e), muteHttpExceptions: true, followRedirects: true });
}
function tmPost(e, path, payload) {
    return UrlFetchApp.fetch(TM + path, {
        method: 'POST', headers: tmAuth(e),
        contentType: 'application/x-www-form-urlencoded', payload: payload,
        muteHttpExceptions: true, followRedirects: true
    });
}

// ── iCalendar helpers ────────────────────────────────────────────────────
function icsDateGAS(dateStr, timeStr) {
    var p = dateStr.split('-'), t = timeStr.split(':');
    return p[0] + p[1] + p[2] + 'T' + t[0] + t[1] + '00';
}
function icsEscapeGAS(str) {
    return String(str || '').split('\\').join('\\\\').split(';').join('\\;')
        .split(',').join('\\,').split('\n').join('\\n');
}

// ── Name matching ────────────────────────────────────────────────────────
function nameMatches(contact, clientName) {
    const searchNorm = clientName.trim().toLowerCase().replace(/\s+/g, ' ');
    const contactFull = ((contact.firstName || '') + ' ' + (contact.middleName || '') + ' ' + (contact.lastName || '')).trim().toLowerCase().replace(/\s+/g, ' ');
    const contactFirst = (contact.firstName || '').trim().toLowerCase();
    const contactLast = (contact.lastName || '').trim().toLowerCase();
    const searchParts = searchNorm.split(' ');
    const searchFirst = searchParts[0] || '';
    const searchLast = searchParts[searchParts.length - 1] || '';
    if (contactFull === searchNorm) return true;
    if (searchParts.length > 1 && contactFirst === searchFirst && contactLast === searchLast) return true;
    if (contactFull.includes(searchNorm) || searchNorm.includes(contactFull)) return true;
    return false;
}

// ── Daily auto-reminder trigger ──────────────────────────────────────────
function dailyReminders() {
    var record = readRecord();

    const props = PropertiesService.getScriptProperties();
    const bookings = record.bookings || [];
    const zoomBookings = record.zoomBookings || [];

    const today = new Date();
    const target = new Date(today);
    target.setDate(today.getDate() + 2);
    const targetStr = Utilities.formatDate(target, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    Logger.log('Daily reminders running for target date: ' + targetStr);

    // Track exactly what this run changes, keyed by booking id, so the
    // final write only ever applies these specific field updates onto a
    // *freshly re-read* record — never the stale snapshot captured at the
    // top of this function. Sending SMS/emails to potentially many
    // clients can take anywhere from several seconds to a minute or more
    // (one UrlFetchApp round-trip per client), and this function does not
    // hold the script lock during that time — so by the time it's ready
    // to write, other actions (payments matching, bookings being added,
    // edited or deleted by anyone) may well have changed the sheet.
    // Writing back the original snapshot would silently overwrite all of
    // that. Collecting only the deltas here and merging them onto a fresh
    // read at write time avoids that "lost update" entirely.
    const roomUpdates = {};   // id -> { autoSent }
    const zoomUpdates = {};   // id -> { zoomReminderSent }
    const newSmsLogEntries = [];

    const due = bookings.filter(function (b) {
        return b.date === targetStr && !b.smsSent && !b.autoSent && b.note && !b.isOnlineSession;
    });
    Logger.log('Room bookings due: ' + due.length);

    due.forEach(function (b) {
        const tmUser = props.getProperty('tm_user_' + b.who) || '';
        const tmKey = props.getProperty('tm_key_' + b.who) || '';
        const tmMobile = props.getProperty('tm_mobile_' + b.who) || '07498218609';
        if (!tmUser || !tmKey) { Logger.log('Skipping ' + b.who + ' - no TM credentials'); return; }
        
        if (b.householdRef) {
            const dRef = Utilities.formatDate(new Date(b.date + 'T12:00:00'), Session.getScriptTimeZone(), 'EEE d MMM yyyy');
            var sentCount = 0;
            findHouseholdContacts_(b.householdRef, tmUser, tmKey).forEach(function (p) {
                if (!p.phone || !smsAllowed_(p.phone)) return;
                const dShort = Utilities.formatDate(new Date(b.date + 'T12:00:00'), Session.getScriptTimeZone(), 'EEE d MMM');
                const text = 'Hi ' + p.firstName + ', appt with ' + b.who +
                ', Rm 34, Canute Suite, Royal Mail House, Terminus Ter, SO14 3FD, ' +
                dShort + ' ' + b.start + '. Call ' + tmMobile + '. STOP ends reminders';
                try {
                    const sendR = UrlFetchApp.fetch(TM + '/messages', {
                        method: 'POST', headers: { 'X-TM-Username': tmUser, 'X-TM-Key': tmKey },
                        contentType: 'application/x-www-form-urlencoded',
                        payload: { text: text, phones: p.phone }, muteHttpExceptions: true
                    });
                    if (sendR.getResponseCode() === 201) {
                        sentCount++;
                        newSmsLogEntries.unshift({
                            id: Date.now() + sentCount, who: b.who, date: b.date, start: b.start,
                            clientName: p.firstName, phone: p.phone, sentAt: new Date().toISOString(), auto: true, type: 'remind'
                        });
                    } else {
                        Logger.log('Household SMS failed: HTTP ' + sendR.getResponseCode());
                    }
                } catch (err) { Logger.log('Household SMS error: ' + err.message); }
            });
            if (sentCount > 0) roomUpdates[b.id] = { autoSent: new Date().toISOString() };
            else Logger.log('Household reminder: nobody reached for ' + b.householdRef);
            return;
        }
        var clients = (b.couples && b.client1 && b.client2) ? [b.client1, b.client2] : [b.note || ''];
        const d = Utilities.formatDate(new Date(b.date + 'T12:00:00'), Session.getScriptTimeZone(), 'EEE d MMM yyyy');

        clients.forEach(function (clientName) {
            if (!clientName) return;
            var clientPhone = '';
            var clientFirstName = clientName.split(' ')[0];
            try {
                const searchR = UrlFetchApp.fetch(TM + '/contacts/search?limit=5&page=1&query=' + encodeURIComponent(clientName), {
                    method: 'GET', headers: { 'X-TM-Username': tmUser, 'X-TM-Key': tmKey }, muteHttpExceptions: true
                });
                if (searchR.getResponseCode() === 200) {
                    const contacts = JSON.parse(searchR.getContentText()).resources || [];
                    const matchedContact = contacts.find(function (c) { return nameMatches(c, clientName); });
                    if (matchedContact) {
                        clientPhone = matchedContact.phone || '';
                        Logger.log('Matched: ' + clientPhone + ' for: ' + clientName);
                    } else {
                        Logger.log('No match for: ' + clientName + ' (' + contacts.length + ' results)');
                        return;
                    }
                }
            } catch (err) { Logger.log('Contact search error: ' + err.message); return; }
            if (!clientPhone || !smsAllowed_(clientPhone)) return;
            const dShort = Utilities.formatDate(new Date(b.date + 'T12:00:00'), Session.getScriptTimeZone(), 'EEE d MMM');
            const text = 'Hi ' + clientFirstName + ', appt with ' + b.who +
            ', Rm 34, Canute Suite, Royal Mail House, Terminus Ter, SO14 3FD, ' +
            dShort + ' ' + b.start + '. Call ' + tmMobile + '. STOP ends reminders';
            try {
                const sendR = UrlFetchApp.fetch(TM + '/messages', {
                    method: 'POST', headers: { 'X-TM-Username': tmUser, 'X-TM-Key': tmKey },
                    contentType: 'application/x-www-form-urlencoded',
                    payload: { text: text, phones: clientPhone }, muteHttpExceptions: true
                });
                if (sendR.getResponseCode() === 201) {
                    newSmsLogEntries.unshift({
                        id: Date.now(), who: b.who, date: b.date, start: b.start,
                        clientName: clientName, phone: clientPhone, sentAt: new Date().toISOString(), auto: true, type: 'remind'
                    });
                    Logger.log('Sent reminder to ' + clientName);
                } else {
                    Logger.log('SMS failed for ' + clientName + ': HTTP ' + sendR.getResponseCode() + ' ' + sendR.getContentText().slice(0, 100));
                }
            } catch (err) { Logger.log('SMS error: ' + err.message); }
        });
        roomUpdates[b.id] = { autoSent: new Date().toISOString() };
    });

    // Prepayment bookings must not get their join link leaked via this
    // day-before reminder before payment is confirmed — the link is only
    // meant to go out once checkZettlePayments matches payment (or via
    // markZoomPaid). Non-prepay bookings, and prepay bookings already
    // paid, are unaffected by this check.
    const zoomDue = zoomBookings.filter(function (b) {
        const unpaidPrepay = b.requirePrepay && b.paymentStatus !== 'paid';
        return b.date === targetStr && !b.zoomReminderSent && b.zoomJoinUrl && !unpaidPrepay;
    });
    Logger.log('Zoom bookings due: ' + zoomDue.length);

    zoomDue.forEach(function (b) {
        const tmUser = props.getProperty('tm_user_' + b.who) || '';
        const tmKey = props.getProperty('tm_key_' + b.who) || '';
        const tmMobile = props.getProperty('tm_mobile_' + b.who) || '07498218609';
        if (!tmUser || !tmKey) { Logger.log('Skipping Zoom for ' + b.who); return; }

        var clients = (b.couples && b.client1 && b.client2) ? [b.client1, b.client2] : [b.note || ''];
        const d = Utilities.formatDate(new Date(b.date + 'T12:00:00'), Session.getScriptTimeZone(), 'EEE d MMM yyyy');
        const joinUrl = b.zoomShortUrl || b.zoomJoinUrl;

        // Household booking: remind every adult with this ref (SMS + email)
        if (b.householdRef) {
            const members = findHouseholdContacts_(b.householdRef, tmUser, tmKey);
            members.forEach(function (p) {
                try { sendZoomReminderTo_(b, p.firstName, p.phone, p.email, d, joinUrl, tmUser, tmKey, tmMobile); }
                catch (err) { Logger.log('Household Zoom reminder error: ' + err.message); }
            });
            if (members.length) zoomUpdates[b.id] = { zoomReminderSent: new Date().toISOString() };
            else Logger.log('Household Zoom reminder: nobody found for ' + b.householdRef);
            return;
        }

        clients.forEach(function (clientName) {
            if (!clientName) return;
            try {
                const searchR = UrlFetchApp.fetch(TM + '/contacts/search?limit=5&page=1&query=' + encodeURIComponent(clientName), {
                    method: 'GET', headers: { 'X-TM-Username': tmUser, 'X-TM-Key': tmKey }, muteHttpExceptions: true
                });
                if (searchR.getResponseCode() !== 200) return;
                const contacts = JSON.parse(searchR.getContentText()).resources || [];
                const contact = contacts.find(function (c) { return nameMatches(c, clientName); });
                if (!contact) { Logger.log('No match for Zoom client: ' + clientName); return; }
                const first = clientName.split(' ')[0];
                const phone = contact.phone || '';
                const email = contact.email || '';
                if (phone && smsAllowed_(phone)) {
                    const smsText = 'Note: Hi ' + first + ', your Zoom session with ' + b.who + ' is on ' + d + ' at ' + b.start +
                        '. Join: ' + joinUrl + '. Call ' + tmMobile + ' to cancel. STOP ends reminders.';
                    const smsR = UrlFetchApp.fetch(TM + '/messages', {
                        method: 'POST', headers: { 'X-TM-Username': tmUser, 'X-TM-Key': tmKey },
                        contentType: 'application/x-www-form-urlencoded',
                        payload: { text: smsText, phones: phone }, muteHttpExceptions: true
                    });
                    Logger.log('Zoom SMS HTTP ' + smsR.getResponseCode() + ' to ' + clientName);
                }
                if (email) {
                    var NL2 = '\n';
                    const subject = 'Reminder: Zoom session with ' + b.who + ' on ' + d;
                    const body2 = 'Hi ' + first + ',' + NL2 + NL2 +
                        'This is a reminder that your Zoom session with ' + b.who + ' is on ' + d + ' at ' + b.start + '.' + NL2 + NL2 +
                        'Join here: ' + joinUrl + NL2 + NL2 +
                        'To cancel call ' + tmMobile + '.' + NL2 + NL2 +
                        'Kind regards,' + NL2 + b.who;
                    try { GmailApp.sendEmail(email, subject, body2); Logger.log('Zoom email sent to ' + email); }
                    catch (ge) { Logger.log('Email error: ' + ge.message); }
                }
            } catch (err) { Logger.log('Zoom reminder error: ' + err.message); }
        });
        zoomUpdates[b.id] = { zoomReminderSent: new Date().toISOString() };
    });

    // ── Merge onto a fresh read, then write — all inside the lock ──────
    // This is the only point where we touch the sheet. Re-reading here
    // (rather than reusing the `record` from the top of the function)
    // means any changes made by other users/processes while the SMS/email
    // sending above was running are preserved; we only apply the specific
    // per-booking fields this run is responsible for.
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
        var freshRecord = readRecord();

        (freshRecord.bookings || []).forEach(function (b) {
            const upd = roomUpdates[b.id];
            if (upd) Object.assign(b, upd);
        });
        (freshRecord.zoomBookings || []).forEach(function (b) {
            const upd = zoomUpdates[b.id];
            if (upd) Object.assign(b, upd);
        });
        if (newSmsLogEntries.length) {
            if (!freshRecord.smsLog) freshRecord.smsLog = [];
            freshRecord.smsLog = newSmsLogEntries.concat(freshRecord.smsLog);
        }

        freshRecord = trimRecord(freshRecord);
        writeRecord(freshRecord);
        Logger.log('Sheet updated and trimmed');
    } finally {
        lock.releaseLock();
    }
}

// ── Zettle payment integration ───────────────────────────────────────────
// Requires Script Properties: ZETTLE_CLIENT_ID, ZETTLE_API_KEY
// (Project Settings → Script Properties in the Apps Script editor)

// Fee schedule for prepay categories, in pounds. Concessionary is
// per-booking (client-specific), so it is NOT matched by this table —
// see zb.expectedAmount handling in checkZettlePayments().
const ZETTLE_PREPAY_FEES = {
  'Supervision':      65,
  'NHS Supervision':  52,
  'Private Practice': 59,
  'Couples':          94
};

function getZettleAccessToken() {
  const props = PropertiesService.getScriptProperties();
  const clientId = props.getProperty('ZETTLE_CLIENT_ID');
  const apiKey   = props.getProperty('ZETTLE_API_KEY');
  if (!clientId || !apiKey) throw new Error('Missing ZETTLE_CLIENT_ID or ZETTLE_API_KEY in Script Properties');

  const resp = UrlFetchApp.fetch('https://oauth.zettle.com/token', {
    method: 'post',
    contentType: 'application/x-www-form-urlencoded',
    payload: {
      grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer',
      client_id: clientId,
      assertion: apiKey
    },
    muteHttpExceptions: true
  });
  if (resp.getResponseCode() !== 200) {
    throw new Error('Zettle token request failed: ' + resp.getResponseCode() + ' ' + resp.getContentText().slice(0, 300));
  }
  const data = JSON.parse(resp.getContentText());
  return data.access_token;
}

// Fetches recent Zettle purchases (last 3 days is plenty for same-week matching)
function fetchRecentZettlePurchases(accessToken) {
  const startDate = Utilities.formatDate(
    new Date(Date.now() - 3 * 24 * 60 * 60 * 1000),
    'UTC', "yyyy-MM-dd'T'HH:mm:ss"
  );
  const resp = UrlFetchApp.fetch(
    'https://purchase.izettle.com/purchases/v2?limit=200&descending=true&startDate=' + encodeURIComponent(startDate),
    {
      method: 'get',
      headers: { 'Authorization': 'Bearer ' + accessToken },
      muteHttpExceptions: true
    }
  );
  if (resp.getResponseCode() !== 200) {
    throw new Error('Zettle purchase fetch failed: ' + resp.getResponseCode() + ' ' + resp.getContentText().slice(0, 300));
  }
  return JSON.parse(resp.getContentText()).purchases || [];
}

// ── Zettle payment poller ────────────────────────────────────────────────
// Run on a time-driven trigger every 10-15 minutes (trigger function name
// stays "checkZettlePayments", so the existing trigger keeps working).
//
// Design: every slow or hang-prone step (Zettle API calls, Gmail sends)
// happens WITHOUT the script lock. The lock is only held for the brief
// fresh-read -> update -> write step, so the app stays responsive for
// everyone even if Google or Zettle stalls for half an hour.
function checkZettlePayments() {
  // Run guard: never let two runs overlap (e.g. if one hangs for 30 min).
  // Self-expires after 30 min in case a run is killed mid-way.
  var cache = CacheService.getScriptCache();
  if (cache.get('zettle_run_active')) {
    Logger.log('Previous checkZettlePayments run still active - skipping this run.');
    return;
  }
  cache.put('zettle_run_active', '1', 1800);
  try {
    checkZettlePaymentsInner_();
  } finally {
    cache.remove('zettle_run_active');
  }

  // Only surface an error (and a Google failure email) if Zettle has been
  // unreachable for 3+ runs in a row - one-off blips stay quiet.
  var failCount = parseInt(PropertiesService.getScriptProperties().getProperty('zettle_fail_count') || '0', 10);
  if (failCount >= 3) {
    throw new Error('Zettle has been unreachable for ' + failCount + ' runs in a row - check the Executions log.');
  }
}

function checkZettlePaymentsInner_() {
  var props = PropertiesService.getScriptProperties();

  // ── 1. Snapshot read (no lock) ───────────────────────────────────────
  var snapshot = readRecord();
  var allZoom = snapshot.zoomBookings || [];
  var awaiting = allZoom.filter(function (b) {
    return b.isZoom && b.paymentStatus === 'awaiting';
  });
  if (!awaiting.length) {
    props.deleteProperty('zettle_fail_count');
    Logger.log('No bookings awaiting payment.');
    return;
  }

  // Purchases already linked to a paid booking can never match again.
  var claimed = {};
  allZoom.forEach(function (b) {
    if (b.zettlePurchaseUuid) claimed[b.zettlePurchaseUuid] = true;
  });

  // ── 2. Fetch Zettle purchases (no lock) ──────────────────────────────
  var purchases = null;
  if (awaiting.some(function (b) { return b.expectedAmount; })) {
    try {
      var token = getZettleAccessTokenCached();
      purchases = fetchRecentZettlePurchases(token);
      props.deleteProperty('zettle_fail_count');
    } catch (e) {
      var fails = parseInt(props.getProperty('zettle_fail_count') || '0', 10) + 1;
      props.setProperty('zettle_fail_count', String(fails));
      Logger.log('Zettle fetch failed (' + fails + ' in a row): ' + e.message);
      // If Zettle rejected the token, drop it so the next run fetches a fresh one
      if (/\b401\b/.test(e.message)) CacheService.getScriptCache().remove('zettle_access_token');
      // Carry on - chase reminders don't need Zettle.
    }
  }

  // ── 3. Work out what needs doing (no lock) ───────────────────────────
  var paidMatches = {};  // bookingId -> purchase uuid
  var ambiguous = {};    // bookingId -> candidate list

  if (purchases) {
    var candidates = purchases.filter(function (p) { return !p.refund && p.amount > 0; });
    awaiting.forEach(function (b) {
      if (!b.expectedAmount) { Logger.log('Booking ' + b.id + ' has no expectedAmount, skipping'); return; }
      var expectedMinor = Math.round(b.expectedAmount * 100);
      // Zoom booking ids are creation timestamps - a payment can't predate
      // the booking (1h slack for clock differences).
      var createdMs = (typeof b.id === 'number' && b.id > 1600000000000) ? b.id : 0;

      var matches = candidates.filter(function (p) {
        var uuid = p.purchaseUUID1 || p.purchaseUUID;
        if (claimed[uuid] || p.amount !== expectedMinor) return false;
        if (createdMs && p.timestamp && new Date(p.timestamp).getTime() < createdMs - 3600000) return false;
        return true;
      });

      if (matches.length === 1) {
        var uuid = matches[0].purchaseUUID1 || matches[0].purchaseUUID;
        claimed[uuid] = true;
        paidMatches[b.id] = uuid;
      } else if (matches.length > 1) {
        ambiguous[b.id] = matches.map(function (p) {
          return { uuid: p.purchaseUUID1 || p.purchaseUUID, timestamp: p.timestamp, amount: p.amount };
        });
        Logger.log('Ambiguous payment match for booking ' + b.id + ' (' + matches.length + ' candidates)');
      }
    });
  }

  // Chase reminders: max 3, ~24h apart, 8am-8pm only
  var hour = parseInt(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'H'), 10);
  var withinSendingHours = hour >= 8 && hour < 20;
  var chaseDue = {}; // bookingId -> next chase number
  if (withinSendingHours) {
    awaiting.forEach(function (b) {
      if (paidMatches[b.id]) return; // just paid - no chase
      if (!b.paymentLinkSentAt || !b.paymentLink || !b.clientEmail) return;
      var count = b.chaseCount || 0;
      if (count >= 3) return;
      var last = b.lastChaseSentAt || b.paymentLinkSentAt;
      if ((Date.now() - new Date(last).getTime()) / 3600000 < 24) return;
      chaseDue[b.id] = count + 1;
    });
  }

  if (!Object.keys(paidMatches).length && !Object.keys(ambiguous).length && !Object.keys(chaseDue).length) {
    Logger.log('Nothing to update this run.');
    return;
  }

  // ── 4. Commit: brief lock, fresh read, re-check, write ───────────────
  // Nothing is emailed until this succeeds, so a busy lock simply means
  // the next run tries again - no duplicates, no lost updates.
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) {
    Logger.log('Lock busy - nothing committed or sent; next run will retry.');
    return;
  }
  var toConfirm = [];
  var toChase = [];
  try {
    var fresh = readRecord();
    var now = new Date().toISOString();
    (fresh.zoomBookings || []).forEach(function (b) {
      // Paid manually / edited / deleted since the snapshot? Leave it alone.
      if (!b.isZoom || b.paymentStatus !== 'awaiting') return;

      if (paidMatches[b.id]) {
        b.paymentStatus = 'paid';
        b.paidAt = now;
        b.zettlePurchaseUuid = paidMatches[b.id];
        delete b.paymentAmbiguous;
        delete b.paymentCandidates;
        if (b.clientEmail) {
          b.confirmationSentAt = now;
          toConfirm.push(JSON.parse(JSON.stringify(b)));
        } else {
          Logger.log('No clientEmail on booking ' + b.id + ', cannot auto-send confirmation');
        }
        return;
      }

      if (ambiguous[b.id]) {
        b.paymentAmbiguous = true;
        b.paymentCandidates = ambiguous[b.id];
      }

      // Only chase if nothing else has changed the chase count meanwhile
      if (chaseDue[b.id] && (b.chaseCount || 0) === chaseDue[b.id] - 1) {
        var prevLast = b.lastChaseSentAt || null;
        b.chaseCount = chaseDue[b.id];
        b.lastChaseSentAt = now;
        if (b.chaseCount >= 3) b.paymentChaseExhausted = true;
        toChase.push({ booking: JSON.parse(JSON.stringify(b)), number: b.chaseCount, prevLast: prevLast });
      }
    });
    writeRecord(trimRecord(fresh));
  } finally {
    lock.releaseLock();
  }

  // ── 5. Send emails (no lock) ─────────────────────────────────────────
  var failures = {}; // bookingId -> details
  toConfirm.forEach(function (b) {
    try {
      sendZoomConfirmationEmailInternal(b);
      Logger.log('Matched payment for booking ' + b.id + ' -> purchase ' + b.zettlePurchaseUuid + '; confirmation sent');
    } catch (e) {
      failures[b.id] = { confirmationError: e.message };
      Logger.log('Confirmation email failed for booking ' + b.id + ': ' + e.message);
    }
  });

  toChase.forEach(function (c) {
    var b = c.booking;
    try {
      sendPaymentRequestEmailInternal({
        to: b.clientEmail,
        firstName: b.payerFirstName ||
          ((b.couples && b.client1 && b.client2)
            ? b.client1.split(' ')[0] + ' and ' + b.client2.split(' ')[0]
            : (b.note || b.client1 || '').split(' ')[0]) || 'there',
        who: b.who,
        date: Utilities.formatDate(new Date(b.date + 'T12:00:00'), Session.getScriptTimeZone(), 'EEE d MMM yyyy'),
        start: b.start,
        paymentLink: b.paymentLink,
        amount: b.expectedAmount,
        mobile: props.getProperty('tm_mobile_' + b.who) || '07498218609',
        reminderNumber: c.number
      });
      Logger.log('Sent chase reminder ' + c.number + '/3 for booking ' + b.id);
    } catch (e) {
      failures[b.id] = failures[b.id] || {};
      failures[b.id].chaseError = e.message;
      failures[b.id].chaseNumber = c.number;
      failures[b.id].prevLast = c.prevLast;
      Logger.log('Chase reminder failed for booking ' + b.id + ': ' + e.message);
    }
  });

  // ── 6. Roll back anything whose email didn't go (brief lock) ─────────
  // So a failed chase is retried next run, and a failed confirmation is
  // visible on the booking rather than wrongly marked as sent.
  if (Object.keys(failures).length) {
    if (lock.tryLock(20000)) {
      try {
        var rec = readRecord();
        (rec.zoomBookings || []).forEach(function (b) {
          var f = failures[b.id];
          if (!f) return;
          if (f.confirmationError) {
            delete b.confirmationSentAt;
            b.confirmationError = f.confirmationError;
          }
          if (f.chaseError && b.chaseCount === f.chaseNumber) {
            b.chaseCount = f.chaseNumber - 1;
            if (f.prevLast) b.lastChaseSentAt = f.prevLast; else delete b.lastChaseSentAt;
            delete b.paymentChaseExhausted;
          }
        });
        writeRecord(trimRecord(rec));
      } finally {
        lock.releaseLock();
      }
    } else {
      Logger.log('Could not record email failures (lock busy): ' + JSON.stringify(failures));
    }
  }
}


// Shared confirmation-email sender, usable both from the createZoom action
// (invoice-later categories, sent immediately) and from checkZettlePayments
// (prepay categories, sent once payment is matched).
// Sends one Zoom reminder (SMS and/or email) to one person.
function sendZoomReminderTo_(b, first, phone, email, d, joinUrl, tmUser, tmKey, tmMobile) {
    if (phone && smsAllowed_(phone)) {
        const smsText = 'Note: Hi ' + first + ', your Zoom session with ' + b.who + ' is on ' + d + ' at ' + b.start +
            '. Join: ' + joinUrl + '. Call ' + tmMobile + ' to cancel. STOP ends reminders.';
        const smsR = UrlFetchApp.fetch(TM + '/messages', {
            method: 'POST', headers: { 'X-TM-Username': tmUser, 'X-TM-Key': tmKey },
            contentType: 'application/x-www-form-urlencoded',
            payload: { text: smsText, phones: phone }, muteHttpExceptions: true
        });
        Logger.log('Zoom SMS HTTP ' + smsR.getResponseCode() + ' to ' + first);
    }
    if (email) {
        var NL2 = '\n';
        const subject = 'Reminder: Zoom session with ' + b.who + ' on ' + d;
        const body2 = 'Hi ' + first + ',' + NL2 + NL2 +
            'This is a reminder that your Zoom session with ' + b.who + ' is on ' + d + ' at ' + b.start + '.' + NL2 + NL2 +
            'Join here: ' + joinUrl + NL2 + NL2 +
            'To cancel call ' + tmMobile + '.' + NL2 + NL2 +
            'Kind regards,' + NL2 + b.who;
        try { GmailApp.sendEmail(email, subject, body2); Logger.log('Zoom email sent to ' + email); }
        catch (ge) { Logger.log('Email error: ' + ge.message); }
    }
}

// Sends the Zoom confirmation email to the booking's client email and, for
// household bookings, to every adult in the household who has an email.
function sendZoomConfirmationEmailInternal(b) {
  var recipients = [];
  var seen = {};
  function addRecipient(email, first) {
    var k = String(email || '').trim().toLowerCase();
    if (!k || seen[k]) return;
    seen[k] = true;
    recipients.push({ email: String(email).trim(), firstName: first || 'there' });
  }
  var members = [];
  if (b.householdRef) {
    var props = PropertiesService.getScriptProperties();
    var tmUser = props.getProperty('tm_user_' + b.who) || '';
    var tmKey = props.getProperty('tm_key_' + b.who) || '';
    try {
      members = findHouseholdContacts_(b.householdRef, tmUser, tmKey);
    } catch (err) { Logger.log('Household confirmation lookup failed: ' + err.message); }
  }
  // The booking's own email address is greeted by its owner: the household
  // member with that address, else the recorded payer, else both partners of a
  // couple — never just whoever happens to be named first on the booking.
  var wantEmail = String(b.clientEmail || '').trim().toLowerCase();
  var owner = members.find(function (m) { return String(m.email || '').trim().toLowerCase() === wantEmail; });
  var ownerFirst = (owner && owner.firstName) || b.payerFirstName ||
    ((b.couples && b.client1 && b.client2)
      ? b.client1.split(' ')[0] + ' and ' + b.client2.split(' ')[0]
      : (b.note || '').split(' ')[0]);
  addRecipient(b.clientEmail, ownerFirst);
  members.forEach(function (p) { addRecipient(p.email, p.firstName); });
  if (!recipients.length) throw new Error('No email address for confirmation');
  recipients.forEach(function (r) { sendZoomConfirmationEmailTo_(b, r.email, r.firstName); });
}

function sendZoomConfirmationEmailTo_(b, toEmail, firstName) {
  var d = Utilities.formatDate(new Date(b.date + 'T12:00:00'), Session.getScriptTimeZone(), 'EEE d MMM yyyy');
  var joinUrl = b.zoomShortUrl || b.zoomJoinUrl;
  var tmMobile = PropertiesService.getScriptProperties().getProperty('tm_mobile_' + b.who) || '07498218609';

  var subject = 'Your Zoom session with ' + b.who + ' is confirmed';
  var html =
    '<div style="font-family:Arial,sans-serif;max-width:560px;margin:0 auto;color:#1A1814;">' +
    '<div style="background:#1A1814;padding:24px 28px;border-radius:8px 8px 0 0;">' +
    '<h2 style="color:#fff;margin:0;font-size:18px;">📹 Zoom Session Confirmed</h2>' +
    '</div>' +
    '<div style="background:#f9f8f6;padding:28px;border-radius:0 0 8px 8px;border:1px solid #E5E0D8;border-top:none;">' +
    '<p style="margin:0 0 8px;">Hi ' + firstName + ',</p>' +
    '<p style="margin:0 0 20px;">Your Zoom session with <strong>' + b.who + '</strong> is confirmed for:</p>' +
    '<div style="background:#fff;border:1px solid #E5E0D8;border-radius:8px;padding:16px 20px;margin-bottom:20px;">' +
    '<div style="font-size:20px;font-weight:bold;color:#1A1814;">' + d + '</div>' +
    '<div style="font-size:16px;color:#5C564E;margin-top:4px;">at ' + b.start + '</div>' +
    '</div>' +
    '<div style="background:#FFF8E7;border:1px solid #C9A84C;border-radius:8px;padding:14px 18px;margin-bottom:20px;">' +
    '<p style="margin:0;font-size:14px;color:#6B4C00;">⏰ <strong>Please join 5 minutes early</strong> so we can test your audio, microphone and speaker before we begin.</p>' +
    '</div>' +
    '<p style="margin:0 0 8px;font-size:14px;color:#5C564E;">Join the meeting here:</p>' +
    '<a href="' + joinUrl + '" style="display:inline-block;background:#1A1814;color:#fff;text-decoration:none;padding:12px 24px;border-radius:8px;font-weight:bold;font-size:14px;margin-bottom:20px;">Join Zoom Meeting</a>' +
    '<p style="margin:0 0 20px;font-size:13px;color:#8A8479;">Or copy this link: <a href="' + joinUrl + '" style="color:#1A1814;">' + joinUrl + '</a></p>' +
    '<hr style="border:none;border-top:1px solid #E5E0D8;margin:20px 0;">' +
    '<p style="margin:0;font-size:13px;color:#8A8479;">If you need to cancel please call <strong>' + tmMobile + '</strong>.</p>' +
    '<p style="margin:16px 0 0;font-size:14px;">Kind regards,<br><strong>' + b.who + '</strong></p>' +
    '</div>' +
    '</div>';
  var plain =
    'Hi ' + firstName + ',\n\n' +
    'Your Zoom session with ' + b.who + ' is confirmed for ' + d + ' at ' + b.start + '.\n\n' +
    'Please join 5 minutes early so we can test your audio, microphone and speaker before we begin.\n\n' +
    'Join the meeting here:\n' + joinUrl + '\n\n' +
    'If you need to cancel please call ' + tmMobile + '.\n\n' +
    'Kind regards,\n' + b.who;

  GmailApp.sendEmail(toEmail, subject, plain, { htmlBody: html });
}

// Shared HTML/plain-text builder for the payment-request email, used both
// by the manual "Send payment link" action (sendPaymentLinkEmail, inside
// doGetInner) and by the automated chase reminders in checkZettlePayments.
// Must live at the TOP LEVEL (not nested inside doGetInner) — otherwise it
// is out of scope for checkZettlePayments, which runs as its own top-level
// function from the time-driven trigger, not through doGetInner at all.
// reminderNumber: 0 = initial request, 1-3 = chase reminders (wording
// escalates slightly).
// ── Payment receipts ─────────────────────────────────────────────────────
// Fields only the server sets on Zoom bookings — see saveSettings merge.
const SERVER_OWNED_ZOOM_FIELDS = [
  'paymentStatus', 'paidAt', 'zettlePurchaseUuid', 'manualPaymentOverride',
  'confirmationSentAt', 'paymentLink', 'paymentLinkSentAt', 'chaseCount',
  'lastChaseSentAt', 'paymentChaseExhausted', 'receiptSentAt', 'receiptSentVia'
];

function normaliseReceiptMethod_(m) {
  m = String(m || 'none').toLowerCase();
  return ['none', 'email', 'sms', 'both'].indexOf(m) > -1 ? m : 'none';
}

// Sends a payment receipt by email, SMS or both, according to
// b.receiptMethod. Must be called inside the script lock with the record
// that is about to be written, so the receiptSentAt flag and the comms-log
// entries are saved in the same write.
// SMS uses the practitioner's TextMagic credentials from Script
// Properties (the same ones dailyReminders uses — see setCredentials).
// Returns { email, phone, errors } or null if no receipt was requested.
function sendPaymentReceiptInternal(b, record) {
  var method = normaliseReceiptMethod_(b.receiptMethod);
  if (method === 'none') return null;

  var props = PropertiesService.getScriptProperties();
  var tz = Session.getScriptTimeZone();
  var tmMobile = props.getProperty('tm_mobile_' + b.who) || '07498218609';
  var clientName = b.client1 || b.note || '';
  var displayName = b.note || clientName;   // full booking name, e.g. both partners
  // The receipt goes to whoever paid: the household member whose email address
  // the payment request was sent to (their email and mobile, their first name).
  var payer = null;
  if (b.householdRef && b.clientEmail) {
    try {
      var rUser = props.getProperty('tm_user_' + b.who) || '';
      var rKey = props.getProperty('tm_key_' + b.who) || '';
      var wantEmail = String(b.clientEmail).trim().toLowerCase();
      payer = findHouseholdContacts_(b.householdRef, rUser, rKey).find(function (m) {
        return String(m.email || '').trim().toLowerCase() === wantEmail;
      }) || null;
    } catch (err) { Logger.log('Receipt payer lookup failed: ' + err.message); }
  }
  if (payer && payer.name) clientName = payer.name;
  var firstName = (payer && payer.firstName) || b.payerFirstName || clientName.split(' ')[0] || 'there';
  var sessionDate = Utilities.formatDate(new Date(b.date + 'T12:00:00'), tz, 'EEE d MMM yyyy');
  var paidDate = Utilities.formatDate(new Date(b.paidAt || new Date()), tz, 'd MMM yyyy');
  var amount = '£' + Number(b.expectedAmount || 0).toFixed(2);
  var category = b.category ? ' (' + b.category + ')' : '';

  var result = { email: '', phone: '', errors: [] };

  // ── Email ──
  if (method === 'email' || method === 'both') {
    if (!b.clientEmail) {
      result.errors.push('no client email');
    } else {
      try {
        var subject = 'Receipt: payment for your session with ' + b.who;
        var html =
          '<div style="font-family:Arial,sans-serif;max-width:560px;margin:0 auto;color:#1A1814;">' +
          '<div style="background:#1A1814;padding:24px 28px;border-radius:8px 8px 0 0;">' +
          '<h2 style="color:#fff;margin:0;font-size:18px;">🧾 Payment Receipt</h2>' +
          '</div>' +
          '<div style="background:#f9f8f6;padding:28px;border-radius:0 0 8px 8px;border:1px solid #E5E0D8;border-top:none;">' +
          '<p style="margin:0 0 8px;">Hi ' + firstName + ',</p>' +
          '<p style="margin:0 0 20px;">Thank you — your payment has been received. Please keep this email as your receipt.</p>' +
          '<table style="width:100%;border-collapse:collapse;background:#fff;border:1px solid #E5E0D8;border-radius:8px;font-size:14px;">' +
          '<tr><td style="padding:10px 16px;color:#8A8479;">Client</td><td style="padding:10px 16px;text-align:right;">' + displayName + '</td></tr>' +
          '<tr><td style="padding:10px 16px;color:#8A8479;border-top:1px solid #F0EDE8;">Session</td><td style="padding:10px 16px;text-align:right;border-top:1px solid #F0EDE8;">Zoom session with ' + b.who + category + '</td></tr>' +
          '<tr><td style="padding:10px 16px;color:#8A8479;border-top:1px solid #F0EDE8;">Date &amp; time</td><td style="padding:10px 16px;text-align:right;border-top:1px solid #F0EDE8;">' + sessionDate + ' at ' + b.start + '</td></tr>' +
          '<tr><td style="padding:10px 16px;color:#8A8479;border-top:1px solid #F0EDE8;">Date paid</td><td style="padding:10px 16px;text-align:right;border-top:1px solid #F0EDE8;">' + paidDate + '</td></tr>' +
          '<tr><td style="padding:12px 16px;font-weight:bold;border-top:2px solid #1A1814;">Amount paid</td><td style="padding:12px 16px;text-align:right;font-weight:bold;border-top:2px solid #1A1814;">' + amount + '</td></tr>' +
          '</table>' +
          '<p style="margin:20px 0 0;font-size:13px;color:#8A8479;">If you have any questions please call <strong>' + tmMobile + '</strong>.</p>' +
          '<p style="margin:16px 0 0;font-size:14px;">Kind regards,<br><strong>' + b.who + '</strong></p>' +
          '</div></div>';
        var plain =
          'Hi ' + firstName + ',\n\n' +
          'Thank you — your payment has been received. Please keep this email as your receipt.\n\n' +
          'Client: ' + displayName + '\n' +
          'Session: Zoom session with ' + b.who + category + '\n' +
          'Date & time: ' + sessionDate + ' at ' + b.start + '\n' +
          'Date paid: ' + paidDate + '\n' +
          'Amount paid: ' + amount + '\n\n' +
          'If you have any questions please call ' + tmMobile + '.\n\n' +
          'Kind regards,\n' + b.who;
        GmailApp.sendEmail(b.clientEmail, subject, plain, { htmlBody: html });
        result.email = b.clientEmail;
      } catch (e) {
        result.errors.push('email failed: ' + e.message);
      }
    }
  }

  // ── SMS ──
  if (method === 'sms' || method === 'both') {
    var tmUser = props.getProperty('tm_user_' + b.who) || '';
    var tmKey = props.getProperty('tm_key_' + b.who) || '';
    if (!tmUser || !tmKey) {
      result.errors.push('no TextMagic credentials for ' + b.who);
    } else if (!clientName) {
      result.errors.push('no client name to look up');
    } else {
      try {
        var searchR = UrlFetchApp.fetch(TM + '/contacts/search?limit=5&page=1&query=' + encodeURIComponent(clientName), {
          method: 'GET', headers: { 'X-TM-Username': tmUser, 'X-TM-Key': tmKey }, muteHttpExceptions: true
        });
        var phone = (payer && payer.phone) || '';
        if (!phone && searchR.getResponseCode() === 200) {
          var contacts = JSON.parse(searchR.getContentText()).resources || [];
          var match = contacts.find(function (c) { return nameMatches(c, clientName); });
          if (match) phone = match.phone || '';
        }
        if (!phone) {
          result.errors.push('no mobile found in TextMagic for ' + clientName);
        } else if (!smsAllowed_(phone)) {
          result.errors.push('texts are switched off for ' + clientName);
        } else {
          var text = 'Hi ' + firstName + ', payment of ' + amount + ' received ' + paidDate +
            ' for your Zoom session with ' + b.who + ' on ' + sessionDate + ' at ' + b.start +
            '. Thank you - this is your receipt. STOP end reminders.';
          var sendR = UrlFetchApp.fetch(TM + '/messages', {
            method: 'POST', headers: { 'X-TM-Username': tmUser, 'X-TM-Key': tmKey },
            contentType: 'application/x-www-form-urlencoded',
            payload: { text: text, phones: phone }, muteHttpExceptions: true
          });
          if (sendR.getResponseCode() === 201) result.phone = phone;
          else result.errors.push('SMS failed: HTTP ' + sendR.getResponseCode());
        }
      } catch (e) {
        result.errors.push('SMS failed: ' + e.message);
      }
    }
  }

  var now = new Date().toISOString();
  if (result.email || result.phone) {
    b.receiptSentAt = now;
    b.receiptSentVia = [result.email ? 'Email' : '', result.phone ? 'SMS' : ''].filter(Boolean).join(' + ');
  }
  if (result.errors.length) b.receiptError = result.errors.join('; ');
  else delete b.receiptError;

  // Comms log entries (shown in the Reminders tab)
  if (record) {
    if (!record.smsLog) record.smsLog = [];
    var base = { who: b.who, date: b.date, start: b.start, clientName: clientName, sentAt: now, auto: true, type: 'receipt' };
    if (result.phone) record.smsLog.unshift(Object.assign({ id: Date.now(), phone: result.phone, emailAddr: '' }, base));
    if (result.email) record.smsLog.unshift(Object.assign({ id: Date.now() + 1, phone: '', emailAddr: result.email }, base));
  }

  Logger.log('Receipt for booking ' + b.id + ': ' + (b.receiptSentVia || 'not sent') +
    (result.errors.length ? ' | ' + result.errors.join('; ') : ''));
  return result;
}

function sendPaymentRequestEmailInternal(p) {
  const isChase = p.reminderNumber > 0;
  const subject = isChase
    ? 'Reminder '+p.reminderNumber+' of 3: payment still required for your session with '+p.who
    : 'Payment required for your session with '+p.who;
  const intro = isChase
    ? 'This is a reminder ('+p.reminderNumber+' of 3) that we still haven\'t received payment for your session with <strong>'+p.who+'</strong> on <strong>'+p.date+' at '+p.start+'</strong>'+(p.amount?' (£'+p.amount+')':'')+'. Please complete payment using the link below — your Zoom joining details will follow as soon as payment is received.'
    : 'To confirm your session with <strong>'+p.who+'</strong> on <strong>'+p.date+' at '+p.start+'</strong>'+(p.amount?' (£'+p.amount+')':'')+', please complete payment using the link below. Your Zoom joining details will follow as soon as payment is received.';
  const introPlain = isChase
    ? 'This is a reminder ('+p.reminderNumber+' of 3) that we still haven\'t received payment for your session with '+p.who+' on '+p.date+' at '+p.start+(p.amount?' (£'+p.amount+')':'')+'. Please complete payment using the link below.'
    : 'To confirm your session with '+p.who+' on '+p.date+' at '+p.start+(p.amount?' (£'+p.amount+')':'')+', please complete payment using the link below. Your Zoom joining details will follow as soon as payment is received.';
  const html =
    '<div style="font-family:Arial,sans-serif;max-width:560px;margin:0 auto;color:#1A1814;">'+
    '<div style="background:#1A1814;padding:24px 28px;border-radius:8px 8px 0 0;">'+
    '<h2 style="color:#fff;margin:0;font-size:18px;">'+(isChase?'⏰ Payment Reminder':'💳 Payment Required')+'</h2>'+
    '</div>'+
    '<div style="background:#f9f8f6;padding:28px;border-radius:0 0 8px 8px;border:1px solid #E5E0D8;border-top:none;">'+
    '<p style="margin:0 0 8px;">Hi '+p.firstName+',</p>'+
    '<p style="margin:0 0 20px;">'+intro+'</p>'+
    '<a href="'+p.paymentLink+'" style="display:inline-block;background:#1A1814;color:#fff;text-decoration:none;padding:12px 24px;border-radius:8px;font-weight:bold;font-size:14px;margin-bottom:20px;">Pay now</a>'+
    '<p style="margin:0 0 20px;font-size:13px;color:#8A8479;">Or copy this link: <a href="'+p.paymentLink+'" style="color:#1A1814;">'+p.paymentLink+'</a></p>'+
    '<hr style="border:none;border-top:1px solid #E5E0D8;margin:20px 0;">'+
    '<p style="margin:0;font-size:13px;color:#8A8479;">If you need to cancel please call <strong>'+p.mobile+'</strong> — please note cancellations within 24 hours of the appointment are non-refundable.</p>'+
    '<p style="margin:16px 0 0;font-size:14px;">Kind regards,<br><strong>'+p.who+'</strong></p>'+
    '</div>'+
    '</div>';
  const plain =
    'Hi '+p.firstName+',\n\n'+
    introPlain+'\n\n'+
    p.paymentLink+'\n\n'+
    'If you need to cancel please call '+p.mobile+' — please note cancellations within 24 hours of the appointment are non-refundable.\n\n'+
    'Kind regards,\n'+p.who;
  GmailApp.sendEmail(p.to, subject, plain, {htmlBody: html});
}

// ── Zoom helpers ─────────────────────────────────────────────────────────
function setZoomCredentials(name, accountId, clientId, clientSecret) {
    const props = PropertiesService.getScriptProperties();
    props.setProperty('zoom_account_' + name, accountId);
    props.setProperty('zoom_client_' + name, clientId);
    props.setProperty('zoom_secret_' + name, clientSecret);
    Logger.log('Zoom credentials saved for ' + name);
}

function setZoomEmail(name, email) {
    const props = PropertiesService.getScriptProperties();
    props.setProperty('zoom_email_' + name, email);
    Logger.log('Zoom email saved for ' + name + ': ' + email);
}

function setBitlyToken(name, token) {
    const props = PropertiesService.getScriptProperties();
    props.setProperty('bitly_token_' + name, token);
    Logger.log('Bitly token saved for ' + name);
}

function formatZoomDateTime(date, startTime) {
    var parts = date.split('-');
    var timeParts = startTime.split(':');
    return parts[0] + '-' + ('0' + parts[1]).slice(-2) + '-' + ('0' + parts[2]).slice(-2) + 'T' +
        ('0' + parseInt(timeParts[0])).slice(-2) + ':' + ('0' + parseInt(timeParts[1])).slice(-2) + ':00';
}

function getZoomToken(name) {
    const props = PropertiesService.getScriptProperties();
    const accountId = props.getProperty('zoom_account_' + name) || '';
    const clientId = props.getProperty('zoom_client_' + name) || '';
    const clientSecret = props.getProperty('zoom_secret_' + name) || '';
    if (!accountId || !clientId || !clientSecret) throw new Error('No Zoom credentials for ' + name);
    const encoded = Utilities.base64Encode(clientId + ':' + clientSecret);
    const r = UrlFetchApp.fetch(
        'https://zoom.us/oauth/token?grant_type=account_credentials&account_id=' + accountId,
        { method: 'POST', headers: { 'Authorization': 'Basic ' + encoded }, muteHttpExceptions: true }
    );
    if (r.getResponseCode() !== 200) throw new Error('Zoom token failed: ' + r.getContentText());
    return JSON.parse(r.getContentText()).access_token;
}

function shortenUrl(name, longUrl) {
    const props = PropertiesService.getScriptProperties();
    const token = props.getProperty('bitly_token_' + name) || '';
    if (!token) return longUrl;
    try {
        const r = UrlFetchApp.fetch('https://api-ssl.bitly.com/v4/shorten', {
            method: 'POST',
            headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
            payload: JSON.stringify({ long_url: longUrl }),
            muteHttpExceptions: true
        });
        if (r.getResponseCode() === 200 || r.getResponseCode() === 201) {
            return JSON.parse(r.getContentText()).link || longUrl;
        }
    } catch (e) { Logger.log('Bitly error: ' + e.message); }
    return longUrl;
}

function createZoomMeeting(name, topic, date, startTime, durationMins) {
    const token = getZoomToken(name);
    const dt = formatZoomDateTime(date, startTime);
    const payload = {
        topic: topic, type: 2,
        start_time: dt, duration: durationMins,
        timezone: 'Europe/London',
        settings: { host_video: true, participant_video: true, waiting_room: true, auto_recording: 'none' }
    };
    const props2 = PropertiesService.getScriptProperties();
    const userEmail = props2.getProperty('zoom_email_' + name) || 'me';
    const r = UrlFetchApp.fetch('https://api.zoom.us/v2/users/' + userEmail + '/meetings', {
        method: 'POST',
        headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
    });
    const code = r.getResponseCode();
    if (code !== 201) throw new Error('Zoom creation failed (' + code + '): ' + r.getContentText());
    const meeting = JSON.parse(r.getContentText());
    const shortUrl = shortenUrl(name, meeting.join_url);
    return {
        meetingId: meeting.id,
        joinUrl: meeting.join_url,
        shortUrl: shortUrl,
        password: meeting.password || '',
        startUrl: meeting.start_url
    };
}

function updateZoomMeeting(name, meetingId, topic, date, startTime, durationMins) {
    const token = getZoomToken(name);
    const payload = {
        start_time: formatZoomDateTime(date, startTime),
        duration: durationMins,
        timezone: 'Europe/London'
    };
    if (topic) payload.topic = topic;
    const r = UrlFetchApp.fetch('https://api.zoom.us/v2/meetings/' + meetingId, {
        method: 'PATCH',
        headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
    });
    const code = r.getResponseCode();
    if (code !== 204 && code !== 200) throw new Error('Zoom update failed (' + code + '): ' + r.getContentText());
    Logger.log('Zoom meeting ' + meetingId + ' updated');
}

function deleteZoomMeeting(name, meetingId) {
    try {
        const token = getZoomToken(name);
        UrlFetchApp.fetch('https://api.zoom.us/v2/meetings/' + meetingId, {
            method: 'DELETE', headers: { 'Authorization': 'Bearer ' + token }, muteHttpExceptions: true
        });
        Logger.log('Zoom meeting ' + meetingId + ' deleted');
    } catch (e) { Logger.log('Zoom delete error: ' + e.message); }
}

// ── Credentials ──────────────────────────────────────────────────────────
function setCredentials(name, tmUser, tmKey, mobileNumber) {
    const props = PropertiesService.getScriptProperties();
    props.setProperty('tm_user_' + name, tmUser);
    props.setProperty('tm_key_' + name, tmKey);
    props.setProperty('tm_mobile_' + name, mobileNumber);
    Logger.log('Credentials saved for ' + name);
}

// ── Keep alive ───────────────────────────────────────────────────────────
function keepAlive() {
    getSheet();
}

// ── Manual trim ──────────────────────────────────────────────────────────
function trimSheetData() {
    var record = readRecord();
    const beforeBookings = (record.bookings || []).length;
    const beforeZoom = (record.zoomBookings || []).length;
    record = trimRecord(record);
    Logger.log('Bookings: ' + beforeBookings + ' -> ' + (record.bookings || []).length);
    Logger.log('Zoom bookings: ' + beforeZoom + ' -> ' + (record.zoomBookings || []).length);
    const json = JSON.stringify(record);
    Logger.log('New total size: ' + json.length + ' chars (now split across cells, no longer capped at 50,000)');
    writeRecord(record);
    Logger.log('Done');
}

// ── Test helpers ─────────────────────────────────────────────────────────
function testDailyReminders() {
    Logger.log('=== Testing dailyReminders ===');
    dailyReminders();
    Logger.log('=== Done ===');
}

function testZoom() {
    try {
        const token = getZoomToken('Rosswell');
        Logger.log('Zoom token: ' + token.substring(0, 20) + '...');
        const meeting = createZoomMeeting('Rosswell', 'Test Meeting',
            Utilities.formatDate(new Date(), 'Europe/London', 'yyyy-MM-dd'), '09:00', 30);
        Logger.log('Test meeting: ' + meeting.joinUrl);
    } catch (e) { Logger.log('Error: ' + e.message); }
}

function debugNameMatch() {
    const props = PropertiesService.getScriptProperties();
    const tmUser = props.getProperty('tm_user_Rosswell') || '';
    const tmKey = props.getProperty('tm_key_Rosswell') || '';
    const names = ['Vanessa Loubier', 'Heather Walker', 'Maggie Lomax'];
    names.forEach(function (clientName) {
        const r = UrlFetchApp.fetch(
            TM + '/contacts/search?limit=5&page=1&query=' + encodeURIComponent(clientName),
            { method: 'GET', headers: { 'X-TM-Username': tmUser, 'X-TM-Key': tmKey }, muteHttpExceptions: true }
        );
        Logger.log('HTTP ' + r.getResponseCode() + ' for: "' + clientName + '"');
        Logger.log(r.getContentText());
    });
}
function testInvoiceFilter() {
  const all = getAllBookings_();
  Logger.log('Total bookings: ' + all.length);
  Logger.log('Sample booking: ' + JSON.stringify(all[0]));
  Logger.log('Helen bookings (any month): ' + JSON.stringify(all.filter(function(b){ return b.practitioner === 'Helen'; }).slice(0,3)));
  const julyHelen = getBookingsForInvoice('Helen', 2026, 7, 'All', 'All');
  Logger.log('July 2026 Helen via getBookingsForInvoice: ' + julyHelen.length);
}
