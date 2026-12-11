/**
 * Ride-EZ test add-on for Google Calendar.
 * Test build: offices, vehicles and previous trips are demo data, and Fleet approval is not connected.
 * Google only lets an add-on change an event after it has been saved, so Ride-EZ works on saved events.
 */

var ICON = 'https://kikorangee.github.io/rideez-demo/addin/assets/icon-128.png';
var SITES = [
  {id: 'ell', name: 'Ellerslie office', address: 'Ellerslie, Auckland 1051'},
  {id: 'man', name: 'Manukau office', address: 'Manukau City, Auckland 2104'},
  {id: 'ham', name: 'Hamilton Central office', address: 'Hamilton Central, Hamilton 3204'},
  {id: 'ham2', name: 'Hamilton West office', address: 'Hamilton West, Hamilton 3204'},
  {id: 'hame', name: 'Hamilton East office', address: 'Hamilton East, Hamilton 3216'}
];
var VEHICLES = [
  {name: 'Toyota Yaris Cross', rego: 'ZKR482'},
  {name: 'Toyota Yaris', rego: 'ZHT209'}
];
var PURPOSES = ['Client home visit', 'Partner agency meeting', 'Training', 'Whānau hui', 'Site inspection', 'Other'];
var MY_COST_CENTRE = 'Client Services'; // set by the fleet administrator in the Ride-EZ admin portal; drivers cannot change it
var SAMPLE_TRIPS = [
  {purpose: 'Client home visit', site: 'ham2', drop: 'ham2'},
  {purpose: 'Partner agency meeting', site: 'ham2', drop: 'man'}
];
var RED = '11'; // Google Calendar colour "Tomato" (red)

/* ---------- helpers ---------- */
function siteName(id) { for (var i = 0; i < SITES.length; i++) if (SITES[i].id === id) return SITES[i].name; return id; }
function pad(n) { return (n < 10 ? '0' : '') + n; }
function tl(t) { var p = t.split(':'), h = +p[0]; return (h % 12 || 12) + ':' + p[1] + (h < 12 ? ' am' : ' pm'); }
function niceDate(ymd) { var p = ymd.split('-'); return Utilities.formatDate(new Date(Date.UTC(+p[0], +p[1] - 1, +p[2], 12)), 'UTC', 'dd/MM/yyyy'); }
function getBookings() { try { return JSON.parse(PropertiesService.getUserProperties().getProperty('bookings') || '[]').filter(function (b) { return !/NaN/.test(b.start + b.end) && !b.failed; }); } catch (x) { return []; } }
function saveBooking(b) { var list = getBookings(); list.unshift(b); PropertiesService.getUserProperties().setProperty('bookings', JSON.stringify(list.slice(0, 10))); }
function nextNo() { var p = PropertiesService.getUserProperties(); var n = +(p.getProperty('seq') || '349') + 1; p.setProperty('seq', String(n)); return n; }
function header(sub) { return CardService.newCardHeader().setTitle('Ride-EZ').setSubtitle(sub || 'Pool vehicle booking').setImageUrl(ICON); }
function text(t) { return CardService.newTextParagraph().setText(t); }
function input(e, f) { var fi = e.commonEventObject && e.commonEventObject.formInputs && e.commonEventObject.formInputs[f]; return fi || null; }
function str(e, f) { var fi = input(e, f); return fi && fi.stringInputs && fi.stringInputs.value ? fi.stringInputs.value[0] : ''; }
function param(e, k) { return (e.commonEventObject && e.commonEventObject.parameters && e.commonEventObject.parameters[k]) || ''; }
function ids(e) {
  var c = e.calendar || {};
  return {calendarId: c.calendarId || param(e, 'calendarId'), eventId: c.id || param(e, 'eventId')};
}

/* Reads the saved event through the Calendar API. Returns null if the event is not saved yet. */
function readEvent(e) {
  var k = ids(e);
  if (!k.calendarId || !k.eventId) return null;
  var ev = Calendar.Events.get(k.calendarId, k.eventId);
  var tz = Calendar.Calendars.get(k.calendarId).timeZone || Session.getScriptTimeZone();
  var out = {calendarId: k.calendarId, eventId: k.eventId, tz: tz, title: ev.summary || '', location: ev.location || '',
             description: ev.description || '', date: '', start: '', end: '', allDay: false,
             bookingNo: (ev.extendedProperties && ev.extendedProperties['private'] && ev.extendedProperties['private'].rideezNo) || ''};
  if (ev.start && ev.start.dateTime) {
    var s = new Date(ev.start.dateTime), en = new Date(ev.end.dateTime);
    out.date = Utilities.formatDate(s, tz, 'yyyy-MM-dd');
    out.start = Utilities.formatDate(s, tz, 'HH:mm');
    out.end = Utilities.formatDate(en, tz, 'HH:mm');
  } else if (ev.start && ev.start.date) {
    out.date = ev.start.date; out.allDay = true;
  }
  return out;
}

/* Booking from the Ride-EZ home: no event yet. Ride-EZ creates one in the main calendar. */
function newContext() {
  var tz = Calendar.Calendars.get('primary').timeZone || Session.getScriptTimeZone();
  var d = new Date(); d.setMinutes(0, 0, 0); d.setHours(d.getHours() + 1);
  var h = +Utilities.formatDate(d, tz, 'HH');
  if (h < 7 || h > 17) { d = new Date(d.getTime() + (h > 17 ? 24 : 0) * 3600000); h = 9; }
  var date = Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  return {calendarId: 'primary', eventId: '', tz: tz, title: '', location: '', description: '', date: date,
          start: pad(h) + ':00', end: pad(h + 1) + ':00', allDay: false, bookingNo: '', create: true};
}
function context(e) { return param(e, 'create') ? newContext() : readEvent(e); }

function eventSection(ev) {
  var when = ev.date ? niceDate(ev.date) + (ev.allDay ? ' · all day' : ' · ' + tl(ev.start) + ' – ' + tl(ev.end)) : 'Not set';
  return CardService.newCardSection().setHeader('This event')
    .addWidget(CardService.newDecoratedText().setTopLabel('Title').setText(ev.title || 'Untitled event').setWrapText(true))
    .addWidget(CardService.newDecoratedText().setTopLabel('When').setText(when).setWrapText(true))
    .addWidget(CardService.newDecoratedText().setTopLabel('Location').setText(ev.location || 'Not set').setWrapText(true));
}

function ctxParams(ev, extra) {
  var p = ev.create ? {create: '1'} : {calendarId: ev.calendarId, eventId: ev.eventId};
  for (var k in (extra || {})) p[k] = extra[k];
  return p;
}

/* ---------- side panel home (no event open) ---------- */
function onHomepage(e) {
  var sec = CardService.newCardSection()
    .addWidget(text('Book a pool vehicle. Ride-EZ adds the trip to your calendar for you.'))
    .addWidget(CardService.newButtonSet()
      .addButton(CardService.newTextButton().setText('New booking').setTextButtonStyle(CardService.TextButtonStyle.FILLED)
        .setOnClickAction(CardService.newAction().setFunctionName('showBooking').setParameters({create: '1'})))
      .addButton(CardService.newTextButton().setText('⚡ Turbo Book')
        .setOnClickAction(CardService.newAction().setFunctionName('showTurbo').setParameters({create: '1'}))))
    .addWidget(text('<font color="#6B767D">To book a car for an event you already have, open the saved event and click Ride-EZ.</font>'));
  var list = getBookings();
  var rec = CardService.newCardSection().setHeader('Your recent test bookings');
  if (!list.length) rec.addWidget(text('No bookings yet.'));
  list.slice(0, 5).forEach(function (b) {
    rec.addWidget(CardService.newDecoratedText().setTopLabel('#' + b.no + ' · ' + niceDate(b.date))
      .setText(b.vehicle + ' · ' + tl(b.start) + ' – ' + tl(b.end)).setBottomLabel(b.purpose + ' · from ' + siteName(b.site)).setWrapText(true));
  });
  return CardService.newCardBuilder().setHeader(header()).addSection(sec).addSection(rec)
    .addSection(CardService.newCardSection().addWidget(text('<font color="#6B767D">Test build: demo data. Fleet approval is not connected yet.</font>'))).build();
}

/* ---------- event opened ---------- */
function onEventOpen(e) {
  var ev = null, err = '';
  try { ev = readEvent(e); } catch (x) { err = x.message; }
  if (!ev) {
    var s = CardService.newCardSection();
    if (err) s.addWidget(text('Ride-EZ could not read this event: ' + err));
    else s.addWidget(text('<b>Save the event first, then open Ride-EZ again.</b><br>Google Calendar only lets add-ons update an event after it has been saved.<br><br>Or close this event and click Ride-EZ with no event open: <b>New booking</b> there creates the event for you.'));
    return CardService.newCardBuilder().setHeader(header()).addSection(s).build();
  }
  var card = CardService.newCardBuilder().setHeader(header()).addSection(eventSection(ev));
  if (ev.bookingNo) {
    var b = getBookings().filter(function (x) { return String(x.no) === String(ev.bookingNo); })[0];
    var bs = CardService.newCardSection().setHeader('Booking #' + ev.bookingNo + ' · awaiting Fleet approval');
    if (b) bs.addWidget(text(b.vehicle + '<br>Pick up ' + tl(b.start) + ' from ' + siteName(b.site) + ', return by ' + tl(b.end) + '<br>Purpose: ' + b.purpose + ' · ' + b.costCentre));
    else bs.addWidget(text('This event already has a Ride-EZ booking.'));
    card.addSection(bs);
  }
  if (ev.allDay) card.addSection(CardService.newCardSection().addWidget(text('This is an all-day event. You can still book, and choose the times on the next card.')));
  card.addSection(CardService.newCardSection()
    .addWidget(CardService.newButtonSet()
      .addButton(CardService.newTextButton().setText('New booking').setTextButtonStyle(CardService.TextButtonStyle.FILLED)
        .setOnClickAction(CardService.newAction().setFunctionName('showBooking').setParameters(ctxParams(ev))))
      .addButton(CardService.newTextButton().setText('⚡ Turbo Book')
        .setOnClickAction(CardService.newAction().setFunctionName('showTurbo').setParameters(ctxParams(ev))))));
  return card.build();
}

/* ---------- Turbo Book: previous trips ---------- */
function showTurbo(e) {
  var ev = context(e);
  var seen = {}, trips = [];
  getBookings().concat(SAMPLE_TRIPS).forEach(function (t) {
    var k = t.purpose + '|' + t.site + '|' + t.drop; if (!seen[k]) { seen[k] = 1; trips.push(t); }
  });
  var s = CardService.newCardSection().setHeader('Previous trips')
    .addWidget(text('Choose a trip. You only need to check the time.'));
  trips.slice(0, 6).forEach(function (t) {
    s.addWidget(CardService.newDecoratedText().setText(siteName(t.site) + ' → ' + (t.drop === t.site ? 'same place' : siteName(t.drop)))
      .setBottomLabel('Last purpose: ' + t.purpose).setWrapText(true)
      .setButton(CardService.newTextButton().setText('Use')
        .setOnClickAction(CardService.newAction().setFunctionName('showBooking').setParameters(ctxParams(ev, {purpose: t.purpose, site: t.site, drop: t.drop})))));
  });
  var card = CardService.newCardBuilder().setHeader(header('Turbo Book')).addSection(s).build();
  return CardService.newActionResponseBuilder().setNavigation(CardService.newNavigation().pushCard(card)).build();
}

/* ---------- New booking card ---------- */
function showBooking(e) {
  var ev = context(e);
  var purpose = param(e, 'purpose'), site = param(e, 'site') || 'ham2', drop = param(e, 'drop') || site;
  var d = (ev.date || Utilities.formatDate(new Date(), ev.tz, 'yyyy-MM-dd')).split('-');
  var st = (ev.start || '09:00').split(':'), en = (ev.end || '10:00').split(':');
  var sel = function (title, field, items, chosen) {
    var w = CardService.newSelectionInput().setType(CardService.SelectionInputType.DROPDOWN).setTitle(title).setFieldName(field);
    items.forEach(function (it) { w.addItem(it[0], it[1], it[1] === chosen); });
    return w;
  };
  var s = CardService.newCardSection();
  if (ev.create) s.addWidget(CardService.newTextInput().setTitle('Event title').setFieldName('title').setValue('Pool vehicle trip'));
  s.addWidget(sel('Purpose of trip', 'purpose', [['Choose a purpose', '']].concat(PURPOSES.map(function (p) { return [p, p]; })), purpose))
    .addWidget(sel('Pick up from', 'site', SITES.map(function (x) { return [x.name, x.id]; }), site))
    .addWidget(sel('Drop off', 'drop', SITES.map(function (x) { return [x.id === site ? 'Same as pick-up' : x.name, x.id]; }), drop))
    .addWidget(CardService.newDatePicker().setTitle('Date').setFieldName('date').setValueInMsSinceEpoch(Date.UTC(+d[0], +d[1] - 1, +d[2])))
    .addWidget(CardService.newTimePicker().setTitle('From').setFieldName('from').setHours(+st[0]).setMinutes(+st[1]))
    .addWidget(CardService.newTimePicker().setTitle('To').setFieldName('to').setHours(+en[0]).setMinutes(+en[1]))
    .addWidget(sel('Vehicle access', 'access', [['Keyless (phone)', 'keyless'], ['Regular keys', 'keys']], 'keyless'))
    .addWidget(CardService.newDecoratedText().setTopLabel('Cost centre').setText(MY_COST_CENTRE).setBottomLabel('Set by your fleet administrator'))
    .addWidget(CardService.newTextInput().setTitle('Note for Fleet (optional)').setFieldName('note').setMultiline(true))
    .addWidget(CardService.newTextButton().setText('Book').setTextButtonStyle(CardService.TextButtonStyle.FILLED)
      .setOnClickAction(CardService.newAction().setFunctionName('book').setParameters(ctxParams(ev))));
  var card = CardService.newCardBuilder().setHeader(header('New booking')).addSection(s).build();
  return CardService.newActionResponseBuilder().setNavigation(CardService.newNavigation().pushCard(card)).build();
}

/* ---------- Book: update the saved event and report every change ---------- */
function book(e) {
  var ev = context(e);
  var purpose = str(e, 'purpose'), site = str(e, 'site'), drop = str(e, 'drop') || site, cc = MY_COST_CENTRE, access = str(e, 'access'), note = str(e, 'note');
  var di = input(e, 'date'), fi = input(e, 'from'), ti = input(e, 'to');
  var missing = [];
  if (!purpose) missing.push('a purpose');
  if (!di || !fi || !ti) missing.push('the date and times');
  if (missing.length) return notify('Please choose ' + (missing.length > 1 ? missing.slice(0, -1).join(', ') + ' and ' + missing[missing.length - 1] : missing[0]) + '.');
  var dd = new Date(+di.dateInput.msSinceEpoch);
  var date = dd.getUTCFullYear() + '-' + pad(dd.getUTCMonth() + 1) + '-' + pad(dd.getUTCDate());
  // Google leaves out hours or minutes when they are 0, so treat a missing value as 0
  var hm = function (t) { return pad(+(t.timeInput.hours || 0)) + ':' + pad(+(t.timeInput.minutes || 0)); };
  var from = hm(fi), to = hm(ti);
  if (to <= from) return notify('The trip must end after it starts.');
  var now = Utilities.formatDate(new Date(), ev.tz, "yyyy-MM-dd'T'HH:mm");
  if (date + 'T' + from < now) return notify('That time is in the past. Choose a future time.');

  var veh = VEHICLES[1];
  var no = nextNo();
  var b = {no: no, date: date, start: from, end: to, site: site, drop: drop, purpose: purpose, costCentre: cc, access: access,
           vehicle: veh.name + ' ' + veh.rego, note: note};
  var lines = [];
  var summaryText = function () {
    return 'Ride-EZ pool vehicle booking #' + no + ' (awaiting Fleet approval)\n' + b.vehicle +
      '\nPick up ' + tl(from) + ' from ' + siteName(site) + ', return by ' + tl(to) + (drop !== site ? ' to ' + siteName(drop) : '') +
      '\nPurpose: ' + purpose + ' · Cost centre: ' + cc + (note ? '\nNote: ' + note : '') + '\n\n';
  };
  if (ev.create) {
    var title = str(e, 'title').trim() || 'Pool vehicle trip';
    try {
      Calendar.Events.insert({summary: title, location: siteName(drop), description: summaryText(), colorId: RED,
        start: {dateTime: date + 'T' + from + ':00', timeZone: ev.tz}, end: {dateTime: date + 'T' + to + ':00', timeZone: ev.tz},
        extendedProperties: {'private': {rideezNo: String(no)}}}, 'primary');
      lines.push('✓ Event "' + title + '" created: ' + niceDate(date) + ', ' + tl(from) + ' – ' + tl(to));
      lines.push('✓ Red, with location ' + siteName(drop) + ' and the booking summary in the description');
    } catch (x) {
      lines.push('✗ Event not created: ' + x.message);
      var fail = CardService.newCardBuilder().setHeader(header('Not booked'))
        .addSection(CardService.newCardSection().setHeader('The booking was not made').addWidget(text(lines.join('<br>'))))
        .build();
      return CardService.newActionResponseBuilder().setNavigation(CardService.newNavigation().updateCard(fail)).build();
    }
    saveBooking(b);
    return done(no, b, from, to, site, purpose, lines);
  }
  var patch = function (label, body) {
    try { Calendar.Events.patch(body, ev.calendarId, ev.eventId); lines.push('✓ ' + label); }
    catch (x) { lines.push('✗ ' + label + ' not updated: ' + x.message); }
  };
  patch('Time set to ' + niceDate(date) + ', ' + tl(from) + ' – ' + tl(to),
        {start: {dateTime: date + 'T' + from + ':00', timeZone: ev.tz}, end: {dateTime: date + 'T' + to + ':00', timeZone: ev.tz}});
  patch('Booking summary added to the description', {description: summaryText() + ev.description});
  patch('Event colour set to red', {colorId: RED});
  if (!ev.location) patch('Location set to ' + siteName(drop), {location: siteName(drop)});
  patch('Booking number saved on the event', {extendedProperties: {'private': {rideezNo: String(no)}}});
  saveBooking(b);
  return done(no, b, from, to, site, purpose, lines);
}

function done(no, b, from, to, site, purpose, lines) {
  var bad = lines.some(function (l) { return l.charAt(0) === '✗'; });
  var card = CardService.newCardBuilder().setHeader(header('Booking #' + no))
    .addSection(CardService.newCardSection().setHeader(bad ? 'Booking made, but some calendar changes failed' : (lines[0].indexOf('✓ Event "') === 0 ? 'Event created' : 'Event updated'))
      .addWidget(text(lines.join('<br>')))
      .addWidget(text(bad ? '' : 'Reload Google Calendar if the event does not show the changes yet.')))
    .addSection(CardService.newCardSection().setHeader('Booking #' + no + ' sent to Fleet')
      .addWidget(text(b.vehicle + '<br>Pick up ' + tl(from) + ', ' + siteName(site) + '<br>Return by ' + tl(to) + '<br>Purpose: ' + purpose + '<br>Cost centre: ' + b.costCentre)))
    .addSection(CardService.newCardSection().addWidget(text('<font color="#6B767D">Test build: Fleet approval is not connected yet.</font>')))
    .build();
  return CardService.newActionResponseBuilder().setNavigation(CardService.newNavigation().popToRoot().updateCard(card)).build();
}

function notify(msg) {
  return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText(msg)).build();
}
