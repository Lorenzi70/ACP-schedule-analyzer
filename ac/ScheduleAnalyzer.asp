<%@LANGUAGE="JSCRIPT"%><%
//
//	ScheduleAnalyzer.asp v1.0 - Scheduler plans analyzer and maintenance for the ACP web tiddler "ScheduleAnalyzer"
//	Marco Lorenzi, Oct 2026 - www.glitteringlights.com
//	Based on GenDeferredPlans.vbs, CleanScheduler.vbs and EmptyScheduler.vbs by Angus Lau.
//
//	ScheduleAnalyzer.asp          show ac\ScheduleAnalyzer.html (generated first if missing or older than CFG.autoRefreshMin)
//	ScheduleAnalyzer.asp?gen=1    regenerate ac\ScheduleAnalyzer.html from SchedulerData.mdb, returns JSON {ok, rows, err}
//	ScheduleAnalyzer.asp?simple=1[&cols=plan,prio,...|all]   plain data table, computed live (not saved)
//	ScheduleAnalyzer.html?cols=...  open the page with these columns (otherwise the Columns menu choice, or CFG.cols)
//	ScheduleAnalyzer.asp?maint=info  Plans maintenance: counts for the panel (administrators only, read-only)
//	ScheduleAnalyzer.asp?maint=who   {"admin":true|false}: the page shows Plans maintenance and Save as default to administrators only
//	POST maint=savecols      save the Options columns and view as the default for everyone (ac\ScheduleAnalyzer-defaults.txt)
//	POST maint=clean|all     Plans maintenance actions (administrators only, checked on the server;
//	                         Delete all is double-confirmed in the page),
//	                         through the Scheduler's own Database object as ACP's Schedule Browser does
//	                         (forum T9753, T15099); a backup copy of SchedulerData.mdb is made first and
//	                         backups older than CFG.backupDays are deleted (the newest one is always kept)
//
//	Site (lat, lon, time zone, name) comes from SiteInfo() in ac\site.asp, fallback ac\site.txt.
//	Filters: ACP imager filter names (MaxIm, via Util.ScriptCamera.FilterNames, as AcquireSupport.wsc),
//	then the last list seen (ac\filters-cache.txt); filters used by plans but missing from that list get
//	an extra column marked "?". Without either, the plans' own filters are used (first-seen order).
//	Constraints read: horizon, moon avoid, moon down, hour angle, airmass, airmass range, time range,
//	plan/observation earliest-latest times (sky condition shown only: needs live weather).
//	Checked against the ACP Scheduler 9.x database (SchedulerData.mdb, schema 2.7).
//	The database is only read. If it cannot be read, the previous ScheduleAnalyzer.html is kept.
//
//	---- Settings ----
var CFG = {
	schedDB:     "C:\\Program Files (x86)\\ACP Scheduler\\SchedulerData.mdb",
	outFile:     "ScheduleAnalyzer.html",	// written in Doc Root\ac
	filterCache: "filters-cache.txt",	// last camera filter list, written in Doc Root\ac
	sunLimit:    -12,		// Sun Down Altitude (deg): fallback, the Scheduler's own value is read from Scheduler.exe.xml
	moonDownAlt: -2,		// Moon Down Altitude (deg): fallback, likewise read from Scheduler.exe.xml
	avoidIgnoreBelow: 0,	// Moon below this altitude: Moon avoidance treated as met (not documented by Scheduler; -90 = always apply)
	tightMin:    20,		// an eligible window shorter than this (min), or than tightFactor x the plan length, is marked "tight"
	tightFactor: 3,
	imgOverhead: 15,		// fallback only: s per image (download, post-processing); the Scheduler's ACP Sequencer timings are read from Scheduler.exe.xml
	obsOverhead: 180,		// fallback only: s per observation (slew, settle, guider start)
	slewDeg:     30,		// typical slew between targets (deg), with the Scheduler's slew rate, for the plan length
	unguidedMax: 120,		// exposures longer than this (s) are counted as guided: the Scheduler's guider start time is added
	minElevDef:  20,		// used when a plan has no horizon constraint and ACP has no minimum elevation
	hours:       24,		// look-ahead for the observing window (h)
	stepMin:     5,			// scan step (min)
	maxRows:     500,		// most plans read (pending, deferred, running); raise it if the Queue line shows exactly this number
	dbWarnMB:    100,		// warn when SchedulerData.mdb is larger than this (MB): Jet never gives freed space back, compact it
	backupDays:  30,		// Plans maintenance: backups of SchedulerData.mdb older than this are deleted (the newest is always kept)
	cols:        "prio,radec,alt,moon,total,win",	// default columns, in any order of: prio,radec,user,alt,az,air,transit,moon,sky,exp,filt,total,win (Plan is always shown)
	view:        "deferred",	// default view: deferred | pending | other
	FREEZE_HEADER: true,	// keep the top section and the column titles fixed while the plan rows scroll; URL ?freeze=0|1 wins
	autoRefreshMin: 15,		// opening the tiddler rebuilds the report when it is older than this (min); 0 = only with Refresh
	followTheme: true,		// take text colour, background and font from the ACP page around the tiddler
	tabTheme:    "auto",	// colours when opened in its own browser tab: auto (follows the computer's dark mode), light or dark
	font:        "Verdana, Arial, sans-serif",
	fontSize:    "12px",
	col: {
		bg:      "#E0E0E0",	// page background when not following the theme
		fg:      "#000000",
		head:    "rgba(128,128,128,0.30)",
		alt:     "rgba(128,128,128,0.12)",	// alternate rows
		expired: "rgba(255,150,0,0.22)",	// rows whose deferral has expired
		ok:      "#1b8a2a",
		bad:     "#c0392b",
		warn:    "#b8860b",
		dim:     "#808080"
	}
};
//	-------------------

var FSO = new ActiveXObject("Scripting.FileSystemObject");
var ROOT = "C:\\Users\\Public\\Documents\\ACP Web Data\\Doc Root";
try { ROOT = String(Util.Prefs.WebRoot).replace(/\\$/, ""); } catch (e) {}
var OUT = ROOT + "\\ac\\" + CFG.outFile;

// ---- Display defaults saved from the Options menu (ac\ScheduleAnalyzer-defaults.txt), else the settings above ----
var DEFS = { saved: "", by: "" };
try {
	var _f = ROOT + "\\ac\\ScheduleAnalyzer-defaults.txt";
	if (!FSO.FileExists(_f) && FSO.FileExists(ROOT + "\\ac\\PlansViewer-defaults.txt")) _f = ROOT + "\\ac\\PlansViewer-defaults.txt";	// saved by the old PlansViewer.asp
	if (!FSO.FileExists(_f) && FSO.FileExists(ROOT + "\\ac\\defplans-defaults.txt")) _f = ROOT + "\\ac\\defplans-defaults.txt";	// saved by the old defplans.asp
	var _d = FSO.OpenTextFile(_f, 1).ReadAll(), _c = /"cols"\s*:\s*"([a-z,]*)"/.exec(_d), _w = /"view"\s*:\s*"(deferred|pending|other)"/.exec(_d);
	if (_c) CFG.cols = _c[1];
	if (_w) CFG.view = _w[1];
	_c = /"saved"\s*:\s*"([^"]*)"/.exec(_d); if (_c) DEFS.saved = _c[1];
	_c = /"by"\s*:\s*"([^"]*)"/.exec(_d); if (_c) DEFS.by = _c[1];
} catch (e) {}

// ---- Scheduler engine settings (Scheduler.exe.xml next to the database): Sun and Moon Down Altitude ----
var SCFG = { sun: false, moon: false, skyId: "", skyManual: null, issues: [], seq: null };
(function () {	// health of the Scheduler's settings file (forum T15472, T15240, T14690): silent when all is good
	var f = FSO.GetParentFolderName(CFG.schedDB) + "\\Scheduler.exe.xml", b = f + ".backup", fix = " Fix: with the Scheduler closed, copy Scheduler.exe.xml.backup over Scheduler.exe.xml.";
	try {
		if (!FSO.FileExists(f)) { SCFG.issues.push("Scheduler.exe.xml not found next to the Scheduler database: Sun/Moon Down Altitude and sky condition source not read."); return; }
		if (+FSO.GetFile(f).Size == 0) SCFG.issues.push("Scheduler.exe.xml is empty (0 bytes): the Scheduler will not start or will report a licence error." + fix);
		else { var t = FSO.OpenTextFile(f, 1).ReadAll(); if (!/<entry\s+name=/i.test(t) || !/<\/\w+>\s*$/.test(t)) SCFG.issues.push("Scheduler.exe.xml looks damaged (incomplete or no settings entries)." + fix); }
		if (!FSO.FileExists(b)) SCFG.issues.push("Scheduler.exe.xml.backup not found: there is no copy to restore the Scheduler settings from.");
		else if (+FSO.GetFile(b).Size == 0) SCFG.issues.push("Scheduler.exe.xml.backup is empty (0 bytes): it cannot be used to restore the Scheduler settings.");
	} catch (e) { SCFG.issues.push("Scheduler.exe.xml could not be checked: " + e.message); }
})();
try {
	var _x = FSO.OpenTextFile(FSO.GetParentFolderName(CFG.schedDB) + "\\Scheduler.exe.xml", 1).ReadAll(), _m, _re = /<entry\s+name="([^"]+)"\s*>([^<]*)<\/entry>/gi;
	while ((_m = _re.exec(_x))) {
		var _k = _m[1].toLowerCase().replace(/[^a-z]/g, ""), _raw = String(_m[2]).replace(/^\s+|\s+$/g, ""), _v = parseFloat(_raw.replace(",", "."));
		if (/^sky(condition)?server/.test(_k)) { SCFG.skyId = _raw; continue; }	// "sky server ID" (e.g. ACP.SkyServer); empty = none	// external sky condition server (e.g. ACP.SkyServer)
		if (_k == "skycondition") { var _s = /^[0-3]$/.test(_raw) ? +_raw : ["poor", "fair", "good", "excellent"].indexOf(_raw.toLowerCase()); if (_s >= 0) SCFG.skyManual = _s; continue; }
		if (!isFinite(_v)) continue;
		if (/^sundown.*alt/.test(_k)) { CFG.sunLimit = _v; SCFG.sun = true; }
		else if (/^moondown.*alt/.test(_k)) { CFG.moonDownAlt = _v; SCFG.moon = true; }
	}
} catch (e) {}
try {	// the Scheduler's ACP Sequencer timings (Configuration > ACP Sequencer), used for the plan length
	var _sx = FSO.OpenTextFile(FSO.GetParentFolderName(CFG.schedDB) + "\\Scheduler.exe.xml", 1).ReadAll(), _sm = /<section\s+name="acp sequencer"\s*>([\s\S]*?)<\/section>/i.exec(_sx);
	if (_sm) {
		var _q = {}, _e, _er = /<entry\s+name="([^"]+)"\s*>([^<]*)<\/entry>/gi;
		while ((_e = _er.exec(_sm[1]))) { var _n = parseFloat(String(_e[2]).replace(",", ".")); if (isFinite(_n)) _q[_e[1].toLowerCase().replace(/[^a-z]/g, "")] = _n; }
		if (_q.slewrate > 0) SCFG.seq = { slew: _q.slewrate, settle: _q.slewsettletime || 0, guider: _q.guiderstarttime || 0, dl: _q.imagerdownloadtime || 0,
			pp: _q.imagepostproctime || 0, filt: _q.filterswitchtime || 0 };
	}
} catch (e) {}

// ---- Site: SiteInfo() loaded from ac\site.asp (single source), else ac\site.txt ----
var SITE = null, siteErr = "";
try {
	var _t = FSO.OpenTextFile(ROOT + "\\ac\\site.asp", 1).ReadAll(), _a = _t.indexOf("function SiteInfo()"), _b = _t.indexOf("\n//\t---", _a);
	if (_a >= 0 && _b > _a) { eval(_t.substring(_a, _b)); SITE = SiteInfo(); }
	else siteErr = "SiteInfo() not found in site.asp";
} catch (e) { siteErr = "site.asp: " + e.message; }
if (!SITE || SITE.lat == null || SITE.lon == null) {
	var F = {};
	try {
		var _l = FSO.OpenTextFile(ROOT + "\\ac\\site.txt", 1).ReadAll().split(/\r?\n/);
		for (var i = 0; i < _l.length; i++) { var s = _l[i].replace(/;.*$/, ""), p = s.indexOf("="); if (p > 0) F[s.substr(0, p).replace(/\s+/g, "").toLowerCase()] = s.substr(p + 1).replace(/^\s+|\s+$/g, ""); }
	} catch (e) {}
	SITE = SITE || {};
	if (SITE.lat == null && F.latitude) SITE.lat = parseFloat(F.latitude);
	if (SITE.lon == null && F.longitude) SITE.lon = parseFloat(F.longitude);
	if (!SITE.name) SITE.name = F.name || "";
	SITE.warn = (SITE.warn || []).concat([(siteErr || "site.asp gave no location") + ": site.txt used"]);
}
if (typeof SITE.offsetAt != "function") SITE.offsetAt = function (ms) { return -new Date(ms).getTimezoneOffset() / 60; };

// ---- Filters: ACP imager (MaxIm) first, then last list seen, then the Scheduler web forms list ----
function FilterList() {
	var L = [], src = "", cacheFile = ROOT + "\\ac\\" + CFG.filterCache, i, a;
	function add(n) {
		n = String(n == null ? "" : n).replace(/^\s+|\s+$/g, "");
		for (var j = 0; j < L.length; j++) if (L[j].toLowerCase() == n.toLowerCase()) return;
		if (n) L.push(n);
	}
	function readList(path) {	// names one per line or comma separated, ; starts a comment
		var o = [];
		try { var t = FSO.OpenTextFile(path, 1).ReadAll().split(/\r?\n/);
			for (var j = 0; j < t.length; j++) { var b = t[j].replace(/;.*$/, "").split(","); for (var k = 0; k < b.length; k++) if (/\S/.test(b[k])) o.push(b[k].replace(/^\s+|\s+$/g, "")); }
		} catch (e) {}
		return o;
	}
	try {
		if (Util.CameraConnected && Util.ScriptCamera.FilterWheelName == "No Filter Wheel") src = "imager has no filter wheel";
		else if (Util.CameraConnected) {
			var v = Util.ScriptCamera.FilterNames;
			try { a = new VBArray(v).toArray(); } catch (e) { a = v; }
			for (i = 0; i < a.length; i++) add(a[i]);
			if (L.length) src = "imager filter wheel";
		}
	} catch (e) {}
	if (L.length) {
		if (readList(cacheFile).join("|") != L.join("|")) try {	// save only when changed
			var f = FSO.CreateTextFile(cacheFile, true);
			f.Write("; Last imager filter names (filter 0 first), written by ScheduleAnalyzer.asp - do not edit\r\n; saved " + new Date().toUTCString() + "\r\n" + L.join("\r\n") + "\r\n");
			f.Close();
		} catch (e) {}
	} else if (!src) {	// camera not connected: last list seen (not when the imager has no filter wheel)
		a = readList(cacheFile); for (i = 0; i < a.length; i++) add(a[i]);
		if (L.length) src = "last imager list (camera not connected)";
	}
	return { names: L, src: L.length ? src : src ? src + ", filters from the plans" : "from the plans: camera not connected, no saved imager list yet" };
}

// ---- Helpers ----
var D2R = Math.PI / 180, MON = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
function norm(x) { return ((x % 360) + 360) % 360; }
function n180(x) { return ((x % 360) + 540) % 360 - 180; }
function p2(n) { return (n < 10 ? "0" : "") + n; }
function esc(s) {
	return String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;")
		.replace(/[^\x20-\x7e]/g, function (c) { return "&#" + c.charCodeAt(0) + ";"; });
}
function sexa(v, signed) {
	var g = v < 0 ? "-" : (signed ? "+" : ""), a = Math.abs(v), H = Math.floor(a), m = Math.floor((a - H) * 60), s = Math.round(((a - H) * 60 - m) * 60);
	if (s == 60) { s = 0; m++; } if (m == 60) { m = 0; H++; }
	return g + p2(H) + ":" + p2(m) + ":" + p2(s);
}
function loc(ms) { return new Date(ms + SITE.offsetAt(ms) * 36e5); }		// site local time in the UTC fields
function hm(ms) { var d = loc(ms); return p2(d.getUTCHours()) + ":" + p2(d.getUTCMinutes()); }
function when(ms, now) {
	var d = loc(ms), n = loc(now);
	return (d.getUTCFullYear() == n.getUTCFullYear() && d.getUTCMonth() == n.getUTCMonth() && d.getUTCDate() == n.getUTCDate() ? "" : d.getUTCDate() + " " + MON[d.getUTCMonth()] + " ") + hm(ms);
}
function dtm(ms, now) {	// mmm/dd hh:mm, with /yy only when the year differs from now
	var d = loc(ms), n = loc(now);
	return MON[d.getUTCMonth()] + "/" + p2(d.getUTCDate()) + (d.getUTCFullYear() != n.getUTCFullYear() ? "/" + p2(d.getUTCFullYear() % 100) : "") + " " + hm(ms);
}
function dur(min) {
	var g = min < 0 ? "-" : "", a = Math.round(Math.abs(min));
	return g + (a >= 1440 ? Math.floor(a / 1440) + "d " + Math.floor(a % 1440 / 60) + "h" : Math.floor(a / 60) + "h " + p2(a % 60) + "m");
}
function utcOfDb(v) {	// Scheduler stores UTC; JScript reads the date as local wall time
	if (v == null) return null;
	var d = new Date(v);
	return Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes(), d.getSeconds());
}

// ---- Astronomy (low precision: Sun ~0.01 deg, Moon ~0.3 deg, no refraction) ----
function jdOf(ms) { return ms / 864e5 + 2440587.5; }
function lstDeg(ms) { return norm(280.46061837 + 360.98564736629 * (jdOf(ms) - 2451545) + SITE.lon); }
function sunPos(ms) {
	var n = jdOf(ms) - 2451545, L = 280.460 + 0.9856474 * n, g = (357.528 + 0.9856003 * n) * D2R;
	var lam = (L + 1.915 * Math.sin(g) + 0.020 * Math.sin(2 * g)) * D2R, e = (23.439 - 4e-7 * n) * D2R;
	return { ra: norm(Math.atan2(Math.cos(e) * Math.sin(lam), Math.cos(lam)) / D2R), dec: Math.asin(Math.sin(e) * Math.sin(lam)) / D2R, lon: norm(lam / D2R) };
}
function moonPos(ms) {
	var T = (jdOf(ms) - 2451545) / 36525;
	function s(a, b) { return Math.sin((a + b * T) * D2R); }
	function c(a, b) { return Math.cos((a + b * T) * D2R); }
	var lam = 218.32 + 481267.881 * T + 6.29 * s(135.0, 477198.87) - 1.27 * s(259.3, -413335.36) + 0.66 * s(235.7, 890534.22)
		+ 0.21 * s(269.9, 954397.74) - 0.19 * s(357.5, 35999.05) - 0.11 * s(186.5, 966404.03);
	var bet = 5.13 * s(93.3, 483202.02) + 0.28 * s(228.2, 960400.89) - 0.28 * s(318.3, 6003.15) - 0.17 * s(217.6, -407332.21);
	var par = 0.9508 + 0.0518 * c(135.0, 477198.87) + 0.0095 * c(259.3, -413335.36) + 0.0078 * c(235.7, 890534.22) + 0.0028 * c(269.9, 954397.74);
	var e = (23.439 - 0.013 * T) * D2R, l = lam * D2R, b = bet * D2R;
	var x = Math.cos(b) * Math.cos(l), y = Math.cos(e) * Math.cos(b) * Math.sin(l) - Math.sin(e) * Math.sin(b), z = Math.sin(e) * Math.cos(b) * Math.sin(l) + Math.cos(e) * Math.sin(b);
	return { ra: norm(Math.atan2(y, x) / D2R), dec: Math.asin(z) / D2R, lon: norm(lam), par: par };
}
function altAz(ra, dec, lst) {	// all degrees
	var H = (lst - ra) * D2R, d = dec * D2R, p = SITE.lat * D2R;
	return { alt: Math.asin(Math.sin(p) * Math.sin(d) + Math.cos(p) * Math.cos(d) * Math.cos(H)) / D2R,
		az: norm(Math.atan2(Math.sin(H), Math.cos(H) * Math.sin(p) - Math.tan(d) * Math.cos(p)) / D2R + 180) };
}
function sepDeg(r1, d1, r2, d2) {
	var c = Math.sin(d1 * D2R) * Math.sin(d2 * D2R) + Math.cos(d1 * D2R) * Math.cos(d2 * D2R) * Math.cos((r1 - r2) * D2R);
	return Math.acos(Math.max(-1, Math.min(1, c))) / D2R;
}
function twilight(a) { return a > -0.833 ? "day" : a > -6 ? "civil twilight" : a > -12 ? "nautical twilight" : a > -18 ? "astronomical twilight" : "night"; }

// ---- Report data ----
var COLS = [["prio", "Prio"], ["radec", "RA / Dec"], ["user", "User"], ["alt", "Obj Altitude"], ["az", "Az"], ["air", "AirMass"], ["transit", "Transit"],
	["moon", "Moon Avoid"], ["sky", "Sky Condition"], ["exp", "Next Scheduling"], ["filt", "Filter hours"], ["total", "Total"], ["win", "Next eligible / Reason"]];	// Plan is always shown
var NS_TIP = "When the Scheduler will look at this deferred plan again, set by the Scheduler from the reason it was deferred " +
	"(its estimate for Horizon or AirMass, the next night for Moon avoidance or a plan too long for the night).\n" +
	"To have it looked at now, for example after changing the plan's constraints: open the Schedule Browser " +
	"(ACP web site, or the Scheduler's desktop Browser), select the plan and choose Resubmit. The plan becomes Pending and is checked on the next scheduling cycle.\n" +
	"Resubmitting a partly completed plan may repeat sets already taken. A plan resubmitted in daylight simply waits for the night.";
var PST = ["Pending", "Deferred", "Running", "Completed", "Failed", "Disabled"];	// Plan status codes 0-2 (3 completed, 4 failed, 5 disabled are not in the queue)
var SKY = ["Poor", "Fair", "Good", "Excellent"];	// Scheduler sky condition codes (SkyServer)

function moonLimit(ma, age) {	// Scheduler MoonAvoid: Distance / (1 + ((0.5 - age/29.5) / (Width/29.5))^2)
	if (!ma) return null;
	return +ma.Width > 0 ? ma.Distance / (1 + Math.pow((0.5 - age / 29.5) / (ma.Width / 29.5), 2)) : +ma.Distance;
}
function airmass(alt) {	// Scheduler AirMass: Hardie (1962), capped at zenith distance 87 deg
	var z = Math.min(90 - alt, 87), s1 = 1 / Math.cos(z * D2R) - 1;
	return s1 + 1 - 0.0018167 * s1 - 0.002875 * s1 * s1 - 0.0008083 * s1 * s1 * s1;
}
function haNorm(h) { h = +h; return h > 12 ? h - 24 : h; }	// 0..24 or -12..+12 -> -12..+12 (east negative)
function dispCode() {	// -1 Scheduler not running, 0-7 dispatcher state, null unknown
	try { if (!Util.Scheduler.Available) return -1; return +Util.Scheduler.DispatcherStatus; } catch (e) { return null; }
}
function maintAllowed(op) {	// database changes only while the dispatcher cannot act on the plans
	var c = dispCode(), d = dispatcher();
	if (c === null) return "the Scheduler dispatcher state cannot be read; nothing changed";
	if (op == "all" ? (c == -1 || c == 5) : (c == -1 || c == 0 || c == 5)) return "";
	return "the dispatcher is " + d + ": " + (op == "all" ? "disable the dispatcher in the Scheduler first" : "wait until it is Sleeping, or disable it in the Scheduler") + ", then try again; nothing changed";
}
function dispatcher() {	// Scheduler dispatcher state (codes as RoofOpen.wsc)
	try { if (!Util.Scheduler.Available) return "not running";
		return ["Sleeping", "Scheduling", "Observing", "Dead", "Initialising", "Disabled", "Starting up", "Shutting down"][Util.Scheduler.DispatcherStatus] || "status " + Util.Scheduler.DispatcherStatus;
	} catch (e) { return ""; }
}
function locText(t, now) {	// Scheduler reasons carry UTC times: show them in site time
	return String(t || "").replace(/(\d{1,2})-(\w{3})-(\d{4}) (\d\d):(\d\d)(:\d\d)? UTC/g, function (m, d, mo, y, h, mi) {
		for (var j = 0; j < 12; j++) if (MON[j].toLowerCase() == mo.toLowerCase()) return when(Date.UTC(+y, j, +d, +h, +mi), now);
		return m;
	});
}
function okAt(R, ms) {	// all constraints at one moment (same checks as the 5-minute scan), for the window edges
	var lst = lstDeg(ms), su = sunPos(ms), mo = moonPos(ms), raD = R.ra * 15, cc = R.c;
	if (altAz(su.ra, su.dec, lst).alt > CFG.sunLimit || ms < R.tA || ms > R.tZ) return false;
	var aa = altAz(raD, R.dec, lst), hk = n180(lst - raD) / 15, ma = altAz(mo.ra, mo.dec, lst).alt, malt = ma - mo.par * Math.cos(ma * D2R);
	var Xm = aa.alt > 3 ? airmass(aa.alt) : Infinity, lim = moonLimit(cc.ma, norm(mo.lon - su.lon) / 360 * 29.530589);
	return aa.alt >= R.minEff && (R.xMax == null || Xm <= R.xMax) && (R.xMin == null || Xm >= R.xMin) &&
		(R.haE == null || hk >= R.haE) && (R.haW == null || hk <= R.haW) && (!R.mDownReq || malt < CFG.moonDownAlt) &&
		(lim == null || malt < CFG.avoidIgnoreBelow || sepDeg(raD, R.dec, mo.ra, mo.dec) >= lim);
}
function sunEdge(lo, hi) {	// moment the Sun crosses the Sun Down Altitude between lo and hi
	function dn(ms) { var su = sunPos(ms); return altAz(su.ra, su.dec, lstDeg(ms)).alt <= CFG.sunLimit; }
	var sLo = dn(lo);
	while (hi - lo > 2e4) { var mid = (lo + hi) / 2; if (dn(mid) == sLo) lo = mid; else hi = mid; }
	return hi;
}
function edge(R, lo, hi) {	// time (to ~20 s) where the state changes between lo and hi; returns the first moment with hi's state
	var sLo = okAt(R, lo);
	while (hi - lo > 2e4) { var mid = (lo + hi) / 2; if (okAt(R, mid) == sLo) lo = mid; else hi = mid; }
	return hi;
}
function Compute() {
	var X = { now: new Date().getTime(), rows: [], err: null, cMiss: [], nExp: 0, nWin: 0, nNow: 0 }, now = X.now, rows = X.rows, i, k;
	var FLT = X.FLT = FilterList(), cols = X.cols = FLT.names.slice(0);
	X.known = cols.length;
	function colOf(n) { for (var j = 0; j < cols.length; j++) if (cols[j].toLowerCase() == String(n).toLowerCase()) return j; return -1; }
	X.colOf = colOf;
	var minElevAcp = SITE.minElev != null && isFinite(SITE.minElev) ? +SITE.minElev : CFG.minElevDef;

	// Time steps for the look-ahead: LST, Sun, Moon position and age
	var N = X.N = Math.round(CFG.hours * 60 / CFG.stepMin), ST = X.ST = [];
	if (SITE.lat != null && SITE.lon != null) for (k = 0; k <= N; k++) {
		var ms = now + k * CFG.stepMin * 6e4, lst = lstDeg(ms), su = sunPos(ms), mo = moonPos(ms), ma = altAz(mo.ra, mo.dec, lst).alt;
		ST.push({ ms: ms, lst: lst, sun: altAz(su.ra, su.dec, lst).alt, mra: mo.ra, mdec: mo.dec, malt: ma - mo.par * Math.cos(ma * D2R),
			age: norm(mo.lon - su.lon) / 360 * 29.530589 });
	}
	else X.err = "Site location unknown: check ac\\site.asp and ac\\site.txt";
	var s0 = sunPos(now), m0 = moonPos(now), elong = norm(m0.lon - s0.lon);
	X.disp = dispatcher();
	X.sky = { v: null, src: "not known" };	// sky condition now, as the Scheduler gets it
	if (SCFG.skyId) try { var so = new ActiveXObject(SCFG.skyId); X.sky = so.Available ? { v: +so.SkyCondition, src: "from " + SCFG.skyId } : { v: null, src: SCFG.skyId + " not available" }; } catch (e) { X.sky = { v: null, src: SCFG.skyId + " could not be read" }; }
	else if (SCFG.skyManual != null) X.sky = { v: SCFG.skyManual, src: "set in the Scheduler" };
	X.mAge = elong / 360 * 29.530589; X.mIllum = Math.round(50 * (1 - Math.cos(elong * D2R)));

	// Deferred plans: one row per observation not yet completed
	if (!X.err) try {
		var DC = new ActiveXObject("ADODB.Connection"), RS;
		DC.Open("Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" + CFG.schedDB + ";Mode=Read;");
		RS = DC.Execute("SELECT Plan.ID AS PID, Plan.Name AS PName, Plan.FailureReason AS Reason, Plan.DeferralExpires AS Expires, Plan.BasePriority AS Prio, " +
			"Plan.EarliestTime AS PEarly, Plan.LatestTime AS PLate, Plan.Status AS PSt, Project.Name AS PrjName, Project.Disabled AS PDis, User_.Name AS UName, Observation.ID AS OID, Observation.Name AS OName, " +
			"Observation.RightAscension AS RA, Observation.Declination AS Decl, Observation.SetCount AS Sets, Observation.SetsCompleted AS SetsDone, " +
			"Observation.OrbitalElements AS Orb, Observation.Planet AS Pln, Observation.EarliestTime AS OEarly, Observation.LatestTime AS OLate, Observation.EstimatedTime AS EstT " +
			"FROM ((Plan INNER JOIN Observation ON Plan.ID = Observation.PlanID) LEFT JOIN Project ON Plan.ProjectID = Project.ID) LEFT JOIN User_ ON Project.UserID = User_.ID " +
			"WHERE Plan.Status IN (0, 1, 2) AND Observation.Status NOT IN (2, 3, 5) ORDER BY Plan.DeferralExpires ASC;");
		while (!RS.EOF && rows.length < CFG.maxRows) {
			var f = function (n) { return RS.Fields.Item(n).Value; };
			var orb = String(f("Orb") || ""), pln = String(f("Pln") || "");
			rows.push({ pid: f("PID"), st: +f("PSt"), paused: !!f("PDis"), user: f("UName"), plan: f("PName"), prj: f("PrjName"), obs: f("OName"), oid: f("OID"), prio: f("Prio"), reason: f("Reason"),
				exp: utcOfDb(f("Expires")), ra: f("RA"), dec: f("Decl"), sets: +f("Sets") > 0 ? +f("Sets") : 1, done: +f("SetsDone") || 0,
				moving: pln ? pln : (orb ? "orbital elements" : ""),
				tA: utcOfDb(f("PEarly")) || -Infinity,	// Observation Earliest/Latest Time are written by the Scheduler when it starts the observation: not limits
				sZ: utcOfDb(f("PLate")) || Infinity, tZ: Infinity, estT: +f("EstT") || 0, img: [], c: {} });
			RS.MoveNext();
		}
		RS.Close();
		// Plans outside the queue (completed, failed, disabled) and plans without observations, for the Other view
		var seen = {}, nOth = 0;
		for (i = 0; i < rows.length; i++) seen[rows[i].pid] = 1;
		RS = DC.Execute("SELECT Plan.ID AS PID, Plan.Name AS PName, Plan.Status AS PSt, Plan.FailureReason AS Reason, Plan.BasePriority AS Prio, Plan.CompletionTime AS Done, " +
			"Project.Name AS PrjName, Project.Disabled AS PDis, User_.Name AS UName, Observation.ID AS OID, Observation.Name AS OName, Observation.RightAscension AS RA, " +
			"Observation.Declination AS Decl, Observation.SetCount AS Sets, Observation.SetsCompleted AS SetsDone " +
			"FROM ((Plan LEFT JOIN Observation ON Plan.ID = Observation.PlanID) LEFT JOIN Project ON Plan.ProjectID = Project.ID) LEFT JOIN User_ ON Project.UserID = User_.ID " +
			"WHERE Plan.Status IN (3, 4, 5) OR Plan.ID NOT IN (SELECT PlanID FROM Observation) ORDER BY Plan.Status, Plan.Name;");
		while (!RS.EOF && nOth < CFG.maxRows) {
			var g = function (n) { return RS.Fields.Item(n).Value; };
			if (!seen[g("PID")]) {
				seen[g("PID")] = 1; nOth++;
				rows.push({ pid: g("PID"), st: +g("PSt"), out: true, paused: !!g("PDis"), user: g("UName"), plan: g("PName"), prj: g("PrjName"), obs: g("OName"), oid: g("OID"),
					prio: g("Prio"), reason: g("Reason"), done_t: utcOfDb(g("Done")), exp: null, ra: g("RA"), dec: g("Decl"), sets: +g("Sets") > 0 ? +g("Sets") : 1, done: +g("SetsDone") || 0,
					moving: "", tA: -Infinity, sZ: Infinity, tZ: Infinity, estT: 0, img: [], c: {}, noObs: g("OID") == null });
			}
			RS.MoveNext();
		}
		RS.Close();
		RS = DC.Execute("SELECT Status AS St, Count(*) AS N FROM Plan WHERE Status IN (3, 4, 5) GROUP BY Status;");	// plans outside the queue
		while (!RS.EOF) { X["c" + RS.Fields.Item("St").Value] = +RS.Fields.Item("N").Value; RS.MoveNext(); }
		RS.Close();
		if (rows.length) {
			var ids = [], byOid = {};
			for (i = 0; i < rows.length; i++) if (rows[i].oid != null) { ids.push(rows[i].oid); byOid[rows[i].oid] = rows[i]; }
			if (!ids.length) ids.push(-1);
			ids = ids.join(",");
			// Planned exposures per observation (the Bias/Dark/Flat flags only ask Scheduler to calibrate the image)
			RS = DC.Execute("SELECT ObservationID AS OID, Filter AS Filt, ExposureInterval AS ExpT, Sum(RepeatCount) AS Cnt, Min(Sequence) AS Seq FROM Image_ " +
				"WHERE ObservationID IN (" + ids + ") GROUP BY ObservationID, Filter, ExposureInterval;");
			while (!RS.EOF) {
				var r = byOid[RS.Fields.Item("OID").Value];
				if (r) r.img.push({ f: String(RS.Fields.Item("Filt").Value == null ? "" : RS.Fields.Item("Filt").Value).replace(/^\s+|\s+$/g, "") || "No filter", t: +RS.Fields.Item("ExpT").Value, n: +RS.Fields.Item("Cnt").Value, q: +RS.Fields.Item("Seq").Value });
				RS.MoveNext();
			}
			RS.Close();
			for (i = 0; i < rows.length; i++) rows[i].img.sort(function (a, b) { return a.q - b.q; });
			// Constraints, one table each (a table missing in an older Scheduler is skipped)
			var CT = [["Horizon_Constraint", "hz", ["MinElevation"]], ["MoonAvoid_Constraint", "ma", ["Distance", "Width"]],
				["MoonDown_Constraint", "md", ["MoonDown"]], ["HourAngle_Constraint", "ha", ["EastLimit", "WestLimit"]],
				["AirMass_Constraint", "am", ["MaxAirMass"]], ["AirmassRange_Constraint", "ar", ["MinAirMass", "MaxAirMass"]],
				["TimeRange_Constraint", "tr", ["EarliestJD", "LatestJD"]], ["SkyCondition_Constraint", "sc", ["Condition"]]];
			for (k = 0; k < CT.length; k++) try {
				RS = DC.Execute("SELECT ObservationID AS OID, " + CT[k][2].join(", ") + " FROM " + CT[k][0] + " WHERE ObservationID IN (" + ids + ");");
				while (!RS.EOF) {
					var r2 = byOid[RS.Fields.Item("OID").Value], o = {};
					for (var q = 0; q < CT[k][2].length; q++) o[CT[k][2][q]] = RS.Fields.Item(CT[k][2][q]).Value;
					if (r2) r2.c[CT[k][1]] = o;
					RS.MoveNext();
				}
				RS.Close();
			} catch (e) { X.cMiss.push(CT[k][0]); }
		}
		DC.Close();
	} catch (e) { X.err = "Scheduler database (" + CFG.schedDB + "): " + e.message; }

	for (i = 0; i < rows.length; i++) for (k = 0; k < rows[i].img.length; k++) if (colOf(rows[i].img[k].f) < 0) cols.push(String(rows[i].img[k].f));

	// Plans that cannot run (Other view): expired, unobservable, empty plans and projects
	X.nOther = 0;
	if (!X.err) try {
		var Z = deadPlans();
		for (i = 0; i < rows.length; i++) {
			var r3 = rows[i];
			if (Z.dead[r3.pid]) { r3.dead = Z.dead[r3.pid]; r3.deadWhy = Z.why[r3.pid]; }
			if (Z.empty[r3.pid] || r3.noObs) r3.emptyPlan = true;
		}
		for (i = 0; i < Z.emptyPrj.length; i++) rows.push({ pid: "p" + Z.emptyPrj[i].id, st: -1, out: true, plan: Z.emptyPrj[i].name, user: Z.emptyPrj[i].user, prj: null, obs: null, img: [], c: {}, sets: 1, done: 0, exp: null, tA: -Infinity, sZ: Infinity, tZ: Infinity });
	} catch (e) { X.cMiss.push("expired/unobservable check (" + (e.description || e.message || e) + ")"); }
	for (i = 0; i < rows.length; i++) { var r4 = rows[i]; r4.orphan = r4.st >= 0 && r4.st != 2 && !r4.prj; r4.oth = r4.st < 0 || r4.st >= 3 || !!r4.dead || !!r4.emptyPlan || r4.orphan; if (r4.oth) X.nOther++; }

	// Dark time (Sun below the Scheduler limit) in the look-ahead
	var d0 = -1, d1 = -1;
	for (k = 0; k < ST.length; k++) { if (ST[k].sun <= CFG.sunLimit) { if (d0 < 0) d0 = k; } else if (d0 >= 0) { d1 = k; break; } }
	X.dark = d0 < 0 ? null : { a: d0 > 0 ? sunEdge(ST[d0 - 1].ms, ST[d0].ms) : ST[d0].ms, z: d1 < 0 ? null : sunEdge(ST[d1 - 1].ms, ST[d1].ms) };	// to the minute

	// Per plan: constraints now, next window, and what blocks the dark time
	for (i = 0; i < rows.length; i++) {
		var R = rows[i], cc = R.c, tr = cc.tr;
		R.minEl = cc.hz ? +cc.hz.MinElevation : null;
		R.minEff = R.minEl != null ? R.minEl : minElevAcp;
		R.mLim = moonLimit(cc.ma, ST.length ? ST[0].age : X.mAge);
		R.mDownReq = !!(cc.md && cc.md.MoonDown);
		R.haE = cc.ha && Math.abs(cc.ha.EastLimit) <= 24 ? haNorm(cc.ha.EastLimit) : null;	// a value outside +-24 is taken as "not set"
		R.haW = cc.ha && Math.abs(cc.ha.WestLimit) <= 24 ? haNorm(cc.ha.WestLimit) : null;
		R.xMax = cc.am ? +cc.am.MaxAirMass : null;
		if (cc.ar) { R.xMax = R.xMax == null ? +cc.ar.MaxAirMass : Math.min(R.xMax, +cc.ar.MaxAirMass); R.xMin = +cc.ar.MinAirMass; } else R.xMin = null;
		if (tr) { R.tA = Math.max(R.tA, (tr.EarliestJD - 2440587.5) * 864e5); R.tZ = Math.min(R.tZ, (tr.LatestJD - 2440587.5) * 864e5); }
		if (R.st == 1 && R.exp != null && R.exp <= now) X.nExp++;
		X["n" + R.st] = (X["n" + R.st] || 0) + 1;
		if (R.out || R.moving || R.ra == null || R.dec == null || !ST.length) continue;
		// Plan length: Scheduler's estimate if present, else exposures plus overheads
		var nImg = 0, expS = 0;
		for (k = 0; k < R.img.length; k++) { nImg += R.img[k].n; expS += R.img[k].n * R.img[k].t; }
		var Q = SCFG.seq, guided = false;
		for (k = 0; k < R.img.length; k++) if (R.img[k].t > CFG.unguidedMax) guided = true;
		R.durSrc = R.estT > 0 ? "Scheduler estimate" : Q ? "exposures + the Scheduler's ACP Sequencer timings" : "exposures + default overheads";
		R.durS = R.estT > 0 ? R.estT : Q ?	// as the Scheduler: slew + settle (+ guider start), then per image exposure + download + post-processing, a filter switch per image set
			CFG.slewDeg / Q.slew + Q.settle + (guided ? Q.guider : 0) + R.sets * (expS + nImg * (Q.dl + Q.pp) + R.img.length * Q.filt) :
			R.sets * (expS + nImg * CFG.imgOverhead) + CFG.obsOverhead;
		var dSteps = Math.max(1, Math.ceil(R.durS / (CFG.stepMin * 60))), okA = [], cnt = 0, darkN = 0, maxAlt = -90, best = null;
		var raD = R.ra * 15, blk = { t: 0, e: 0, x: 0, h: 0, md: 0, m: 0 };
		for (k = 0; k <= N; k++) {
			var st = ST[k], aa = altAz(raD, R.dec, st.lst), sp = sepDeg(raD, R.dec, st.mra, st.mdec), hk = n180(st.lst - raD) / 15;
			var Xm = aa.alt > 3 ? airmass(aa.alt) : Infinity, lim = moonLimit(cc.ma, st.age);
			var tOK = st.ms >= R.tA && st.ms <= R.tZ, eOK = aa.alt >= R.minEff, sOK = st.sun <= CFG.sunLimit;
			var xOK = (R.xMax == null || Xm <= R.xMax) && (R.xMin == null || Xm >= R.xMin);
			var haOK = (R.haE == null || hk >= R.haE) && (R.haW == null || hk <= R.haW);
			var mdOK = !R.mDownReq || st.malt < CFG.moonDownAlt, mOK = lim == null || st.malt < CFG.avoidIgnoreBelow || sp >= lim;
			var ok = tOK && eOK && sOK && xOK && haOK && mdOK && mOK;
			okA.push(ok);
			if (k == 0) R.now = { X: Xm, hk: hk, alt: aa.alt, az: aa.az, sep: sp, e: eOK, m: mOK, s: sOK, mDown: st.malt < CFG.avoidIgnoreBelow, md: mdOK, ha: haOK, x: xOK, t: tOK };
			if (ok) cnt++;
			if (sOK) {
				darkN++; if (aa.alt > maxAlt) maxAlt = aa.alt;
				if (!ok) {	// first failing constraint, in the order a fix would be looked for
					var b = !tOK ? "t" : !eOK ? "e" : !xOK ? "x" : !haOK ? "h" : !mdOK ? "md" : "m";
					blk[b]++;
					if (b == "m" && (best == null || sp - lim > best.d)) best = { d: sp - lim, sp: sp, lim: lim, ms: st.ms };
				}
			}
		}
		// Eligible start: all constraints met for the whole plan length (as the Scheduler checks), before the must-start-before time
		var run = [], first = -1, maxRun = 0;
		run[N + 1] = 0;
		for (k = N; k >= 0; k--) { run[k] = okA[k] ? run[k + 1] + 1 : 0; if (run[k] > maxRun) maxRun = run[k]; }
		R.elig = null;
		for (k = 0; k <= N && !R.elig && !R.paused && R.st != 2; k++) {
			if (!run[k] || (k > 0 && okA[k - 1]) || ST[k].ms > R.sZ || (run[k] < dSteps && k + run[k] <= N)) continue;
			var ea = k > 0 ? edge(R, ST[k - 1].ms, ST[k].ms) : ST[k].ms, ez = k + run[k] > N ? null : edge(R, ST[k + run[k] - 1].ms, ST[k + run[k]].ms);	// edges to the minute
			if (ez != null && ez - Math.max(ea, now) < R.durS * 1000) continue;	// shorter than the plan: the Scheduler would veto it
			R.elig = { a: ea, z: ez }; first = k;
		}
		if (R.elig) {
			var wm = ((R.elig.z || now + CFG.hours * 36e5) - Math.max(R.elig.a, now)) / 6e4;
			R.tight = R.elig.z != null && wm < Math.max(CFG.tightMin, CFG.tightFactor * R.durS / 60);
		}
		R.usableH = cnt * CFG.stepMin / 60;
		R.tooShort = !R.elig && cnt > 0 && R.sZ >= now && !R.paused && R.st != 2;
		R.maxRunH = maxRun * CFG.stepMin / 60;
		R.startPassed = R.sZ < now;
		R.blk = blk; R.darkH = darkN * CFG.stepMin / 60; R.maxAlt = maxAlt; R.best = best;
		R.moonBlocks = blk.m + blk.md > 0;
		if (R.elig) X.nWin++;
		R.eligNow = first == 0;
		if (first == 0) X.nNow++;
		R.ha = n180(ST[0].lst - raD) / 15;
		R.transit = now + ((-R.ha % 24 + 24) % 24) * 0.9972696 * 36e5;
		R.tAlt = 90 - Math.abs(R.dec - SITE.lat);
	}
	return X;
}

// ---- Explanations (plain text; the page uses them as hover text) ----
function causeLabel(R, b) {
	return b == "t" ? "outside its time limits" : b == "e" ? "below its " + Math.round(R.minEff) + "\u00b0 minimum" : b == "x" ? "outside its airmass limit" :
		b == "h" ? "outside its hour-angle limit" : b == "md" ? "Moon up (plan needs Moon down)" : "Moon too close";
}
function causeShort(R, b) {
	return b == "t" ? "time limit" : b == "e" ? "alt < " + Math.round(R.minEff) + "\u00b0" : b == "x" ? "airmass" : b == "h" ? "HA limit" :
		b == "md" ? "Moon up" : "Moon < " + Math.round(R.best ? R.best.lim : R.mLim) + "\u00b0";
}
function causes(R) {	// blocking causes, Moon first, elevation last
	var o = [], order = ["md", "m", "h", "x", "t", "e"];
	if (!R.blk) return o;
	for (var j = 0; j < order.length; j++) if (R.blk[order[j]]) o.push({ b: order[j], h: R.blk[order[j]] * CFG.stepMin / 60 });
	return o;
}
function blockShort(R) {	// what blocks the plan, after "never"
	if (R.paused) return "project disabled";
	if (!R.darkH) return "no dark time";
	if (R.startPassed) return "start deadline passed";
	var c = causes(R), o = [];
	if (R.tooShort && c.length < 2) o.push("plan " + (R.durS / 3600).toFixed(1) + " h > gaps");
	for (var j = 0; j < c.length && o.length < 2; j++) o.push(causeShort(R, c[j].b));
	return o.join(" \u00b7 ");
}
function winLen(R, now) {	// minutes left in this eligible window (from now if it has started)
	return ((R.elig.z || now + CFG.hours * 36e5) - Math.max(R.elig.a, now)) / 6e4;
}
function winTip(R, X) {
	var L = [], c = causes(R), j;
	if (!R.blk) return "";
	L.push(R.elig ? "Eligible from " + (R.elig.a <= X.now ? "now" : when(R.elig.a, X.now)) + (R.elig.z ? " until " + when(R.elig.z, X.now) : " to beyond the next " + CFG.hours + " h") + " (" + (R.elig.z ? "" : "over ") + dur(winLen(R, X.now)) + (R.elig.a <= X.now ? " left" : "") + ")."
		: "Not eligible in the next " + CFG.hours + " h.");
	if (R.tight) L.push("Tight window: the Scheduler picks plans by efficiency; if it is busy with other plans until less than the plan length is left, it skips this one (\"STRICT VETO\" in its log: the constraints must hold for the whole plan) and it waits for the next opportunity. A Lateness efficiency weight above 0 in the Scheduler makes it take plans about to run out of time first.");
	L.push("Plan length " + (R.durS / 3600).toFixed(2) + " h (" + R.durSrc + "): all constraints must hold for the whole plan.");
	if (R.startPassed) L.push("Its must-start-before time (" + when(R.sZ, X.now) + ") has passed.");
	else if (R.sZ < Infinity) L.push("Must start before " + when(R.sZ, X.now) + ".");
	if (!R.darkH) { L.push("No dark time (Sun below " + CFG.sunLimit + "\u00b0) in the next " + CFG.hours + " h."); return L.join("\n"); }
	L.push("Dark time (Sun below " + CFG.sunLimit + "\u00b0): " + R.darkH.toFixed(1) + " h; all constraints met for " + R.usableH.toFixed(1) + " h.");
	if (R.tooShort) L.push("The longest stretch with all constraints met is " + R.maxRunH.toFixed(1) + " h, shorter than the plan.");
	if (c.length) L.push("Dark time lost, by first failing constraint:");
	for (j = 0; j < c.length; j++) L.push("  - " + causeLabel(R, c[j].b) + ": " + c[j].h.toFixed(1) + " h" +
		(c[j].b == "m" && R.best ? " (closest to allowed: " + Math.round(R.best.sp) + "\u00b0 from the Moon, " + Math.round(R.best.lim) + "\u00b0 needed, at " + hm(R.best.ms) + ")" : ""));
	if (R.maxAlt < R.minEff) L.push("Never reaches " + Math.round(R.minEff) + "\u00b0 in dark time (highest " + Math.round(R.maxAlt) + "\u00b0).");
	return L.join("\n");
}
function moonTip(R, X) {
	var L = [], nw = R.now;
	if (!nw) return "";
	L.push("Distance from the Moon now: " + Math.round(nw.sep) + "\u00b0.");
	if (R.mLim != null) L.push("Avoidance limit now: " + Math.round(R.mLim) + "\u00b0 (Lorentzian: " + Math.round(R.c.ma.Distance) + "\u00b0 at full Moon, width " + R.c.ma.Width + " d, Moon age " + X.mAge.toFixed(1) + " d).");
	else L.push("No Moon avoidance constraint.");
	if (R.mDownReq) L.push("Plan requires the Moon below " + CFG.moonDownAlt + "\u00b0 (Scheduler Moon Down Altitude).");
	if (nw.mDown) L.push("Moon is below the horizon now: avoidance not applied at this moment.");
	if (R.moonBlocks) L.push("The Moon blocks " + ((R.blk.m + R.blk.md) * CFG.stepMin / 60).toFixed(1) + " h of dark time in the next " + CFG.hours + " h" + (R.elig ? "." : " and is a reason the plan is not eligible."));
	return L.join("\n");
}
function limText(R, X, html) {	// the plan's other constraints
	var lim = [], nw = R.now || {};
	function add(t, okNow) { lim.push(html && R.now ? "<span class=\"" + (okNow ? "ok" : "bad") + "\">" + t + "</span>" : t); }
	if (R.haE != null) add("HA " + R.haE.toFixed(1) + "/+" + R.haW.toFixed(1) + " h", nw.ha);
	if (R.xMax != null || R.xMin != null) add("airmass " + (R.xMin != null ? R.xMin.toFixed(1) + "-" : (html ? "&le;" : "<=")) + (R.xMax != null ? R.xMax.toFixed(1) : "any"), nw.x);
	if (R.mDownReq) add("Moon down", nw.md);
	if (R.tA > -Infinity) add("after " + when(R.tA, X.now), R.tA <= X.now);
	if (R.tZ < Infinity) add("before " + when(R.tZ, X.now), R.tZ >= X.now);
	if (R.sZ < Infinity) add("start before " + when(R.sZ, X.now), R.sZ >= X.now);
	if (R.c.sc) lim.push("sky " + (SKY[R.c.sc.Condition] ? (html ? "&ge; " : ">= ") + SKY[R.c.sc.Condition] : "condition " + R.c.sc.Condition));
	return lim.join(", ");
}
function fhours(R, X) {	// hours per filter column (all sets)
	var fc = [], tot = 0, j, c;
	for (j = 0; j < X.cols.length; j++) fc.push({ h: 0, p: [] });
	for (j = 0; j < R.img.length; j++) { var s1 = R.sets * R.img[j].n * R.img[j].t; c = fc[X.colOf(R.img[j].f)]; c.h += s1 / 3600; c.p.push(R.img[j].n + "\u00d7" + Math.round(R.img[j].t)); tot += s1; }
	return { fc: fc, tot: tot };
}
function otherWhy(R, now) {	// [label, explanation] pairs: why a plan cannot run, and which clean-up option handles it
	var L = [], fr = String(R.reason || "").replace(/[.\s]+$/, ""), d = !!R.dead;
	if (R.st == -1) L.push(["Empty project", "it has no plans. \"Delete empty projects and plans\" removes it."]);
	if (R.orphan) L.push(["Orphan plan", "its project no longer exists, so the Schedule Browser cannot show it. \"Delete empty projects and plans\" removes it."]);
	if (R.dead == "expired") L.push(["Expired", R.deadWhy + ". \"Delete expired or unobservable plans\" removes it."]);
	if (R.dead == "unobservable") L.push(["Unobservable", R.deadWhy + ". \"Delete expired or unobservable plans\" removes it."]);
	if (R.st == 3) L.push(["Completed", (R.done_t ? dtm(R.done_t, now) + ", " : "") + "nothing left to take. \"Delete completed plans\" removes it."]);
	if (R.st == 4) L.push(["Failed", (fr ? locText(fr, now) + ". " : "") + (d ? "Not resubmitted by \"Resubmit failed plans\": it would fail again." : "\"Resubmit failed plans\" puts it back in the queue.")]);
	if (R.st == 5) L.push(["Disabled", d ? "not resubmitted by \"Resubmit disabled plans\" (it could not run)." : "it will not run until it is resubmitted (\"Resubmit disabled plans\")."]);
	if (R.emptyPlan && R.st != -1) L.push(["Empty plan", "it has " + (R.noObs ? "no observations" : "no image sets") + " to take. \"Delete empty projects and plans\" removes it."]);
	return L;
}
function skyCell(R, X) {	// sky condition now against the plan's minimum
	var need = R.c.sc ? +R.c.sc.Condition : null, v = X.sky.v, low = v != null && need != null && v < need;
	return "<span class=\"" + (low ? "bad b" : v == null ? "dim" : "") + "\">Now: " + (v != null ? SKY[v] || v : "?") + "</span>" +
		"<span class=\"sub\">Set: " + (need == null ? "none" : "&ge; " + (SKY[need] || need)) + "</span>";
}
function attr(s) { return esc(s).replace(/\n/g, "&#10;"); }

// ---- Page (ac\ScheduleAnalyzer.html) ----
function Page(X) {
	var C = CFG.col, H = [], now = X.now, ST = X.ST, rows = X.rows, i, k, R;
	var lst0 = ST.length ? ST[0].lst / 15 : null, sunAlt0 = ST.length ? ST[0].sun : null, moonAlt0 = ST.length ? ST[0].malt : null;
	function td(key, inner, extra, tip) { return "<td class=\"c-" + key + (extra ? " " + extra : "") + "\"" + (tip ? " title=\"" + attr(tip) + "\"" : "") + ">" + inner + "</td>"; }
	var SK = { prio: "pr", radec: "ra", user: "us", alt: "al", az: "az", air: "am", transit: "tr", moon: "ms", exp: "ex", total: "to", win: "el" };	// sort keys (data-*)
	function th(key, t, extra) { return "<th class=\"c-" + key + (extra ? " " + extra : "") + (SK[key] ? " so" : "") + "\"" + (SK[key] ? " data-k=\"" + SK[key] + "\"" : "") +
		(HT[key] ? " title=\"" + attr(HT[key] + (SK[key] ? "\n(Click to sort; click again to reverse.)" : "")) + "\"" : "") + ">" + t + "</th>"; }
	var sl = CFG.sunLimit + "\u00b0", HT = {	// header explanations (hover)
		plan: "Plan name. Below: project / observation, the plan status (Pending, Deferred, Running) and \"project disabled\" when its project is disabled. The running plan is boxed.",
		prio: "The plan's base priority, as set when it was submitted.",
		radec: "The target's J2000 right ascension (h:m:s) and declination (d:m:s) as stored in the plan. Planets and orbital elements have no fixed position and are not computed.",
		user: "The Scheduler user (observer) who owns the plan's project.",
		alt: "Now: the target's altitude now, with \u2191 rising or \u2193 setting.\nSet: the plan's minimum elevation (horizon constraint); * = no constraint in the plan, ACP's minimum elevation is used.\nBold red: the target is below its minimum now.\nThe Scheduler uses the mathematical horizon, so no refraction is applied.",
		az: "The target's azimuth now (0\u00b0 north, 90\u00b0 east).\nWith an hour angle constraint: the hour angle now (negative east, positive west of the meridian) and Set: the plan's east and west limits. Bold red: outside the limits now.",
		air: "Now: the target's airmass now (Hardie formula, as the Scheduler; shown only above 3\u00b0).\nSet: the plan's airmass limit (maximum, or minimum to maximum for an airmass range); none = no airmass constraint.\nBold red: outside the limit now.",
		transit: "The target's next meridian transit in site time. Below: its altitude at transit and the hour angle now.",
		moon: "Now: the angular distance between target and Moon now, and whether the Moon is above (Up) or below (Down) the horizon.\nSet: the avoidance limit for the Moon's age today, from the plan's Lorentzian (in brackets: distance at full Moon, width in days), using the Scheduler's formula Distance / (1 + ((0.5 - age/29.5) / (Width/29.5))^2); or Moon down when the plan requires the Moon below the Scheduler's Moon Down Altitude.\nBold red: the Moon is one of the reasons the plan is not eligible in the next " + CFG.hours + " h. Hover over a value for details.",
		sky: "Now: the sky condition now (Poor, Fair, Good, Excellent), from the source the Scheduler uses (its sky condition server, or the value set in the Scheduler).\nSet: the minimum the plan needs (sky condition constraint).\nBold red: the sky is worse than the plan needs now. Sky condition depends on the weather and is not predicted in Next eligible.",
		filt: "Planned hours with this filter for all sets of the plan. Below: number of images \u00d7 exposure (s).",
		total: "Planned exposure hours of the whole plan (all filters, all sets). Below: sets completed / sets in the plan.",
		win: "Line 1: when the plan can start in the next " + CFG.hours + " h, as the Scheduler checks it: the Sun below " + sl + " (the Scheduler's Sun Down Altitude) and all the plan's constraints met for the whole plan length, before its must-start-before time; then the end of that period and how long it lasts (from now if it has started). Or never, with what blocks the plan. Tight (orange): a short window (under " + CFG.tightMin + " min, or under " + CFG.tightFactor + " times the plan length) that the Scheduler may not reach in time.\nLine 2: the Scheduler's own reason from its last look (deferred plans).\nThe Scheduler may still start a plan later (sky condition, priorities, rising plan delay). Hover over a value for details."
	};
	var sub = function (t) { return "<span class=\"sub\">" + t + "</span>"; };
	var dk = !X.dark ? "no time with the Sun below " + CFG.sunLimit + "&deg; in the next " + CFG.hours + " h" :
		(X.dark.a <= now ? "now" : dtm(X.dark.a, now)) + " to " + (X.dark.z == null ? "beyond " + CFG.hours + " h" : dtm(X.dark.z, now));
	var nQ = (X.n0 || 0) + (X.n1 || 0) + (X.n2 || 0);
	H.push("<!DOCTYPE html><html lang=\"en\"><head><meta charset=\"utf-8\"><title>Schedule Analyzer</title><style id=\"colcss\"></style><style>",
		"body{margin:0;padding:6px;background:" + C.bg + ";color:" + C.fg + ";font:" + CFG.fontSize + " " + CFG.font + "}",
		".bar{display:flex;flex-wrap:wrap;align-items:center;gap:4px 14px;margin-bottom:4px}.bar h1{font-size:1.25em;margin:0}",
		".info{margin:2px 0 6px;line-height:1.5}.warn{color:" + C.warn + "}.err{color:" + C.bad + ";font-weight:bold;margin:6px 0}",
		".wrap{overflow-x:auto}table{border-collapse:collapse;width:100%}th.f{min-width:38px}",
		":root{--pbg:" + C.bg + ";--hh:0px}.fz #head{position:sticky;top:0;z-index:3;background:var(--pbg)}",
		".fz table{border-collapse:separate;border-spacing:0}.fz .wrap{overflow:visible}",
		".fz thead{position:sticky;top:var(--hh);z-index:2}.fz thead th{background:linear-gradient(" + C.head + "," + C.head + "),var(--pbg)}",
		"th{background:" + C.head + ";text-align:center;padding:4px 5px;white-space:nowrap}th.l,td.l{text-align:left}",
		"td{padding:3px 5px;text-align:center;vertical-align:top;white-space:nowrap}td.w{white-space:normal;min-width:220px}",
		"tbody tr.a{background:" + C.alt + "}tbody tr.x{background:" + C.expired + "}tbody tr.run{outline:2px solid " + C.ok + ";outline-offset:-2px}",
		".sub{display:block;font-size:.88em;opacity:.8}.bad{color:" + C.bad + "}.b{font-weight:bold}.dim{opacity:.72}td[title]{cursor:help}",	// second lines: the text colour, slightly lighter (readable on any background)
		"body.td{background:#15171e;color:#ececec}body.td .bad{color:#ff7b6b}body.td .warn{color:#f0b85a}body.td a{color:#9cc9ff}",
		"body.tl{background:#ffffff;color:#111111}",
		".cm{position:relative;display:inline-flex;align-items:center}.cp{display:none;position:absolute;z-index:5;top:1.6em;left:0;padding:6px 10px;border:1px solid " + C.dim + ";box-shadow:2px 2px 6px rgba(0,0,0,.3);white-space:nowrap;background:" + C.bg + "}",
		"button.pri{font-weight:bold;background:#e8a33d;border-color:#c98522;color:#1a1a1a}button.pri:hover{background:#d68f22}",
		".cp label{display:block;line-height:1.7}.cp .lk{margin-top:4px;border-top:1px solid " + C.dim + ";padding-top:4px}.cp a{color:inherit}",
		".mp{white-space:normal;width:26em;line-height:1.5}.mp label{line-height:1.6}.mp button{margin-top:4px}",
		"th.so{cursor:pointer}th.so:hover{text-decoration:underline}th .ar{font-size:.8em;margin-left:3px}" +
		".vw button{border-radius:0}.vw button:first-child{border-radius:4px 0 0 4px}.vw button:last-child{border-radius:0 4px 4px 0;border-left:0}.vw button.on{font-weight:bold;background:linear-gradient(#cfcfcf,#bdbdbd);box-shadow:inset 0 1px 3px rgba(0,0,0,.35)}",
		"button{font:inherit;font-size:12px;height:26px;padding:0 10px;border:1px solid #8a8a8a;border-radius:4px;background:linear-gradient(#f6f6f6,#d9d9d9);color:#111;cursor:pointer;vertical-align:middle;box-sizing:border-box}button:hover{background:linear-gradient(#ffffff,#e6e6e6)}" +
		"button.ic{width:28px;padding:0;display:inline-flex;align-items:center;justify-content:center}button.ic svg{width:15px;height:15px}.busy svg{animation:spin 1s linear infinite}@keyframes spin{to{transform:rotate(360deg)}}" +
		"button:disabled{opacity:.5;cursor:wait}.legend{margin-top:6px;font-size:.9em;color:" + C.dim + ";line-height:1.5}",
		".ld tbody tr{display:none}",
		"</style></head><body class=\"ld\">");
	var menu = "<span class=\"cm\"><button id=\"cb\" class=\"ic\" type=\"button\" title=\"Options\"><svg viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\" stroke-linecap=\"round\" stroke-linejoin=\"round\" aria-hidden=\"true\"><path d=\"M12.22 2h-.44a2 2 0 0 0-2 2v.18a2 2 0 0 1-1 1.73l-.43.25a2 2 0 0 1-2 0l-.15-.08a2 2 0 0 0-2.73.73l-.22.38a2 2 0 0 0 .73 2.73l.15.1a2 2 0 0 1 1 1.72v.51a2 2 0 0 1-1 1.74l-.15.09a2 2 0 0 0-.73 2.73l.22.38a2 2 0 0 0 2.73.73l.15-.08a2 2 0 0 1 2 0l.43.25a2 2 0 0 1 1 1.73V20a2 2 0 0 0 2 2h.44a2 2 0 0 0 2-2v-.18a2 2 0 0 1 1-1.73l.43-.25a2 2 0 0 1 2 0l.15.08a2 2 0 0 0 2.73-.73l.22-.39a2 2 0 0 0-.73-2.73l-.15-.08a2 2 0 0 1-1-1.74v-.5a2 2 0 0 1 1-1.74l.15-.09a2 2 0 0 0 .73-2.73l-.22-.38a2 2 0 0 0-2.73-.73l-.15.08a2 2 0 0 1-2 0l-.43-.25a2 2 0 0 1-1-1.73V4a2 2 0 0 0-2-2z\"/><circle cx=\"12\" cy=\"12\" r=\"3\"/></svg></button><div class=\"cp\" id=\"cp\">";
	for (k = 0; k < COLS.length; k++) menu += "<label><input type=\"checkbox\" value=\"" + COLS[k][0] + "\"> " + COLS[k][1] + "</label>";
	menu += "<div class=\"lk\" style=\"display:flex;align-items:center;gap:10px\"><span><a href=\"#\" id=\"cdef\">Default</a> &middot; <a href=\"#\" id=\"call\">All</a></span>" +
		"<button type=\"button\" id=\"csave\" class=\"pri\" style=\"margin-left:auto;display:none\" title=\"" +
		attr("Make these columns and the current view the default for everyone" + (DEFS.saved ? ".\nCurrent default saved " + DEFS.saved + " by " + DEFS.by : "")) + "\">Save as default</button></div></div></span>";
	H.push("<div id=\"head\">");
	H.push("<div class=\"bar\"><h1 id=\"ttl\">Deferred: " + (X.n1 || 0) + "</h1><span id=\"gt\" data-gen=\"" + now + "\">generated " + dtm(now, now) + " (" + esc(SITE.tzLabel || "site time") + ")</span>" +
		"<span class=\"vw\"><button type=\"button\" data-v=\"deferred\">Deferred</button><button type=\"button\" data-v=\"pending\" title=\"Plans waiting to be scheduled, and the running plan (boxed)\">Pending</button><button type=\"button\" data-v=\"other\" title=\"Plans that cannot run: completed, failed, disabled, expired or unobservable, empty plans and empty projects\">Other</button></span>" +
		"<button id=\"rf\" class=\"ic\" type=\"button\" title=\"Refresh: read the Scheduler again\"><svg viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\" stroke-linecap=\"round\" stroke-linejoin=\"round\" aria-hidden=\"true\"><path d=\"M21 12a9 9 0 1 1-2.64-6.36L21 8\"/><path d=\"M21 3v5h-5\"/></svg></button>" + menu +
		"<button id=\"nt\" type=\"button\">Open in new tab</button>" +
		"<span class=\"cm\"><button id=\"mb\" type=\"button\">Plans maintenance &#9662;</button><div class=\"cp mp\" id=\"mp\"></div></span></div>");
	H.push("<div class=\"info\"><b>" + esc(SITE.name || "Observatory") + "</b> " + (SITE.lat != null ? sexa(SITE.lat, true) + ", " + sexa(SITE.lon, true) : "") +
		(SITE.elev != null ? ", " + Math.round(SITE.elev) + " m" : "") + (lst0 != null ? "; LST " + sexa(lst0).substr(0, 5) : "") +
		(sunAlt0 != null ? "<br><b>Sun</b> " + Math.round(sunAlt0) + "&deg; (" + twilight(sunAlt0) + "); dark (Sun &lt; " + CFG.sunLimit + "&deg;, " + (SCFG.sun ? "Scheduler setting" : "default, Sun Down Altitude not found in Scheduler.exe.xml") + "): " + dk : "") +
		(moonAlt0 != null ? "<br><b>Moon</b> " + Math.round(moonAlt0) + "&deg; (" + (moonAlt0 > 0 ? "up" : "down") + "), " + X.mIllum + "% lit, age " + X.mAge.toFixed(1) + " d" : "") +
		"<br><b>Filters</b> " + (X.FLT.names.length ? esc(X.FLT.names.join(", ")) : "") + " <span class=\"dim\">(" + esc(X.FLT.src) + ")</span>" +
		"<br><b>Scheduler</b> " + (X.disp ? "dispatcher " + esc(X.disp) : "dispatcher state unknown") + (function () {	// database details
			try { var f = FSO.GetFile(CFG.schedDB), mb = f.Size / 1048576; return "; database " + esc(FSO.GetFileName(CFG.schedDB)) + " " + (mb < 10 ? mb.toFixed(1) : Math.round(mb)) + " MB, last changed " + dtm(new Date(f.DateLastModified).getTime(), now); }
			catch (e) { return "; database " + esc(CFG.schedDB) + " not found"; } })() +
		"<br><b>Queue</b> " + nQ + " plans: " + (X.n0 || 0) + " pending, " + (X.n1 || 0) + " deferred (" + X.nExp + " expired), " + (X.n2 || 0) + " running; " +
		"outside the queue " + (X.c3 || 0) + " completed, " + (X.c4 || 0) + " failed, " + (X.c5 || 0) + " disabled; " +
		X.nNow + " eligible now, " + X.nWin + " eligible in the next " + CFG.hours + " h</div>");
	for (i = 0; SITE.warn && i < SITE.warn.length; i++) H.push("<div class=\"warn\">" + esc(SITE.warn[i]) + "</div>");
	if (X.cMiss.length) H.push("<div class=\"warn\">Constraint tables not read: " + esc(X.cMiss.join(", ")) + "</div>");
	try { var dbMB = FSO.GetFile(CFG.schedDB).Size / 1048576; if (dbMB > CFG.dbWarnMB) H.push("<div class=\"warn\"><b>" + esc(FSO.GetFileName(CFG.schedDB)) + " is " + Math.round(dbMB) + " MB</b> (warning above " + CFG.dbWarnMB + " MB). " +
		"Jet databases never give freed space back: compact it (Bob Denny's procedure, forum T13330): " +
		"1. Exit ACP and the Scheduler. 2. Open JetComp (installed with the Scheduler). 3. From: " + esc(CFG.schedDB) + "; To: the same folder, named " + esc(FSO.GetFileName(CFG.schedDB).replace(/\.mdb$/i, "2.mdb")) + ". " +
		"4. Compact. 5. Delete the old " + esc(FSO.GetFileName(CFG.schedDB)) + " and rename " + esc(FSO.GetFileName(CFG.schedDB).replace(/\.mdb$/i, "2.mdb")) + " to " + esc(FSO.GetFileName(CFG.schedDB)) + ". " +
		"If JetComp refuses the file, compact a backup copy instead (T13174).</div>"); } catch (e) {}
	for (i = 0; i < SCFG.issues.length; i++) H.push("<div class=\"warn\">" + esc(SCFG.issues[i]) + "</div>");
	if (X.err) H.push("<div class=\"err\">" + esc(X.err) + "</div>");
	H.push("</div>");

	var fh = "";
	for (k = 0; k < X.cols.length; k++) fh += k < X.known || !X.known ? "<th class=\"c-filt f\" title=\"" + attr(HT.filt) + "\">" + esc(X.cols[k]) + "</th>" :
		"<th class=\"c-filt f warn\" title=\"" + attr("Not in the imager's filter list: a plan uses a filter that is not on the filter wheel.\n" + HT.filt) + "\">" + esc(X.cols[k]) + "?</th>";
	H.push("<div class=\"wrap\"><table><thead><tr><th class=\"l so\" data-k=\"nm\" title=\"" + attr(HT.plan + "\n(Click to sort; click again to reverse.)") + "\">Plan</th>" + th("prio", "Prio") + th("radec", "RA / Dec") + th("user", "User", "l") + th("alt", "Obj Altitude") + th("az", "Az") + th("air", "AirMass") +
		th("transit", "Transit") + th("moon", "Moon Avoid") + th("sky", "Sky Condition") + "<th class=\"c-exp\" title=\"" + attr(NS_TIP) + "\">Next Scheduling</th>" + fh + th("total", "Total") + th("win", "Next eligible / Reason", "l") + "</tr></thead><tbody>");
	H.push("<tr id=\"none\" style=\"display:none\"><td colspan=\"" + (13 + X.cols.length) + "\" class=\"dim\">No plans in this view.</td></tr>");
	for (i = 0; i < rows.length; i++) {
		R = rows[i];
		var nm = [], j, F = fhours(R, X), expd = R.st == 1 && R.exp != null && R.exp <= now, nw = R.now;
		var rtxt = R.st == 1 ? locText(String(R.reason || "").replace(/estimates /g, "").replace(/after /g, ""), now) : "", lim = limText(R, X, false);
		var rsn = rtxt ? sub(esc(rtxt)) : "", rtip = (rtxt ? "\nScheduler: " + rtxt : "") + (lim ? "\nOther constraints: " + lim : "");
		if (R.prj && R.prj != R.plan) nm.push(esc(R.prj));
		if (R.obs && R.obs != R.plan && R.obs != R.prj) nm.push(esc(R.obs));
		nm.push((R.st == -1 ? "Empty project" : PST[R.st] || "status " + R.st) + (R.paused ? ", project disabled" : ""));
		H.push("<tr data-st=\"" + R.st + "\" data-el=\"" + (R.elig ? R.elig.a : "") + "\" data-ex=\"" + (R.exp != null ? R.exp : "") + "\" data-now=\"" + (R.st == 2 || R.eligNow ? 1 : 0) + "\" data-pr=\"" + (+R.prio || 0) +
			"\" data-nm=\"" + esc(String(R.plan || "").toLowerCase()) + "\" data-us=\"" + esc(String(R.user || "").toLowerCase()) + "\" data-ra=\"" + (R.ra != null ? +R.ra : "") +
			"\" data-al=\"" + (R.now ? R.now.alt.toFixed(1) : "") + "\" data-az=\"" + (R.now ? R.now.az.toFixed(1) : "") + "\" data-am=\"" + (R.now && isFinite(R.now.X) ? R.now.X.toFixed(2) : "") +
			"\" data-tr=\"" + (R.now ? R.transit : "") + "\" data-ms=\"" + (R.now ? R.now.sep.toFixed(1) : "") + "\" data-to=\"" + (fhours(R, X).tot) + "\" data-oth=\"" + (R.oth ? 1 : 0) + "\" data-ok=\"" + (R.st == -1 ? 7 : R.st >= 3 ? R.st - 3 : R.dead == "expired" ? 3 : R.dead ? 4 : R.emptyPlan ? 5 : 9) + "\"" + (expd ? " class=\"x\"" : "") + ">",
			"<td class=\"l\"><b>" + esc(R.plan) + "</b>" + sub(nm.join(" / ")) + "</td>",
			td("prio", R.prio != null ? esc(R.prio) : ""),
			td("radec", R.ra != null ? sexa(+R.ra) + sub(sexa(+R.dec, true)) : "<span class=\"dim\">&ndash;</span>"), td("user", esc(R.user || ""), "l"));
		var wcell;
		if (nw) {
			var wt = winTip(R, X), mVeto = !R.elig && R.moonBlocks && R.st != 2, low = nw.alt < R.minEff;
			var mUp = moonAlt0 != null && moonAlt0 > 0 ? "Up" : "Down";
			var mSet = R.mDownReq ? "Moon down" : R.mLim != null ? Math.round(R.mLim) + "&deg; (" + Math.round(R.c.ma.Distance) + "&deg;" + (+R.c.ma.Width > 0 ? ", " + R.c.ma.Width + " d" : "") + ")" : "none";
			var mtxt = "<span class=\"" + (mVeto ? "bad b" : "") + "\">Now: " + Math.round(nw.sep) + "&deg; (" + mUp + ")</span>" + sub("Set: " + mSet);
			var wtxt = R.st == 2 ? "<b>Running now</b>" : R.elig ? (R.elig.a <= now ? "now" : dtm(R.elig.a, now)) + " to " + (R.elig.z ? dtm(R.elig.z, now) : "&gt;" + CFG.hours + " h") + " &middot; " + (R.elig.z ? "" : "&gt;") + dur(winLen(R, now)) + (R.tight ? " <span class=\"warn b\">tight</span>" : "")
				: "<span class=\"bad b\">never</span> &middot; " + esc(blockShort(R));
			H.push(td("alt", "<span class=\"" + (low ? "bad b" : "") + "\">Now: " + Math.round(nw.alt) + "&deg;</span> " + (R.ha < 0 ? "&uarr;" : "&darr;") + sub("Set: &gt;" + Math.round(R.minEff) + "&deg;" + (R.minEl == null ? "*" : ""))),
				td("az", R.haE != null || R.haW != null ?
					"<span class=\"" + (nw.ha ? "" : "bad b") + "\">" + Math.round(nw.az) + "&deg; (HA " + (nw.hk >= 0 ? "+" : "") + nw.hk.toFixed(1) + " h)</span>" +
					sub("Set: HA " + (R.haE != null ? R.haE.toFixed(1) : "any") + " to " + (R.haW != null ? (R.haW >= 0 ? "+" : "") + R.haW.toFixed(1) : "any") + " h") : Math.round(nw.az) + "&deg;"),
				td("air", "<span class=\"" + (nw.x ? "" : "bad b") + "\">Now: " + (isFinite(nw.X) ? nw.X.toFixed(2) : "&ndash;") + "</span>" +
					sub("Set: " + (R.xMax == null && R.xMin == null ? "none" : R.xMin != null ? R.xMin.toFixed(1) + " to " + (R.xMax != null ? R.xMax.toFixed(1) : "any") : "&le;" + R.xMax.toFixed(1)))),
				td("transit", hm(R.transit) + sub(Math.round(R.tAlt) + "&deg;, HA " + (R.ha >= 0 ? "+" : "") + R.ha.toFixed(1) + "h")),
				td("moon", mtxt, "", moonTip(R, X)),
				td("sky", skyCell(R, X), "", "Sky condition now " + (X.sky.v != null ? SKY[X.sky.v] : "unknown") + " (" + X.sky.src + "); the plan needs " + (R.c.sc ? SKY[R.c.sc.Condition] || R.c.sc.Condition : "any") + (R.c.sc && +R.c.sc.Condition > 0 ? " or better" : "") + ". Sky condition is not predicted for Next eligible."));
			var why = otherWhy(R, now);
			for (var wi = 0; wi < why.length; wi++) why[wi] = why[wi][0] + ": " + why[wi][1];
			wcell = td("win", wtxt + rsn + (why.length ? "<span class=\"sub bad\">" + esc(why.join(" ")) + "</span>" : ""), "l w", wt + rtip);
		} else if (R.out) {	// outside the queue: position, Moon and sky data do not apply
			H.push(td("alt", ""), td("az", ""), td("air", ""), td("transit", ""), td("moon", ""), td("sky", ""));
			var wy = otherWhy(R, now);
			var more = [];
			for (var wi2 = 1; wi2 < wy.length; wi2++) more.push(wy[wi2][0] + ": " + wy[wi2][1]);
			wcell = td("win", wy.length ? "<span class=\"bad b\">" + esc(wy[0][0]) + "</span> &middot; " + esc(wy[0][1]) + (more.length ? sub(esc(more.join(" "))) : "") : "", "l w");
		} else {
			var msg = "<span class=\"dim\">" + (R.moving ? "moving target (" + esc(R.moving) + ")" : "no coordinates") + "</span>";
			H.push(td("alt", msg), td("az", ""), td("air", ""), td("transit", ""), td("moon", ""), td("sky", skyCell(R, X)));
			wcell = td("win", "<span class=\"dim\">not computed</span>" + rsn, "l w", rtip ? rtip.replace(/^\n/, "") : "");
		}
		var fcell = "";
		for (j = 0; j < X.cols.length; j++) fcell += td("filt", F.fc[j].p.length ? F.fc[j].h.toFixed(1) + sub(F.fc[j].p.join("+").replace(/\u00d7/g, "&times;")) : "");
		H.push(td("exp", R.st == 1 && R.exp != null ? "<span class=\"" + (expd ? "bad" : "") + "\">" + dtm(R.exp, now) + "</span>" + sub((expd ? "expired " : "in ") + dur(Math.abs(R.exp - now) / 6e4)) : "<span class=\"dim\">&ndash;</span>", "", R.st == 1 ? NS_TIP : ""),
			fcell, td("total", "<b>" + (F.tot ? (F.tot / 3600).toFixed(1) : "") + "</b>" + sub("sets " + R.done + "/" + R.sets)), wcell, "</tr>");
	}
	H.push("</tbody></table></div>");
	H.push("<div class=\"legend\">All times are site time. Views: Deferred = plans the Scheduler has deferred, by next scheduling; Pending = plans waiting to be scheduled, by next eligible time, with the running plan first, boxed. Other = plans that cannot run (completed, failed, disabled, expired or unobservable, empty plans and empty projects), with what is wrong and which Plans maintenance option handles it. ",
		"Hover over Moon Avoid or Next eligible for details. Obj Altitude: the target now (&uarr; rising, &darr; setting) and the plan's minimum (Set; * = ACP default, plan has none), bold red when below it. ",
		"Moon Avoid: distance from the Moon now, and whether the Moon is up or down; Set: the avoidance limit for the Moon's age, with the plan's Lorentzian distance and width in brackets, or Moon down when the plan requires it; bold red when the Moon is a reason the plan is not eligible. ",
		"Next eligible: first time in the next " + CFG.hours + " h when the Sun is below " + CFG.sunLimit + "&deg; and all the plan's constraints (elevation, Moon avoidance, Moon down, hour angle, airmass, time limits) hold for the whole plan length, as the Scheduler checks, to the end of that period, and how long that period lasts (from now if it has started); or never and what blocks the plan. ",
		"Second line: the Scheduler's own reason from its last look. Sky condition depends on the weather and is not predicted, and the Scheduler may start a plan later (rising plan delay, priorities). ",
		"Filter columns: planned hours for all sets, below them count &times; exposure (s); a filter marked ? is used by a plan but is not on the imager's filter wheel. ",
		"Next Scheduling: when the Scheduler will look at a deferred plan again (hover for how to force it); highlighted rows have reached it. Positions are approximate (no refraction, as the Scheduler's mathematical horizon). ",
		"Plans maintenance (administrators): clean the queue or delete all plans through the Scheduler's own database object; each action backs up SchedulerData.mdb first (backups older than " + CFG.backupDays + " days are deleted, the newest kept); Delete all plans asks twice.</div>");
	var keys = [];
	for (k = 0; k < COLS.length; k++) keys.push(COLS[k][0]);
	H.push("<scr" + "ipt>(function(){",
		"var DEF='" + CFG.cols + "',ALL='" + keys.join(",") + "',DEFV='" + CFG.view + "',KEY='defplans.cols',VKEY='defplans.view',FOLLOW=" + (CFG.followTheme ? "true" : "false") + ",fe=null;try{fe=window.frameElement;}catch(e){}",
		"var FZ=/[?&]freeze=([01])/.exec(location.search);FZ=FZ?FZ[1]=='1':" + (CFG.FREEZE_HEADER ? "true" : "false") + ";",
		"var H0=0;if(fe){if(!fe.getAttribute('data-h0'))fe.setAttribute('data-h0',fe.offsetHeight);H0=+fe.getAttribute('data-h0');}",	// frozen: the tiddler's iframe height is the scroll window (kept across reloads)
		"function stick(){if(!FZ)return;var h=document.getElementById('head'),t=document.querySelector('table');h.style.minWidth=t?t.offsetWidth+'px':'';document.documentElement.style.setProperty('--hh',h.offsetHeight+'px');}",	// frozen top as wide as the table: on narrow screens the page scrolls sideways
		"function fit(){stick();if(!fe)return;var h=document.documentElement.scrollHeight+2;fe.style.height=(FZ&&H0?Math.min(h,H0):h)+'px';}",
		"window.addEventListener('resize',stick);",
		"function $(i){return document.getElementById(i);}",
		"var TT='" + CFG.tabTheme + "',TC='';if(!fe){try{TC=TT=='dark'||(TT=='auto'&&window.matchMedia('(prefers-color-scheme: dark)').matches)?'td':TT=='light'||TT=='auto'?'tl':'';}catch(e){TC='';}",
		"if(TC){document.documentElement.style.setProperty('--pbg',TC=='td'?'#15171e':'#ffffff');var cps=document.querySelectorAll('.cp');for(var ci=0;ci<cps.length;ci++){cps[ci].style.background=TC=='td'?'#15171e':'#ffffff';cps[ci].style.color=TC=='td'?'#ececec':'#111111';}}}",
		"if(fe&&FOLLOW)try{var cs=parent.getComputedStyle(fe.parentNode),el=fe.parentNode,bg='';",
		"while(el&&el.nodeType==1){bg=parent.getComputedStyle(el).backgroundColor;if(bg&&bg!='transparent'&&!/,\\s*0\\)$/.test(bg))break;bg='';el=el.parentNode;}",
		"var b=document.body.style;b.color=cs.color;b.fontFamily=cs.fontFamily;if(bg){b.background=bg;document.documentElement.style.setProperty('--pbg',bg);var ps=document.querySelectorAll('.cp');for(var i=0;i<ps.length;i++){ps[i].style.background=bg;ps[i].style.color=cs.color;}}}catch(e){}",
		"function get(k,d){var q=new RegExp('[?&]'+k+'=([^&]*)').exec(location.search);if(q)return decodeURIComponent(q[1]);try{return localStorage.getItem(k=='cols'?KEY:VKEY)||d;}catch(e){return d;}}",
		"function put(k,v){try{localStorage.setItem(k,v);}catch(e){}}",
		"var sel=get('cols',DEF),view=get('view',DEFV),dturl='';",
		"function upd(){}",
		"$('nt').onclick=function(){window.open('ScheduleAnalyzer.asp','_blank');};",
		// age of the snapshot, so an old report is never mistaken for the current state
		"var gt=$('gt'),gt0=gt.innerHTML,G=+gt.getAttribute('data-gen'),AUTO=" + CFG.autoRefreshMin + ";",
		"function age(){var m=Math.round((new Date().getTime()-G)/6e4);if(m<2){gt.innerHTML=gt0;return;}",
		"var t=m<60?m+' min':m<1440?Math.floor(m/60)+' h '+(m%60)+' min':Math.floor(m/1440)+' d '+Math.floor(m%1440/60)+' h';",
		"gt.innerHTML=gt0+' &middot; <span class=\"'+(m>Math.max(AUTO,15)?'bad b':'')+'\">'+t+' ago, press Refresh for the current state</span>';}",
		"age();setInterval(age,60000);",
		// columns
		"var cp=$('cp'),bx=cp.getElementsByTagName('input');",
		"function apply(s){sel=s;var on=','+s+',',css='',a=ALL.split(','),i;for(i=0;i<a.length;i++)if(on.indexOf(','+a[i]+',')<0)css+='.c-'+a[i]+'{display:none}';",
		"$('colcss').textContent=css;for(i=0;i<bx.length;i++)bx[i].checked=on.indexOf(','+bx[i].value+',')>=0;upd();fit();}",
		"function save(s){put(KEY,s);apply(s);}",
		"for(var i=0;i<bx.length;i++)bx[i].onchange=function(){var o=[];for(var j=0;j<bx.length;j++)if(bx[j].checked)o.push(bx[j].value);save(o.join(','));};",
		"$('cdef').onclick=function(){save(DEF);return false;};$('call').onclick=function(){save(ALL);return false;};",
		"$('cb').onclick=function(e){$('mp').style.display='none';cp.style.display=cp.style.display=='block'?'none':'block';fit();e.stopPropagation();};",
		"cp.onclick=function(e){e.stopPropagation();};",
		// views
		"var tb=document.getElementsByTagName('tbody')[0],TR=[],vb=document.querySelectorAll('.vw button'),T={deferred:'Deferred',pending:'Pending',other:'Other'};",
		"for(var i=0;i<tb.rows.length;i++)if(tb.rows[i].getAttribute('data-st')!=null){TR.push(tb.rows[i]);if(tb.rows[i].className.indexOf('x')>=0)tb.rows[i].setAttribute('data-x','1');}",
		"function n(r,k){var v=r.getAttribute('data-'+k);return v===''?Infinity:+v;}",
		"function show(v){view=v;var L=[],i;for(i=0;i<TR.length;i++){var r=TR[i],st=r.getAttribute('data-st'),ok=v=='other'?r.getAttribute('data-oth')=='1':v=='pending'?st=='0'||st=='2':st=='1';r.style.display=ok?'':'none';if(ok)L.push(r);}",
		"L.sort(function(a,b){if(SO){var k=SO.k,x=a.getAttribute('data-'+k),y=b.getAttribute('data-'+k);if(x===''&&y!=='')return 1;if(y===''&&x!=='')return -1;var c=k=='nm'||k=='us'?(x<y?-1:x>y?1:0):(+x)-(+y);if(c)return SO.d*c;}if(v=='other')return n(a,'ok')-n(b,'ok');if(v=='deferred')return(n(a,'ex')-n(b,'ex'))||(n(a,'el')-n(b,'el'));return((b.getAttribute('data-st')=='2')-(a.getAttribute('data-st')=='2'))||(n(a,'el')-n(b,'el'))||(n(b,'pr')-n(a,'pr'));});",
		"for(i=0;i<L.length;i++){tb.appendChild(L[i]);var st=L[i].getAttribute('data-st'),ex=L[i].getAttribute('data-x');L[i].className=(ex&&v=='deferred'?'x':'')+(st=='2'?' run':'')+(i%2?' a':'');}",
		"for(i=0;i<TR.length;i++)if(TR[i].style.display=='none')tb.appendChild(TR[i]);",
		"$('none').firstChild.innerHTML=v=='other'?'Nothing to clean: no completed, failed, disabled, expired, unobservable or empty plans, and no empty projects.':v=='pending'?'No pending or running plans.':'No deferred plans. " + (X.n0 ? (X.n0 + " plans are pending: the Scheduler defers them only when it checks them, at its next scheduling cycle after dark.") : "") + "';$('none').style.display=L.length?'none':'';$('ttl').innerHTML=T[v]+': '+L.length;",
		"for(i=0;i<vb.length;i++)vb[i].className=vb[i].getAttribute('data-v')==v?'on':'';upd();fit();}",
		"for(var i=0;i<vb.length;i++)vb[i].onclick=function(){put(VKEY,this.getAttribute('data-v'));show(this.getAttribute('data-v'));};",
		"var SKEY='defplans.sort',SO=null;try{var so=localStorage.getItem(SKEY);if(so)SO={k:so.split(':')[0],d:+so.split(':')[1]};}catch(e){}",
		"function marks(){var hs=document.querySelectorAll('th.so');for(var i=0;i<hs.length;i++){var a=hs[i].querySelector('.ar');if(a)a.parentNode.removeChild(a);if(SO&&hs[i].getAttribute('data-k')==SO.k){var sp=document.createElement('span');sp.className='ar';sp.innerHTML=SO.d>0?'&#9650;':'&#9660;';hs[i].appendChild(sp);}}}",
		"var hs0=document.querySelectorAll('th.so');for(var i=0;i<hs0.length;i++)hs0[i].onclick=function(){var k=this.getAttribute('data-k');SO=SO&&SO.k==k?{k:k,d:-SO.d}:{k:k,d:1};try{localStorage.setItem(SKEY,SO.k+':'+SO.d);}catch(e){}marks();show(view);};",
		"$('cdef').addEventListener('click',function(){SO=null;try{localStorage.removeItem(SKEY);}catch(e){}marks();show(view);});",
		"marks();",
		"apply(sel);show(T[view]?view:DEFV);document.body.className=(FZ?'fz':'')+(TC?' '+TC:'');fit();",
		// plans maintenance
		"var mp=$('mp'),M=null;",
		"function mx(id,t,on,tip){return '<label'+(tip?' title=\"'+tip+'\"':'')+'><input type=\"checkbox\" id=\"'+id+'\"'+(on?' checked':'')+'> '+t+'</label>';}",
		"function mdraw(){var h='<b>Plans maintenance</b>';if(M&&!M.deadSt)M.deadSt=[0,0,0,0,0,0];if(!M||!M.ok){mp.innerHTML=h+'<br>'+(M&&M.err?M.err:'No answer from ScheduleAnalyzer.asp.');fit();return;}",
		"h+=' <span class=\"dim\">('+M.projects+' projects, '+M.plans+' plans; '+M.running+' running; dispatcher '+(M.disp||'?')+')</span>';",
		"h+='<div class=\"lk\"><b>Clean plans</b>'+mx('m1','Delete completed plans ('+M.completed+')',1)+mx('m6','Delete expired or unobservable plans ('+M.dead+')',0,'Expired: the plan\\'s must-start-before time or time range has passed ('+M.deadExp+'). Unobservable: the target never reaches the plan\\'s minimum elevation at this site ('+M.deadUnobs+'). Running plans are never changed.'+(M.dead?' Of these: '+[M.deadSt[0]+' pending',M.deadSt[1]+' deferred',M.deadSt[4]+' failed',M.deadSt[5]+' disabled'].join(', ')+'.':''))+mx('m2','Delete empty projects and plans ('+(M.empty+M.emptyPlans)+')',1,'Projects without plans (after the deletions above), plans with no image sets to take, and orphan plans whose project no longer exists ('+(M.orphans||0)+').')",
		"+mx('m3','Resubmit failed plans ('+(M.failed-M.deadSt[4])+')',1,M.deadSt[4]?M.deadSt[4]+' failed plans are expired or unobservable: they are not resubmitted (they would fail again).':'')+mx('m4','Resubmit deferred plans ('+(M.deferred-M.deadSt[1])+')',1,M.deadSt[1]?M.deadSt[1]+' deferred plans are expired or unobservable: they are not resubmitted.':'')+mx('m5','Resubmit disabled plans ('+(M.disabled-M.deadSt[5])+')',0,M.deadSt[5]?M.deadSt[5]+' disabled plans are expired or unobservable: they are not resubmitted.':'')",
		"+'<button type=\"button\" id=\"mc\">Clean plans&hellip;</button></div>';",
		"h+='<div class=\"lk\"><b>Delete all plans</b><br>Deletes all '+M.projects+' projects and '+M.plans+' plans with their observations and image sets.<br>'",
		"+'<button type=\"button\" id=\"md\">Delete all plans&hellip;</button></div>';",
		"h+='<div class=\"lk\">'+(M.bk?'Last backup of " + esc(FSO.GetFileName(CFG.schedDB)) + ": '+M.bk.name+'<br>made '+M.bk.when+', '+M.bk.mb+' MB':'No backup of " + esc(FSO.GetFileName(CFG.schedDB)) + " yet.')",
		"+'<br><span class=\"dim\">Manual restore in " + esc(FSO.GetParentFolderName(CFG.schedDB)).replace(/\\/g, "\\\\") + ", requires closing ACP Expert first.</span></div>';",
		"h+='<div class=\"lk dim\">" + esc(FSO.GetFileName(CFG.schedDB)) + " is backed up before each action. Administrators only. Running plans are never changed; a resubmitted plan starts again from the beginning.</div>';",
		"mp.innerHTML=h;$('mc').onclick=mclean;$('md').onclick=mall;fit();}",
		"$('mb').onclick=function(e){e.stopPropagation();cp.style.display='none';if(mp.style.display=='block'){mp.style.display='none';fit();return;}",
		"mp.innerHTML='Reading the Scheduler database&hellip;';mp.style.display='block';fit();",
		"var x=new XMLHttpRequest();x.open('GET','ScheduleAnalyzer.asp?maint=info&t='+new Date().getTime(),true);",
		"x.onload=function(){try{M=JSON.parse(x.responseText);}catch(e){M=null;}mdraw();};x.onerror=function(){M=null;mdraw();};x.send();};",
		"mp.onclick=function(e){e.stopPropagation();};",
		"document.onclick=function(){if(cp.style.display=='block'||mp.style.display=='block'){cp.style.display='none';mp.style.display='none';fit();}};",
		"function mpost(b){mp.innerHTML='<b>Plans maintenance</b><br>Working&hellip; do not close this page.';fit();var x=new XMLHttpRequest();x.open('POST','ScheduleAnalyzer.asp',true);",
		"x.setRequestHeader('Content-Type','application/x-www-form-urlencoded');",
		"x.onload=function(){var r=null;try{r=JSON.parse(x.responseText);}catch(e){}if(r&&r.ok){alert('Done: '+r.msg+('\\nBackup: '+r.backup));location.replace('" + CFG.outFile + "?t='+new Date().getTime());}",
		"else{alert('Not done: '+(r&&r.err?r.err:'HTTP '+x.status));mp.style.display='none';fit();}};",
		"x.onerror=function(){alert('Not done: no response from ScheduleAnalyzer.asp');};x.send(b);}",
		"function nowhy(w,rule){alert('Not now: '+w.replace(/; nothing changed$/,'.')+'\\n\\n'+rule);}",
		"function mclean(){if(M.noClean){nowhy(M.noClean,'Clean plans is allowed only while the dispatcher is Sleeping or Disabled, or the Scheduler is not running.');return;}var k=['m1','m2','m3','m4','m5','m6'],t=['delete '+M.completed+' completed plans','delete empty projects and plans','resubmit '+(M.failed-M.deadSt[4])+' failed plans','resubmit '+(M.deferred-M.deadSt[1])+' deferred plans','resubmit '+(M.disabled-M.deadSt[5])+' disabled plans','delete '+M.dead+' expired or unobservable plans'],o=[],L=[],i;",
		"for(i=0;i<k.length;i++)if($(k[i]).checked){o.push(i+1);L.push('- '+t[i]);}if(!o.length){alert('Nothing selected.');return;}",
		"if(!confirm('Clean plans in the Scheduler database:\\n'+L.join('\\n')+'\\n\\nRunning plans are not changed. A backup copy is made first. Continue?'))return;",
		"mpost('maint=clean&opts='+o.join(',')+'&confirm=CLEAN');}",
		"function mall(){if(M.running){alert('Not now: a plan is running. Delete all plans is allowed only when no plan is running.');return;}",
		"if(M.noAll){nowhy(M.noAll,'Delete all plans is allowed only while the dispatcher is Disabled, or the Scheduler is not running.');return;}if(!confirm('DELETE ALL '+M.projects+' projects and '+M.plans+' plans from the Scheduler database, with their observations and image sets?\\n\\nA backup copy is made first. Continue?'))return;",
		"if(prompt('Second confirmation: type DELETE ALL to delete everything.','')!=='DELETE ALL'){alert('Cancelled, nothing changed.');return;}",
		"mpost('maint=all&confirm=DELETE%20ALL');}",
		// administrators only: hide the button for everyone else (the server checks again on every action)
		"$('mb').style.display='none';(function(){var x=new XMLHttpRequest();x.open('GET','ScheduleAnalyzer.asp?maint=who&t='+new Date().getTime(),true);",
		"x.onload=function(){try{if(JSON.parse(x.responseText).admin){$('mb').style.display='';$('csave').style.display='';}}catch(e){}};x.send();})();",
		"$('csave').onclick=function(){var b=this;b.disabled=true;b.textContent='Saving...';var x=new XMLHttpRequest();x.open('POST','ScheduleAnalyzer.asp',true);",
		"x.setRequestHeader('Content-Type','application/x-www-form-urlencoded');",
		"x.onload=function(){var r=null;try{r=JSON.parse(x.responseText);}catch(e){}b.disabled=false;b.textContent='Save as default';",
		"if(r&&r.ok){DEF=sel;DEFV=view;b.title='Saved as default for everyone.';alert('Saved as default: these columns and the '+view+' view.');}else alert('Not saved: '+(r&&r.err?r.err:'HTTP '+x.status));};",
		"x.send('maint=savecols&cols='+encodeURIComponent(sel)+'&view='+view);};",
		// refresh
		"var rf=$('rf');rf.onclick=function(){rf.disabled=true;rf.className='ic busy';rf.title='Reading the Scheduler...';",
		"var x=new XMLHttpRequest();x.open('GET','ScheduleAnalyzer.asp?gen=1&t='+new Date().getTime(),true);",
		"x.onload=function(){var r=null;try{r=JSON.parse(x.responseText);}catch(e){}",
		"if(r&&r.rows!=null)location.replace('" + CFG.outFile + "?t='+new Date().getTime()+location.search.replace(/^\\?/,'&').replace(/&t=\\d+/,''));",
		"else{rf.disabled=false;rf.className='ic';alert('Refresh failed: '+(r&&r.err?r.err:'HTTP '+x.status));}};",
		"x.onerror=function(){rf.disabled=false;rf.className='ic';alert('Refresh failed: no response from ScheduleAnalyzer.asp');};x.send();};",
		"window.onload=fit;fit();})();</scr" + "ipt></body></html>");	// tags split: ACP's ASP engine ends server code at a literal script tag
	return H.join("\r\n");
}

// ---- Plain data table (ScheduleAnalyzer.asp?simple=1&cols=...), computed live, not saved ----
function inView(R, v) { return v == "queue" ? R.st >= 0 && R.st <= 2 : v == "other" ? !!R.oth : v == "pending" ? R.st == 0 || R.st == 2 : R.st == 1; }
function viewSort(a, b, v) {
	function n(x) { return x == null || !isFinite(x) ? Infinity : x; }
	var ea = n(a.elig ? a.elig.a : null), eb = n(b.elig ? b.elig.a : null), xa = n(a.exp), xb = n(b.exp);
	if (v == "deferred") return xa - xb || ea - eb;
	return (b.st == 2) - (a.st == 2) || ea - eb || (b.prio || 0) - (a.prio || 0) || xa - xb;
}
function Simple(X, sel, view) {
	var now = X.now, H = [], i, j, k, on = ",plan," + (sel == "all" ? (function () { var a = []; for (var q = 0; q < COLS.length; q++) a.push(COLS[q][0]); return a.join(","); })() : sel) + ",";
	function has(key) { return on.indexOf("," + key + ",") >= 0; }
	function d(ms) { if (ms == null || !isFinite(ms)) return ""; var t = loc(ms); return t.getUTCFullYear() + "-" + p2(t.getUTCMonth() + 1) + "-" + p2(t.getUTCDate()) + " " + hm(ms); }
	function n(v, p) { return v == null || !isFinite(v) ? "" : (+v).toFixed(p); }
	var head = [], body = [];
	function col(key, name, fn) { if (has(key)) { head.push(name); body.push(fn); } }
	col("plan", "Plan", function (R) { return R.plan; }); col("plan", "Project", function (R) { return R.prj; }); col("plan", "Observation", function (R) { return R.obs; });
	col("plan", "Status", function (R) { return (PST[R.st] || R.st) + (R.paused ? ", project disabled" : ""); });
	col("prio", "Prio", function (R) { return R.prio; });
	col("radec", "RA_h", function (R) { return n(R.ra, 4); }); col("radec", "Dec_deg", function (R) { return n(R.dec, 3); }); col("user", "User", function (R) { return R.user; });
	col("alt", "Alt", function (R) { return R.now ? n(R.now.alt, 1) : (R.moving ? "moving" : ""); }); col("alt", "MinAlt", function (R) { return n(R.minEff, 0); });
	col("az", "Az", function (R) { return R.now ? n(R.now.az, 0) : ""; });
	col("az", "HA_now_h", function (R) { return R.now ? n(R.now.hk, 2) : ""; }); col("az", "HA_east_h", function (R) { return n(R.haE, 1); }); col("az", "HA_west_h", function (R) { return n(R.haW, 1); });
	col("air", "AirMass", function (R) { return R.now && isFinite(R.now.X) ? n(R.now.X, 2) : ""; }); col("air", "AirMassMin", function (R) { return n(R.xMin, 2); }); col("air", "AirMassMax", function (R) { return n(R.xMax, 2); });
	col("transit", "Transit", function (R) { return R.now ? d(R.transit) : ""; }); col("transit", "TransitAlt", function (R) { return R.now ? n(R.tAlt, 0) : ""; });
	col("transit", "HA_h", function (R) { return R.now ? n(R.ha, 2) : ""; });
	col("moon", "MoonDist", function (R) { return R.now ? n(R.now.sep, 0) : ""; }); col("moon", "MoonLimit", function (R) { return n(R.mLim, 0); });
	col("moon", "MoonDownNow", function (R) { return R.now ? (R.now.mDown ? "yes" : "no") : ""; }); col("moon", "MoonBlocks", function (R) { return R.now ? (R.moonBlocks ? "yes" : "no") : ""; });
	col("sky", "SkyNow", function (R) { return X.sky.v != null ? SKY[X.sky.v] : ""; }); col("sky", "SkyNeeded", function (R) { return R.c.sc ? SKY[R.c.sc.Condition] || R.c.sc.Condition : ""; });
	col("win", "EligibleFrom", function (R) { return R.elig ? d(R.elig.a) : (R.now ? "never" : ""); }); col("win", "EligibleUntil", function (R) { return R.elig ? (R.elig.z ? d(R.elig.z) : ">" + CFG.hours + "h") : ""; });
	col("win", "UsableH", function (R) { return R.now ? n(R.usableH, 1) : ""; }); col("win", "Tight", function (R) { return R.elig ? (R.tight ? "yes" : "no") : ""; }); col("win", "PlanH", function (R) { return R.now ? n(R.durS / 3600, 2) : ""; });
	col("win", "BlockedBy", function (R) { var c = causes(R), o = R.tooShort ? ["longest stretch " + R.maxRunH.toFixed(1) + " h < plan"] : []; for (var q = 0; q < c.length; q++) o.push(causeLabel(R, c[q].b) + " " + c[q].h.toFixed(1) + " h"); return o.join("; "); });
	col("exp", "Expires", function (R) { return d(R.exp); }); col("exp", "ExpiresInMin", function (R) { return R.exp != null ? Math.round((R.exp - now) / 6e4) : ""; });
	if (has("filt")) for (k = 0; k < X.cols.length; k++) (function (k) { col("filt", X.cols[k] + "_h", function (R) { var F = fhours(R, X); return F.fc[k].p.length ? F.fc[k].h.toFixed(2) : ""; }); })(k);
	col("total", "TotalH", function (R) { return (fhours(R, X).tot / 3600).toFixed(2); }); col("total", "Sets", function (R) { return R.done + "/" + R.sets; });
	col("win", "Reason", function (R) { return locText(R.reason, now); }); col("win", "Problem", function (R) { var w = otherWhy(R, now), o = []; for (var q = 0; q < w.length; q++) o.push(w[q][0] + ": " + w[q][1]); return o.join(" "); }); col("win", "Constraints", function (R) { return limText(R, X, false); });
	H.push("<!DOCTYPE html><html lang=\"en\"><head><meta charset=\"utf-8\"><title>Schedule Analyzer - data</title></head><body>",
		"<p>" + esc(SITE.name || "") + ", generated " + d(now) + " (" + esc(SITE.tzLabel || "site time") + "). All times are site time.</p>");
	if (X.err) H.push("<p>" + esc(X.err) + "</p>");
	var V = [];
	for (i = 0; i < X.rows.length; i++) if (inView(X.rows[i], view)) V.push(X.rows[i]);
	V.sort(function (a, b) { return viewSort(a, b, view); });
	H.push("<p>View: " + view + ", " + V.length + " plans.</p><table border=\"1\" cellspacing=\"0\" cellpadding=\"3\"><thead><tr>");
	for (j = 0; j < head.length; j++) H.push("<th>" + head[j] + "</th>");
	H.push("</tr></thead><tbody>");
	for (i = 0; i < V.length; i++) {
		var r = "<tr>";
		for (j = 0; j < body.length; j++) { var v = body[j](V[i]); r += "<td>" + esc(v == null ? "" : v) + "</td>"; }
		H.push(r + "</tr>");
	}
	H.push("</tbody></table></body></html>");
	return H.join("\r\n");
}

function Generate() {
	var X = Compute();
	if (X.err && FSO.FileExists(OUT)) return { ok: false, rows: null, err: X.err + " (previous report kept)" };
	try { var o = FSO.CreateTextFile(OUT, true); o.Write(Page(X)); o.Close(); }
	catch (e) { return { ok: false, rows: null, err: (X.err ? X.err + "; " : "") + "cannot write " + OUT + ": " + e.message }; }
	return { ok: !X.err, rows: X.rows.length, err: X.err };
}

// ---- Plans maintenance (Scheduler Database object, as sc\seditplan.asp and sc\seditproj.asp) ----
// Plan status: 0 pending, 1 deferred, 2 running, 3 completed, 4 failed, 5 disabled
function jstr(v) { return "\"" + String(v == null ? "" : v).replace(/[\\"]/g, "\\$&").replace(/[\x00-\x1f]/g, " ") + "\""; }
function isAdmin() { try { return !!User.IsAdministrator; } catch (e) { return false; } }
function userName() { try { return String(User.Name); } catch (e) { return "?"; } }
function items(c) { var a = []; for (var e = new Enumerator(c); !e.atEnd(); e.moveNext()) a.push(e.item()); return a; }
function openDB() {	// ACP's connected instance when the Scheduler runs, else our own (as elevdata.asp)
	if (Scheduler.Available) return { db: Scheduler.Database, own: false };
	var d = new ActiveXObject("DC3.Scheduler.Database"); d.Connect(); return { db: d, own: true };
}
function deadPlans() {	// expired (must-start-before or time range passed) or unobservable (never reaches its minimum elevation), and empty plans
	var R = { dead: {}, why: {}, nExp: 0, nUnobs: 0, nDead: 0, bySt: [0, 0, 0, 0, 0, 0], empty: {}, nEmpty: 0, emptyPrj: [], orphan: [] }, now = new Date().getTime(), P = {}, hz = {}, tr = {}, RS, id, k;
	var minAcp = SITE.minElev != null && isFinite(SITE.minElev) ? +SITE.minElev : CFG.minElevDef;
	var DC = new ActiveXObject("ADODB.Connection");
	DC.Open("Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" + CFG.schedDB + ";Mode=Read;");
	try {
		RS = DC.Execute("SELECT ObservationID AS OID, MinElevation AS MinEl FROM Horizon_Constraint;");
		while (!RS.EOF) { hz[RS.Fields.Item("OID").Value] = +RS.Fields.Item("MinEl").Value; RS.MoveNext(); } RS.Close();
		try { RS = DC.Execute("SELECT ObservationID AS OID, LatestJD AS LJD FROM TimeRange_Constraint;");
			while (!RS.EOF) { tr[RS.Fields.Item("OID").Value] = (+RS.Fields.Item("LJD").Value - 2440587.5) * 864e5; RS.MoveNext(); } RS.Close(); } catch (e) {}
		RS = DC.Execute("SELECT Plan.ID AS PID, Plan.Status AS PSt, Plan.LatestTime AS PLate, Observation.ID AS OID, Observation.LatestTime AS OLate, Observation.Declination AS Decl, " +
			"Observation.OrbitalElements AS Orb, Observation.Planet AS Pln FROM Plan INNER JOIN Observation ON Plan.ID = Observation.PlanID WHERE Plan.Status IN (0, 1, 4, 5);");
		while (!RS.EOF) {
			var f = function (n) { return RS.Fields.Item(n).Value; }, pid = f("PID"), oid = f("OID");
			var o = P[pid] || (P[pid] = { st: +f("PSt"), late: utcOfDb(f("PLate")), allExp: true, allLow: true, oz: -Infinity, top: -90, min: 0 });
			var oz = tr[oid] != null ? tr[oid] : Infinity;	// time range constraint (Observation Latest Time is the Scheduler's own start time)
			if (!(oz < now)) o.allExp = false; else o.oz = Math.max(o.oz, oz);
			var moving = String(f("Orb") || "") || String(f("Pln") || "");
			var top = f("Decl") == null || SITE.lat == null ? null : 90 - Math.abs(+f("Decl") - SITE.lat), mn = hz[oid] != null ? hz[oid] : minAcp;
			if (moving || top == null || top >= mn) o.allLow = false; else if (top > o.top) { o.top = top; o.min = mn; }
			RS.MoveNext();
		}
		RS.Close();
		for (id in P) {
			var q = P[id];
			if ((q.late != null && q.late < now) || q.allExp) { R.dead[id] = "expired"; R.why[id] = q.late != null && q.late < now ? "its must-start-before time " + dtm(q.late, now) + " has passed" : "the time range of its observations ended " + dtm(q.oz, now); R.nExp++; R.nDead++; R.bySt[q.st]++; }
			else if (q.allLow) { R.dead[id] = "unobservable"; R.why[id] = "it never reaches its minimum elevation of " + Math.round(q.min) + "\u00b0 from this site (highest " + Math.round(q.top) + "\u00b0, at transit)"; R.nUnobs++; R.nDead++; R.bySt[q.st]++; }
		}
		RS = DC.Execute("SELECT Plan.ID AS PID FROM Plan WHERE Plan.Status <> 2 AND Plan.ID NOT IN (SELECT Observation.PlanID FROM Observation INNER JOIN Image_ ON Image_.ObservationID = Observation.ID);");
		while (!RS.EOF) { k = RS.Fields.Item("PID").Value; if (!R.dead[k]) { R.empty[k] = 1; R.nEmpty++; } RS.MoveNext(); }
		RS.Close();
		RS = DC.Execute("SELECT Plan.ID AS PID FROM Plan WHERE Plan.Status <> 2 AND Plan.ProjectID NOT IN (SELECT ID FROM Project);");	// orphans: their project no longer exists
		while (!RS.EOF) { R.orphan.push(RS.Fields.Item("PID").Value); RS.MoveNext(); }
		RS.Close();
		RS = DC.Execute("SELECT Project.ID AS RID, Project.Name AS RName, User_.Name AS UName FROM Project LEFT JOIN User_ ON Project.UserID = User_.ID WHERE Project.ID NOT IN (SELECT ProjectID FROM Plan);");
		while (!RS.EOF) { R.emptyPrj.push({ id: RS.Fields.Item("RID").Value, name: RS.Fields.Item("RName").Value, user: RS.Fields.Item("UName").Value }); RS.MoveNext(); }
		RS.Close();
	} finally { DC.Close(); }
	return R;
}
function maintScan(DB) {
	var S = { prj: [], projects: 0, plans: 0, running: 0, pending: 0, deferred: 0, completed: 0, failed: 0, disabled: 0, empty: 0, emptyNow: 0 }, c, R, i, j;
	try { c = DB.Projects(); } catch (e) { c = DB.Projects; }
	R = items(c);
	for (i = 0; i < R.length; i++) {
		var pl = items(R[i].Plans), o = { R: R[i], pl: [], notDone: 0 };
		for (j = 0; j < pl.length; j++) {
			var st = +pl[j].Status;
			o.pl.push({ P: pl[j], st: st }); S.plans++;
			if (st != 3) o.notDone++;
			S[["pending", "deferred", "running", "completed", "failed", "disabled"][st] || "pending"]++;
		}
		if (!o.notDone) S.empty++;			// no plans left once completed plans are deleted
		if (!pl.length) S.emptyNow++;
		S.projects++; S.prj.push(o);
	}
	return S;
}
function backupDB() {	// copy SchedulerData.mdb next to it; any failure stops the action
	var d = loc(new Date().getTime()), ts = d.getUTCFullYear() + p2(d.getUTCMonth() + 1) + p2(d.getUTCDate()) + "-" + p2(d.getUTCHours()) + p2(d.getUTCMinutes()) + p2(d.getUTCSeconds());
	var bk = CFG.schedDB.replace(/\.mdb$/i, "") + "-backup-" + ts + ".mdb";
	if (FSO.FileExists(bk)) throw "a backup with the same time stamp exists, try again in a second; nothing changed";
	try { FSO.CopyFile(CFG.schedDB, bk, false); } catch (e) { throw "backup copy failed (" + e.message + "), nothing changed"; }
	if (!FSO.FileExists(bk)) throw "backup copy not found, nothing changed";
	return bk;
}
function nameTime(nm) {	// time stamp in a backup name (site time) -> ms; Windows copies keep the source file's date
	var m = /-(\d{4})(\d\d)(\d\d)-(\d\d)(\d\d)(\d\d)\.mdb$/i.exec(nm);
	if (!m) return null;
	var u = Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +m[6]);
	return u - SITE.offsetAt(u) * 36e5;
}
function lastBackup() {	// newest backup of SchedulerData.mdb: name, date, size, count
	var dir = FSO.GetParentFolderName(CFG.schedDB), base = FSO.GetBaseName(CFG.schedDB).toLowerCase() + "-backup-", b = null, n = 0;
	for (var e = new Enumerator(FSO.GetFolder(dir).Files); !e.atEnd(); e.moveNext()) {
		var f = e.item(), nm = String(f.Name).toLowerCase();
		if (nm.indexOf(base) != 0 || !/-\d{8}-\d{6}\.mdb$/.test(nm)) continue;
		n++; if (!b || nm > b.nm) b = { nm: nm, name: String(f.Name), path: String(f.Path), t: nameTime(nm) || new Date(f.DateLastModified).getTime(), mb: f.Size / 1048576, size: +f.Size };
	}
	return b ? { name: b.name, path: b.path, size: b.size, when: dtm(b.t, new Date().getTime()), mb: b.mb.toFixed(1), n: n } : { n: 0 };
}
function pruneBackups() {	// delete backups and pre-restore copies older than CFG.backupDays, never the newest backup
	var dir = FSO.GetParentFolderName(CFG.schedDB), base = FSO.GetBaseName(CFG.schedDB).toLowerCase(), L = [], n = 0, i, newest = null;
	for (var e = new Enumerator(FSO.GetFolder(dir).Files); !e.atEnd(); e.moveNext()) {
		var f = e.item(), nm = String(f.Name).toLowerCase(), k = nm.indexOf(base + "-backup-") == 0 ? "b" : nm.indexOf(base + "-prerestore-") == 0 ? "r" : "";
		if (!k || !/-\d{8}-\d{6}\.mdb$/.test(nm)) continue;
		L.push({ f: f, nm: nm, k: k, t: nameTime(nm) || new Date(f.DateLastModified).getTime() });
		if (k == "b" && (!newest || nm > newest)) newest = nm;
	}
	for (i = 0; i < L.length; i++) if (L[i].nm != newest && new Date().getTime() - L[i].t > CFG.backupDays * 864e5) try { L[i].f.Delete(); n++; } catch (e) {}
	return n;
}
function maintLog(t) {
	try { var f = FSO.OpenTextFile(FSO.GetParentFolderName(CFG.schedDB) + "\\PlansMaintenance.log", 8, true); f.WriteLine(dtm(new Date().getTime(), 0) + "  " + userName() + "  " + t); f.Close(); } catch (e) {}
}
function Maint(op, opts) {
	var D = openDB(), DB = D.db, S, n = { del: 0, res: 0, prj: 0, dead: 0, emp: 0 }, msg = "", bk, i, j, Z = null;
	function has(k) { return ("," + opts + ",").indexOf("," + k + ",") >= 0; }
	try {
		S = maintScan(DB);
		var why = maintAllowed(op);
		if (why) throw why;
		if (op == "all" && S.running) throw "a plan is running; try again when it has finished";
		if (op == "clean") Z = deadPlans();	// read before the backup: any error stops here, nothing changed
		bk = backupDB();
		try { n.pruned = pruneBackups(); } catch (e) { n.pruned = 0; }
		DB.BeginTransaction();				// as the stock pages: preserve database integrity
		try {
			if (op == "clean") {
				for (i = 0; i < S.prj.length; i++) {
					var o = S.prj[i], left = 0;
					for (j = 0; j < o.pl.length; j++) {
						var q = o.pl[j];
						if (q.st == 2) { left++; continue; }			// never touch a running plan
						if (q.st == 3 && has(1)) { DB.DeletePlan(q.P); n.del++; continue; }
						if (Z && has(6) && Z.dead[q.P.ID]) { DB.DeletePlan(q.P); n.dead++; continue; }
						if (Z && has(2) && Z.empty[q.P.ID]) { DB.DeletePlan(q.P); n.emp++; continue; }
						if (!(Z && Z.dead[q.P.ID]) && ((q.st == 4 && has(3)) || (q.st == 1 && has(4)) || (q.st == 5 && has(5)))) { q.P.Resubmit(); n.res++; }	// expired or unobservable: not resubmitted
						left++;
					}
					if (has(2) && !left) { DB.DeleteProject(o.R); n.prj++; }
				}
				if (has(2) && Z) for (i = 0; i < Z.orphan.length; i++) { try { DB.DeletePlan(DB.Plan(Z.orphan[i])); n.emp++; } catch (e) {} }	// orphan plans: not reachable through the projects
				msg = n.del + " completed plans deleted, " + (has(6) ? n.dead + " expired or unobservable plans deleted, " : "") + n.emp + " empty plans and " + n.prj + " empty projects deleted, " + n.res + " plans resubmitted.";
			} else {
				for (i = 0; i < S.prj.length; i++) { n.prj++; n.del += S.prj[i].pl.length; DB.DeleteProject(S.prj[i].R); }
				msg = n.prj + " projects and " + n.del + " plans deleted.";
			}
			DB.CommitTransaction();
		} catch (e) { try { DB.RollbackTransaction(); } catch (e2) {} throw "database error, changes rolled back: " + (e.description || e.message || e); }
	} finally { if (D.own) try { DB.Disconnect(); } catch (e) {} }
	maintLog((op == "clean" ? "Clean plans (options " + opts + "): " : "Delete all plans: ") + msg + " Backup " + bk + (n.pruned ? "; " + n.pruned + " old backups deleted" : ""));
	if (n.pruned) msg += " " + n.pruned + (n.pruned == 1 ? " backup" : " backups") + " older than " + CFG.backupDays + " days deleted.";
	Generate();
	return { msg: msg, backup: bk };
}
function lockFile() { return CFG.schedDB.replace(/\.mdb$/i, "") + ".ldb"; }
function schedRunning() { try { return !!Scheduler.Available; } catch (e) { return false; } }
function MaintRequest() {
	var post = String(Request.ServerVariables("REQUEST_METHOD")).toLowerCase() == "post";
	function fv(k) { var v = ""; try { v = Request.Form(k).Item; } catch (e) {} return v == null || String(v) == "undefined" ? "" : String(v); }
	var op = post ? fv("maint") : qs("maint");
	Response.ContentType = "application/json";
	if (!isAdmin()) { Response.Write("{\"ok\":false,\"admin\":false,\"err\":\"Only an ACP administrator can do this.\"}"); return; }
	if (op == "who") { Response.Write("{\"ok\":true,\"admin\":true}"); return; }
	try {
		if (op == "info") {
			var running = schedRunning(), locked = FSO.FileExists(lockFile());	// before our own connection makes a lock file
			var D = openDB(), S;
			try { S = maintScan(D.db); } finally { if (D.own) try { D.db.Disconnect(); } catch (e) {} }
			Response.Write("{\"ok\":true,\"admin\":true,\"disp\":" + jstr(dispatcher()) + ",\"projects\":" + S.projects + ",\"plans\":" + S.plans + ",\"running\":" + S.running +
				",\"pending\":" + S.pending + ",\"deferred\":" + S.deferred + ",\"completed\":" + S.completed + ",\"failed\":" + S.failed + ",\"disabled\":" + S.disabled +
				",\"empty\":" + S.empty + ",\"emptyNow\":" + S.emptyNow + (function () { try { var Z = deadPlans(); return ",\"dead\":" + Z.nDead + ",\"deadExp\":" + Z.nExp + ",\"deadUnobs\":" + Z.nUnobs + ",\"deadSt\":[" + Z.bySt.join(",") + "],\"emptyPlans\":" + (Z.nEmpty + Z.orphan.length) + ",\"orphans\":" + Z.orphan.length; } catch (e) { return ",\"dead\":0,\"deadExp\":0,\"deadUnobs\":0,\"deadSt\":[0,0,0,0,0,0],\"emptyPlans\":0"; } })() + ",\"db\":" + jstr(CFG.schedDB) + ",\"schedRunning\":" + running + ",\"locked\":" + locked + ",\"noClean\":" + jstr(maintAllowed("clean")) + ",\"noAll\":" + jstr(maintAllowed("all")) +
				",\"bk\":" + (function () { try { var b = lastBackup(); return b.n ? "{\"name\":" + jstr(b.name) + ",\"when\":" + jstr(b.when) + ",\"mb\":" + b.mb + ",\"n\":" + b.n + "}" : "null"; } catch (e) { return "null"; } })() + "}");
			return;
		}
		if (!post) throw "changes must be sent from the Plans maintenance panel";
		if (op == "savecols") {	// display defaults for everyone (Options menu, Save as default)
			var keys = {}, ok = [], c = fv("cols").toLowerCase().split(","), v = /^(pending|other)$/.test(fv("view")) ? fv("view") : "deferred";
			for (var q = 0; q < COLS.length; q++) keys[COLS[q][0]] = 1;
			for (q = 0; q < c.length; q++) if (keys[c[q]]) ok.push(c[q]);
			var dn = dtm(new Date().getTime(), new Date().getTime()), out = "{\"cols\":\"" + ok.join(",") + "\",\"view\":\"" + v + "\",\"saved\":" + jstr(dn) + ",\"by\":" + jstr(userName()) + "}";
			var f = FSO.CreateTextFile(ROOT + "\\ac\\ScheduleAnalyzer-defaults.txt", true); f.Write(out); f.Close();
			CFG.cols = ok.join(","); CFG.view = v; DEFS.saved = dn; DEFS.by = userName();
			Generate();
			Response.Write("{\"ok\":true}"); return;
		}
		var want = op == "clean" ? "CLEAN" : op == "all" ? "DELETE ALL" : null;
		if (!want) throw "unknown action";
		if (fv("confirm") != want) throw "confirmation missing";
		var r = Maint(op, fv("opts").replace(/[^0-9,]/g, ""));
		Response.Write("{\"ok\":true,\"msg\":" + jstr(r.msg) + ",\"backup\":" + jstr(r.backup) + "}");
	} catch (e) { Response.Write("{\"ok\":false,\"admin\":true,\"err\":" + jstr(e.description || e.message || e) + "}"); }
}

// ---- Request ----
function qs(k) { var v = Request.QueryString(k); return v == null ? "" : String(v) == "undefined" ? "" : String(v); }
var gen = qs("gen") == "1", simple = qs("simple") == "1", res = null;
Response.Expires = -1;
if (qs("maint") || String(Request.ServerVariables("REQUEST_METHOD")).toLowerCase() == "post") MaintRequest();
else if (simple) {
	Response.ContentType = "text/html";
	var vw = qs("view").toLowerCase();
	Response.Write(Simple(Compute(), (qs("cols") || CFG.cols).replace(/[^a-z,]/gi, "").toLowerCase(), /^(deferred|pending|other|queue)$/.test(vw) ? vw : CFG.view));
} else {
	var stale = false;
	if (!gen && CFG.autoRefreshMin > 0 && FSO.FileExists(OUT)) try { stale = new Date().getTime() - new Date(FSO.GetFile(OUT).DateLastModified).getTime() > CFG.autoRefreshMin * 6e4; } catch (e) {}
	if (gen || stale || !FSO.FileExists(OUT)) res = Generate();
	if (gen) {
		Response.ContentType = "application/json";
		Response.Write("{\"ok\":" + res.ok + ",\"rows\":" + (res.rows == null ? "null" : res.rows) + ",\"err\":" +
			(res.err ? "\"" + String(res.err).replace(/[\\"]/g, "\\$&").replace(/[\x00-\x1f]/g, " ") + "\"" : "null") + "}");
	} else {
		Response.ContentType = "text/html";
		if (FSO.FileExists(OUT)) Response.Write(FSO.OpenTextFile(OUT, 1).ReadAll());
		else Response.Write("<p>" + esc(res && res.err || "ScheduleAnalyzer.html could not be created") + "</p>");
	}
}
%>
