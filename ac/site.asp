<%@LANGUAGE="JSCRIPT"%><%
//
//	site.asp - observatory site as JSON for the ACP web tiddlers (M. Lorenzi, Oct 2026)
//
//	Live values from ACP / telescope / observatory PC first, then ac\site.txt for anything they cannot supply.
//
//	name, lat, lon, elev   site (degrees N+ / E+, metres)
//	tz, dstH, hasDst       standard-time offset (hours from UTC, east +), size of daylight saving, site uses DST
//	dst, utcOffset         1 if daylight saving is in force now, total offset now (tz + dst * dstH)
//	tzLabel, tzName, tzWin "UTC+11", IANA name from site.txt (tzname), Windows time zone name
//	tzTable                [[ms, offsetHours], ...] offset changes from 30 days ago to 400 days ahead;
//	                       offset at time ms = last entry with entry[0] <= ms
//	jd, lst, minElev, temp Julian Date, local sidereal time (h), ACP minimum elevation, temperature (C)
//	prefer                 acp | telescope (site.txt "prefer")
//	scope                  telescope's own values {connected, lat, lon, elev}, null if not connected
//	warn                   list of problems found (telescope site differs, time zone mismatch, ...)
//	src                    where each value came from: acp, registry, telescope, cache, clock, file
//
//	Last good telescope values are saved in ac\site-cache.txt (used when the telescope is disconnected).
//
//	---- SiteInfo(): copy it into other .asp files as needed (skychart.asp has an older version) ----
function SiteInfo() {
	var S = {}, src = {}, W = [], K = ["HKLM\\SOFTWARE\\Denny\\ACP\\Observatory\\", "HKLM\\SOFTWARE\\Wow6432Node\\Denny\\ACP\\Observatory\\"];
	function trim(s) { return String(s).replace(/^\s+|\s+$/g, ""); }
	function ok(v) { return v != null && v !== "" && !(typeof v == "number" && !isFinite(v)); }
	function num(v) { var n = parseFloat(v); return isFinite(n) ? n : null; }
	function set(k, v, s) { if (!ok(S[k]) && ok(v)) { S[k] = v; src[k] = s; } }
	function dms(v) { var p = trim(v).split(/[\s:]+/), g = /^-/.test(p[0]) ? -1 : 1; return g * (Math.abs(parseFloat(p[0])) + (parseFloat(p[1]) || 0) / 60 + (parseFloat(p[2]) || 0) / 3600); }
	function lab(h) { var a = Math.abs(h), H = Math.floor(a), M = Math.round((a - H) * 60); return (h < 0 ? "-" : "+") + H + (M ? ":" + (M < 10 ? "0" : "") + M : ""); }
	function adiff(a, b) { return Math.abs(((a - b) % 360 + 540) % 360 - 180); }
	var SH = null, FSO = null;
	try { SH = new ActiveXObject("WScript.Shell"); } catch (e) {}
	try { FSO = new ActiveXObject("Scripting.FileSystemObject"); } catch (e) {}
	function reg(n) { for (var i = 0; SH && i < K.length; i++) try { var v = SH.RegRead(K[i] + n); if (ok(trim(v))) return trim(v); } catch (e) {} return null; }
	function readKV(path) {	// key = value file, ; starts a comment
		var o = {};
		try { var t = FSO.OpenTextFile(path, 1).ReadAll().split("\n");
			for (var i = 0; i < t.length; i++) { var l = trim(t[i].replace(/;.*$/, "")), p = l.indexOf("="); if (p > 0) o[trim(l.substr(0, p)).toLowerCase()] = trim(l.substr(p + 1)); }
		} catch (e) {}
		return o;
	}
	var root = "C:\\Users\\Public\\Documents\\ACP Web Data\\Doc Root";
	try { root = String(Util.Prefs.WebRoot).replace(/\\$/, ""); } catch (e) {}
	var F = readKV(root + "\\ac\\site.txt"), cacheFile = root + "\\ac\\site-cache.txt", C = readKV(cacheFile);
	var prefer = S.prefer = /^tel/i.test(F.prefer || "") ? "telescope" : "acp";

	// ---- Telescope: own values, checked (0/0, out of range and elevation 0 are treated as unknown) ----
	var T = { connected: false, lat: null, lon: null, elev: null };
	try { T.connected = !!Telescope.Connected; } catch (e) {}
	if (T.connected) {
		try { T.lat = num(Telescope.SiteLatitude); } catch (e) {}
		try { T.lon = num(Telescope.SiteLongitude); } catch (e) {}
		try { T.elev = num(Telescope.SiteElevation); } catch (e) {}
	}
	var tOK = T.connected && T.lat != null && T.lon != null && Math.abs(T.lat) <= 90 && Math.abs(T.lon) <= 180 && !(T.lat == 0 && T.lon == 0);
	var tElev = tOK && T.elev != null && T.elev != 0 && T.elev > -500 && T.elev < 9000 ? T.elev : null;
	if (T.connected && !tOK) W.push("telescope site ignored (missing or invalid): " + T.lat + ", " + T.lon);
	S.scope = T.connected ? T : null;
	if (tOK && (num(C.latitude) !== T.lat || num(C.longitude) !== T.lon || num(C.elevation) !== tElev)) try {	// save only when changed
		var f = FSO.CreateTextFile(cacheFile, true);
		f.Write("; Last good telescope site, written by site.asp - do not edit\r\nlatitude = " + T.lat + "\r\nlongitude = " + T.lon +
			"\r\nelevation = " + (tElev == null ? "" : tElev) + "\r\nsaved = " + new Date().toUTCString() + "\r\n");
		f.Close();
	} catch (e) {}

	// ---- Name ----
	try { set("name", trim(Util.Prefs.SiteName || ""), "acp"); } catch (e) {}
	set("name", reg("Name"), "registry");
	set("name", F.name, "file");

	// ---- Location: site.txt "prefer" decides whether ACP or the telescope comes first ----
	var A = {}, R = {}, r;
	try { A.lat = num(Util.NewCTHereAndNow().Latitude); } catch (e) {}
	try { var d = (Util.NowLST() - Util.Julian_GMST(Util.SysJulianDate)) * 15; A.lon = Math.round((((d % 360) + 540) % 360 - 180) * 1e4) / 1e4; } catch (e) {}
	if ((r = reg("Latitude")) != null) R.lat = dms(r);
	if ((r = reg("Longitude")) != null) R.lon = dms(r);
	R.elev = num(reg("Elevation"));
	if (prefer == "telescope" && tOK) { set("lat", T.lat, "telescope"); set("lon", T.lon, "telescope"); }
	set("lat", A.lat, "acp"); set("lat", R.lat, "registry");
	set("lon", R.lon, "registry"); set("lon", A.lon, "acp");
	if (tOK) { set("lat", T.lat, "telescope"); set("lon", T.lon, "telescope"); }
	set("lat", num(C.latitude), "cache"); set("lon", num(C.longitude), "cache");
	set("lat", num(F.latitude), "file"); set("lon", num(F.longitude), "file");
	set("elev", tElev, "telescope"); set("elev", R.elev, "registry"); set("elev", num(C.elevation), "cache"); set("elev", num(F.elevation), "file");
	if (tOK && ok(S.lat) && ok(S.lon) && src.lat != "telescope" && (Math.abs(T.lat - S.lat) > 0.01 || adiff(T.lon, S.lon) > 0.01))
		W.push("telescope site " + T.lat + ", " + T.lon + " differs from " + src.lat + " site " + S.lat + ", " + S.lon);

	// ---- Time zone: observatory PC clock (Windows time zone incl. DST), or site.txt when tzsource = file ----
	var TZ = "HKLM\\SYSTEM\\CurrentControlSet\\Control\\TimeZoneInformation\\";
	S.tzWin = null; try { S.tzWin = trim(SH.RegRead(TZ + "TimeZoneKeyName")) || null; } catch (e) {}
	var fTz = num(F.timezone), fDst = /^(y|yes|1|true)$/i.test(F.daylight || ""), useFile = /^file$/i.test(F.tzsource || ""), off;
	if (useFile && fTz == null) { W.push("tzsource = file but no timezone in site.txt: PC clock used"); useFile = false; }
	if (!useFile) {
		off = function (ms) { return -new Date(ms).getTimezoneOffset() / 60; };
		var y = new Date().getFullYear(), o1 = off(Date.UTC(y, 0, 15)), o2 = off(Date.UTC(y, 6, 15));
		S.tz = Math.min(o1, o2); S.dstH = Math.abs(o1 - o2); src.tz = "clock";
		var b = null; try { b = +SH.RegRead(TZ + "Bias"); if (b > 2147483647) b -= 4294967296; } catch (e) { b = null; }
		if (b != null && isFinite(b) && -b / 60 != S.tz) W.push("Windows time zone UTC" + lab(-b / 60) + " differs from the web server clock UTC" + lab(S.tz) + ": restart ACP after changing the time zone");
		if (fTz != null && fTz != S.tz) W.push("PC clock is UTC" + lab(S.tz) + " but site.txt timezone is UTC" + lab(fTz) + ": set tzsource = file if the PC does not run on site time");
	} else {	// site.txt: daylight = yes uses EU-style rule north (last Sun Mar - last Sun Oct), AU-style south (1st Sun Oct - 1st Sun Apr)
		S.tz = fTz; S.dstH = fDst ? 1 : 0; src.tz = "file";
		var rule = !(S.lat < 0) ? { s: { m: 3, d: 5, h: 2 }, e: { m: 10, d: 5, h: 3 } } : { s: { m: 10, d: 1, h: 2 }, e: { m: 4, d: 1, h: 3 } };
		var trans = function (y, q, offH) {	// q.d-th Sunday (5 = last) of month q.m at q.h local time, as UTC ms
			var f = new Date(Date.UTC(y, q.m - 1, 1)).getUTCDay(), L = new Date(Date.UTC(y, q.m, 0)).getUTCDate(), day = 1 + (7 - f) % 7 + 7 * (q.d - 1);
			while (day > L) day -= 7;
			return Date.UTC(y, q.m - 1, day, q.h) - offH * 3600000;
		};
		off = function (ms) {
			if (!fDst) return S.tz;
			var y = new Date(ms).getUTCFullYear(), a = trans(y, rule.s, S.tz), z = trans(y, rule.e, S.tz + 1);
			return S.tz + ((a < z ? (ms >= a && ms < z) : !(ms >= z && ms < a)) ? 1 : 0);
		};
	}
	var now = new Date().getTime();
	src.dst = src.dstH = src.utcOffset = src.tzTable = src.tz;
	S.hasDst = S.dstH > 0;
	S.utcOffset = off(now);
	S.dst = S.utcOffset != S.tz ? 1 : 0;
	S.tzLabel = "UTC" + lab(S.utcOffset);
	set("tzName", F.tzname, "file"); if (!ok(S.tzName)) S.tzName = null;
	// Offset changes: daily scan, each change located to the minute
	var t0 = Math.floor((now - 30 * 864e5) / 6e4) * 6e4, p = off(t0), tab = [[t0, p]];
	for (var t = t0 + 864e5; t <= now + 400 * 864e5; t += 864e5) {
		var o = off(t);
		if (o != p) {
			var lo = t - 864e5, hi = t;
			while (hi - lo > 6e4) { var m = Math.floor((lo + hi) / 2); if (off(m) == p) lo = m; else hi = m; }
			tab.push([Math.floor(hi / 6e4) * 6e4, o]); p = o;
		}
	}
	S.tzTable = tab;
	S.offsetAt = off;	// for .asp pages: UTC offset in hours at UTC time ms

	// ---- Time, ACP limits, temperature ----
	try { S.jd = Util.SysJulianDate; } catch (e) { S.jd = now / 86400000 + 2440587.5; }
	try { S.lst = Util.NowLST(); } catch (e) {}
	try { S.minElev = Util.Prefs.MinimumElevation; } catch (e) {}
	try { set("temp", num(Util.Prefs.SiteTemperature), "acp"); } catch (e) {}
	set("temp", num(F.temperature), "file");

	S.warn = W;
	S.src = src;
	return S;
}
//	-------------------------------------------------------------------------------------------

function J(v) {	// JSON writer (functions skipped)
	if (v == null || (typeof v == "number" && !isFinite(v))) return "null";
	if (typeof v == "number" || typeof v == "boolean") return String(v);
	if (typeof v == "string") return '"' + v.replace(/[\\"]/g, "\\$&").replace(/[\x00-\x1f]/g, " ") + '"';
	var o = [];
	if (v instanceof Array) { for (var i = 0; i < v.length; i++) o.push(J(v[i])); return "[" + o.join(",") + "]"; }
	for (var k in v) if (typeof v[k] != "function") o.push(J(k) + ":" + J(v[k]));
	return "{" + o.join(",") + "}";
}
var S = SiteInfo(), k = ["name", "lat", "lon", "elev", "tz", "dst", "dstH", "hasDst", "utcOffset", "tzLabel", "tzName", "tzWin", "tzTable",
	"jd", "lst", "minElev", "temp", "prefer", "scope", "warn", "src"], o = [];
for (var i = 0; i < k.length; i++) o.push('"' + k[i] + '":' + J(S[k[i]]));
Response.ContentType = "application/json";
Response.Expires = -1;
Response.Write("{" + o.join(",") + "}");
%>
