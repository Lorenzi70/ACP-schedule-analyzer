# Schedule Analyzer for ACP

A web tiddler for the [ACP Observatory Control](https://acpx.dc3.com/) web UI that shows every ACP Scheduler plan in one table: what can run tonight, when, and why the rest cannot. It also lets administrators clean up the Scheduler database.

Author: Marco Lorenzi, [www.glitteringlights.com](https://www.glitteringlights.com)
Based on `GenDeferredPlans.vbs`, `CleanScheduler.vbs` and `EmptyScheduler.vbs` by Angus Lau.

## About ACP

[ACP Observatory Control](https://acpx.dc3.com/) by DC-3 Dreams is Windows software that runs a robotic or remote observatory. It controls the telescope mount, camera, focuser, rotator, dome or roof and weather safety through ASCOM. It runs imaging plans, and with **ACP Scheduler** it decides by itself what to observe each night. ACP includes a built-in web server with a browser interface. Its pages, called *tiddlers*, can be added and edited by the user. This project is one such add-on: it is installed in ACP's web folder (`C:\Users\Public\Documents\ACP Web Data\Doc Root\ac\`) and appears as a page in the ACP web UI.

## What it does

- Reads the ACP Scheduler database (`SchedulerData.mdb`, schema 2.7 / Scheduler 9.x) **read-only** and builds `ScheduleAnalyzer.html`.
- For each plan it shows the eligible window for the coming night, filters, exposures, priority and status, and it marks windows that are too short as "tight".
- It checks these constraints: horizon, Moon avoidance, Moon down, hour angle, airmass, airmass range, time range, and the earliest/latest times of plans and observations.
- It reads the Scheduler's own Sun/Moon limits and ACP Sequencer timings from `Scheduler.exe.xml`.
- Filter names come from the ACP imager. Filters used by plans but missing from the camera are marked "?".
- It follows the colours and font of the ACP theme. You can choose the columns, and administrators can use **Save as default**.
- **Plans maintenance** (administrators only, checked on the server): it cleans completed plans or deletes all plans through the Scheduler's own Database object. A backup of `SchedulerData.mdb` is made first, and old backups are deleted after a set number of days.

## Files

| File | Where it goes |
|---|---|
| `ac/ScheduleAnalyzer.asp` | `C:\Users\Public\Documents\ACP Web Data\Doc Root\ac\` |
| `ac/site.asp` | same folder (site location and time zone, shared with the other tiddlers) |
| `ac/site.txt` | same folder: **sample**, edit it with your own site (fallback values only) |

These files are created by the tiddler itself: `ScheduleAnalyzer.html`, `ScheduleAnalyzer-defaults.txt` and `filters-cache.txt`.

## Install

1. Copy the three files from `ac/` to `C:\Users\Public\Documents\ACP Web Data\Doc Root\ac\`. If you already have `site.asp` and `site.txt` from another of my tiddlers, keep yours.
2. Check the `CFG` block at the top of `ScheduleAnalyzer.asp`. The most important setting is `schedDB`, the path to `SchedulerData.mdb`.
3. In the ACP web UI (author mode), create a tiddler `ScheduleAnalyzer` with this body:

   ```
   <html><iframe src="/ac/ScheduleAnalyzer.asp?v=1.0" style="width:100%;height:900px;border:0" title="Schedule Analyzer"></iframe></html>
   ```

4. Save the tiddler and add it to the menu.

Raise `?v=` whenever you update the files, so the browser does not show a cached old page.

## Useful URLs

- `/ac/ScheduleAnalyzer.asp`: the page (rebuilt when older than `CFG.autoRefreshMin`)
- `/ac/ScheduleAnalyzer.asp?gen=1`: rebuild now, returns JSON
- `/ac/ScheduleAnalyzer.asp?simple=1&cols=all`: plain data table, computed live

## Requirements

ACP Observatory Control with ACP Scheduler 9.x on Windows.

## Licence

MIT, see [LICENSE](LICENSE).
