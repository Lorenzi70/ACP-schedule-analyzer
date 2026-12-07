# Schedule Analyzer for ACP — v1.0

The ACP Scheduler queue viewer and maintenance tiddler for the ACP web UI.

**Author:** Marco Lorenzi, [www.glitteringlights.com](https://www.glitteringlights.com). MIT licence.

## About ACP

[ACP Observatory Control](https://acpx.dc3.com/) by DC-3 Dreams is Windows software that runs a robotic or remote observatory. It controls these through ASCOM:

- the telescope mount;
- the camera, focuser and rotator;
- the dome or roof;
- weather safety.

ACP runs imaging plans, and with **ACP Scheduler** it decides by itself what to observe each night.

ACP has a built-in web server with a browser interface. The pages of that interface are called *tiddlers*, and users can add and edit them. This project is one such add-on. It is installed in ACP's web folder (`C:\Users\Public\Documents\ACP Web Data\Doc Root\ac\`) and appears as a page in the ACP web UI.

## In short

Schedule Analyzer shows the whole ACP Scheduler queue in one table on the ACP web site:
- which plans can run tonight;
- when they can run, and for how long;
- why the others cannot.

It also lets ACP administrators clean the Scheduler database with a few clicks. A backup is made first.

It only reads the Scheduler database to build the page, so viewing it never changes anything and does not disturb the Scheduler. It also works when Scheduler.exe is not running. ACP is still needed, because it is the web server.

## The three views

| View | Shows |
|---|---|
| **Deferred** | Plans the Scheduler has deferred, with:<ul><li>the Scheduler's own reason (times converted to site time);</li><li>**Next Scheduling**, when the Scheduler will look at the plan again.</li></ul>Rows whose Next Scheduling time has passed are highlighted; they are looked at again at the next scheduling cycle. |
| **Pending** | Plans waiting to be scheduled. The running plan is shown on top, with a box around the whole row. |
| **Other** | Plans that cannot run. Each one shows what is wrong and which maintenance option handles it. These are:<ul><li>completed plans;</li><li>failed plans (with the failure reason);</li><li>disabled plans;</li><li>expired plans (the must-start-before time or the time range has passed);</li><li>unobservable plans (the target never reaches the plan's minimum elevation from this site);</li><li>empty plans (nothing to take) and empty projects;</li><li>orphan plans, whose project no longer exists (the Schedule Browser cannot show them).</li></ul> |

The title shows the view and the number of plans, e.g. "Deferred: 54".

## The header

- **Site:** name, latitude, longitude, elevation and local sidereal time.
- **Sun:** the Sun's altitude, and tonight's dark period to the minute. The dark period is when the Sun is below the Scheduler's own Sun Down Altitude, read from `Scheduler.exe.xml`.
- **Moon:** altitude (up or down), illumination and age.
- **Filters:** from the imager's filter wheel; if not available, the last list seen; if not available, the filters used by the plans.
- **Scheduler:** the dispatcher state (Sleeping, Scheduling, Observing, Disabled, not running…), the database size and the time of its last change.
- **Queue:**
  - pending, deferred (and how many are past their Next Scheduling time) and running;
  - outside the queue: completed, failed and disabled;
  - how many plans are eligible now and in the next 24 hours.
- **Warnings** appear only when something needs attention:
  - `SchedulerData.mdb` is larger than 100 MB (adjustable). The warning includes the JetComp compact procedure, because a Jet database never gives freed space back.
  - `Scheduler.exe.xml` is missing, empty or damaged, or its backup is missing.
  - There is a site or time zone problem.
- **"generated … (n min ago)":** the age of the page, shown in red when it is old.

## The columns

Plan is always shown. You choose the other columns with the gear button (Options). The default set is Prio, RA / Dec, Obj Altitude, Moon Avoid, Total, and Next eligible / Reason.

| Column | Content |
|---|---|
| Plan | The plan name. Below it: the project, the observation and the status. |
| Prio | Base priority. |
| RA / Dec | Target position (J2000). Planets and orbital elements are shown as moving targets, not computed. |
| User | The Scheduler user who owns the project. |
| Obj Altitude | **Now:** the altitude now, with an arrow for rising or setting. **Set:** the plan's minimum elevation (* = ACP's default, used when the plan has none). |
| Az | The azimuth now. With an hour angle constraint, also the hour angle now and the plan's east/west limits. |
| AirMass | The airmass now (Hardie formula, as the Scheduler uses) and the plan's limit or range. |
| Transit | The next meridian transit, the altitude at transit, and the hour angle. |
| Moon Avoid | **Now:** the distance from the Moon, and whether the Moon is up or down. **Set:** the avoidance limit for today's Moon age, from the plan's Lorentzian (distance, width in days); or "Moon down" when the plan requires it. |
| Sky Condition | The sky condition now (from the Scheduler's sky condition server, or the value set in the Scheduler), against the minimum the plan needs. |
| Next Scheduling | When the Scheduler will look at a deferred plan again. |
| Filter columns | Planned hours per filter, for all sets. Below: count × exposure. A filter used by a plan but not on the filter wheel is marked "?". |
| Total | Planned hours of the whole plan, and sets done / sets. |
| Next eligible / Reason | **Line 1:** when the plan can start in the next 24 hours, until when, and how long that window lasts; or "never" with what blocks it (e.g. "Moon < 56 deg - alt < 35 deg"). A window is marked **tight** (orange) when it is shorter than 20 minutes or than 3 times the plan length, because the Scheduler may not reach it in time. **Line 2:** the Scheduler's own reason (deferred plans). |

**Colours:** a value that breaks the plan's constraint right now is in bold red. This covers:
- an altitude below the plan's minimum;
- an hour angle or airmass outside the limit;
- a sky worse than the plan needs;
- the Moon, when it is one of the reasons the plan is not eligible.

**Hover help:**
- Hover over any column title for an explanation of the column.
- Hover over the Moon Avoid, Next eligible and Next Scheduling values for the details of that plan. For example: how many dark hours each constraint takes away, how close the plan came to the Moon limit, or how to force a new look.

**Sorting:**
- Click a column title to sort by it, and click again to reverse.
- "Default" in the Options menu goes back to each view's own order.
- Sorting by RA / Dec gives the same order as the [Targets Visibility](https://github.com/Lorenzi70/ACP-targets-visibility) tiddler.

## How "Next eligible" is calculated

It looks at the next 24 hours and follows the Scheduler's own rules:

- The Sun must be below the Scheduler's Sun Down Altitude.
- All of the plan's constraints must hold for the whole length of the plan:
  - minimum elevation (mathematical horizon, no refraction);
  - Moon avoidance (the Scheduler's Lorentzian formula);
  - Moon down (the Scheduler's Moon Down Altitude);
  - hour angle;
  - airmass and airmass range;
  - time range.
- The plan's earliest time and must-start-before time are respected.

**Plan length.** The plan length is the Scheduler's own estimate when it has one. Otherwise it is calculated from the exposures and the Scheduler's ACP Sequencer timings, read from `Scheduler.exe.xml`: slew rate, settle, guider start, download, post-processing and filter change.

**Windows.** Window edges are calculated to the minute. A window shorter than the plan is skipped, because the Scheduler would veto it, and the next one is used.

The result tells you when the constraints **allow** a plan to run. The Scheduler may still start the plan later, or skip a "tight" one, for these reasons:
- it chooses between eligible plans by priority and efficiency;
- it applies its rising plan delay;
- it checks the sky condition, and weather is not predicted.

The Scheduler simulator remains the reference for the Scheduler's actual choices.

## The buttons

| Button | Action |
|---|---|
| Deferred / Pending / Other | Choose the view. The choice is remembered. |
| Refresh (circular arrow) | Read the Scheduler again. The page is also rebuilt when you open the tiddler and the page is older than 15 minutes. |
| Options (gear) | Choose the columns, or click "Default" or "All". Administrators also see **Save as default**, which makes the current columns and view the default for everyone. |
| Open in new tab | Open the same page in its own browser tab. |
| Plans maintenance | ACP administrators only (see below). |

The top section and the column titles stay fixed while the plans scroll, also on phones and tablets.

## Plans maintenance (ACP administrators only)

**Clean plans.** Tick what to do and confirm once. The options are:
- delete completed plans;
- delete expired or unobservable plans;
- delete empty projects and plans (including orphan plans);
- resubmit failed plans;
- resubmit deferred plans;
- resubmit disabled plans (off by default).

Expired or unobservable plans are never resubmitted, because they could not run anyway.

**Delete all plans.** Deletes every project and plan, with their observations and image sets. You must confirm twice, the second time by typing `DELETE ALL`.

**Safeguards**
- **Same path as ACP.** All changes go through the Scheduler's own Database object, the same way ACP's Schedule Browser makes them, in one transaction. If anything fails, nothing is changed.
- **Backup first.**
  - Before every change, `SchedulerData.mdb` is copied to `SchedulerData-backup-yyyymmdd-hhmmss.mdb` in the Scheduler folder.
  - Backups older than 30 days are deleted. The newest is always kept.
  - Every action is written to `PlansMaintenance.log`.
- **Dispatcher state is checked.**
  - Clean plans works only while the dispatcher is Sleeping or Disabled, or while the Scheduler is not running.
  - Delete all plans works only while the dispatcher is Disabled and no plan is running.
  - Running plans are never changed.
- **Administrators only.** The menu is hidden from other users, and the server checks again on every action.
- **Restoring a backup.** The panel shows the last backup. To restore one:
  1. Close ACP Expert and the Scheduler.
  2. Rename `SchedulerData.mdb`.
  3. Copy the backup in its place, named `SchedulerData.mdb`.
  4. Clear its Read-only flag.
  5. Start the Scheduler.

> Note: a resubmitted plan starts again from the beginning. Sets already completed are taken again.

## Colours and display

- Inside the tiddler, the page takes the text colour, background and font of the ACP web theme.
- In its own browser tab, it follows the computer's light or dark mode (setting `tabTheme`: auto, light or dark).
- You can change the colours, font and size in the settings block at the top of `ScheduleAnalyzer.asp`.

## Requirements

- ACP Observatory Control with ACP Scheduler 9.x, on Windows (tested with ACP 9.2.1).
- The ACP web site (TiddlyWiki pages: `index.asp` / `author.html`).

## Files

| File | Purpose |
|---|---|
| `ac/ScheduleAnalyzer.asp` | The program. |
| `ac/site.asp` | Observatory location and time zone (shared with my other tiddlers). |
| `ac/site.txt` | **Sample** fallback values. Edit it with your site. |

## Install

1. Copy the three files from the `ac` folder to `C:\Users\Public\Documents\ACP Web Data\Doc Root\ac\`. If you already have `site.asp` and `site.txt` from another of my tiddlers, keep yours.
2. Edit `site.txt` with your observatory: name, latitude, longitude, elevation and time zone. These are only fallback values; live values from ACP and the PC are used first.
3. Do this step only if your Scheduler is not in the standard folder. Open `ScheduleAnalyzer.asp` in a text editor and change `schedDB` (the path of `SchedulerData.mdb`) in the settings block at the top. The default is `C:\Program Files (x86)\ACP Scheduler\SchedulerData.mdb`.
4. Open the ACP web site in authoring mode (`author.html`) and create a new tiddler named `ScheduleAnalyzer` with this content:

   ```
   <html><iframe src="/ac/ScheduleAnalyzer.asp?v=1.0" style="width:100%;height:900px;border:0" title="Schedule Analyzer"></iframe></html>
   ```

   The height is the window in which the plans scroll; the top section and the column titles stay fixed. Change it to suit your screen.
5. Add `[[ScheduleAnalyzer]]` to the MainMenu tiddler, for example with the Scheduler items, and save to web.
6. Open the tiddler. The first time, it reads the Scheduler database and builds the page. This takes a few seconds.

**Optional:** you can open it in its own browser tab from the menu, like ACP's Schedule Browser. Add this line to the MainMenu tiddler, instead of or next to `[[ScheduleAnalyzer]]`:

```html
<div class="subItem"><a href="/ac/ScheduleAnalyzer.asp" target="_blank" title="Scheduler queue, eligibility and maintenance">Schedule Analyzer</a></div>
```

## Update

Replace `ScheduleAnalyzer.asp` and raise the `?v=` number in the tiddler (for example `?v=1.1`), so the browser does not show a cached old page. Your saved defaults (`ScheduleAnalyzer-defaults.txt`) are kept.

## First check

- The header should show your site, tonight's dark period, the Scheduler dispatcher state and the database size.
- `/ac/ScheduleAnalyzer.asp?gen=1` rebuilds the page and returns `{"ok":true,...}`. If it returns an error, the message says why; usually it is the database path.
- Plans maintenance is shown only to ACP administrators.

## Settings (top of `ScheduleAnalyzer.asp`)

| Setting | Meaning |
|---|---|
| `schedDB` | Path of `SchedulerData.mdb`. |
| `cols`, `view` | Default columns and view (or use Save as default). |
| `FREEZE_HEADER` | Fixed top section and titles. The URL option `?freeze=0` turns it off. |
| `autoRefreshMin` | Rebuild the page when it is opened and older than this (15 min). |
| `hours`, `stepMin` | Look-ahead (24 h) and calculation step (5 min). |
| `tightMin`, `tightFactor` | Limits for a "tight" window (20 min, 3 × plan length). |
| `maxRows` | Most plans read (500). Raise it if the Queue line shows exactly this number. |
| `dbWarnMB` | Database size warning (100 MB). |
| `backupDays` | How long backups are kept (30 days). |
| `tabTheme` | Colours in a separate tab (auto, light, dark). |
| `followTheme` | Follow the ACP web theme inside the tiddler. |
| `slewDeg`, `unguidedMax` | Assumptions for the plan length: a typical slew (30°), and exposures longer than 120 s counted as guided. |
| `imgOverhead`, `obsOverhead` | Plan length fallback when `Scheduler.exe.xml` cannot be read. |
| `sunLimit`, `moonDownAlt` | Used only if `Scheduler.exe.xml` cannot be read. |
| `avoidIgnoreBelow` | Moon altitude below which Moon avoidance is treated as met (0). Set -90 to always apply it. |

## Useful addresses

| Address | Purpose |
|---|---|
| `/ac/ScheduleAnalyzer.asp` | The page. |
| `/ac/ScheduleAnalyzer.asp?gen=1` | Rebuild now (returns JSON). |
| `/ac/ScheduleAnalyzer.asp?simple=1&cols=all` | A plain data table with every column, computed live. Add `&view=pending` or `&view=other` for the other views. |
| `/ac/ScheduleAnalyzer.html?view=other` | Open on a given view. |

## Files created by the tiddler

| File | Purpose |
|---|---|
| `Doc Root\ac\ScheduleAnalyzer.html` | The generated page. |
| `Doc Root\ac\ScheduleAnalyzer-defaults.txt` | Saved default columns and view. |
| `Doc Root\ac\filters-cache.txt` | The last imager filter list. |
| `Scheduler folder\SchedulerData-backup-*.mdb` | Backups (maintenance only). |
| `Scheduler folder\PlansMaintenance.log` | Maintenance log. |

## Good to know

- Deleting plans does not shrink `SchedulerData.mdb`. Compact it now and then with JetComp, with ACP and the Scheduler closed. The header warns you when it grows above the set size.
- Positions are approximate (the Moon to about 0.3°), so a window edge can differ from the Scheduler's by a minute or two.

## Uninstall

1. Delete the tiddler and its MainMenu entry.
2. Delete these files from `Doc Root\ac`: `ScheduleAnalyzer.asp`, `ScheduleAnalyzer.html`, `ScheduleAnalyzer-defaults.txt` and `filters-cache.txt`. Keep `site.asp` and `site.txt` if other tiddlers use them.

## Licence

MIT, see [LICENSE](LICENSE).
