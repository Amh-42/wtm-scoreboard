<div align="center">

<img src="assets/banner.svg" alt="WTM Ethiopia Scoreboard: what gets measured gets done" width="100%">

<h3>One click builds the cohort tracker: six mentor tabs, a Monday review, the weekly check-in and a reps leaderboard.</h3>

<p>
  <a href="#set-up-in-5-minutes">Setup</a> ·
  <a href="#what-you-get">What you get</a> ·
  <a href="#the-weekly-loop">Weekly loop</a> ·
  <a href="Code.gs">Code</a>
</p>

<p>
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-01BFA5?style=flat-square" alt="MIT license"></a>
  <a href="Code.gs"><img src="https://img.shields.io/badge/Google_Sheets-Apps_Script-0076CE?style=flat-square" alt="Google Sheets Apps Script"></a>
  <img src="https://img.shields.io/badge/cost-free-1DE9B6?style=flat-square" alt="Free">
</p>

</div>

---

## Set up in 5 minutes

1. Create a blank **Google Sheet**. Name it `WTM × GDGoC BITS Tracker · 2027`.
2. **Extensions → Apps Script.** Delete what's there, paste [`Code.gs`](Code.gs), save.
3. Choose **`setupScoreboard`** → **Run**. Allow the permissions (it creates one form in your Drive).
4. Back in the sheet: fill **Students** (name, track, pod `Pod 1A`…`Pod 3B`, Telegram).
5. Menu **WTM Scoreboard → Update pods and form.** Each mentee lands in their pod tab. Rows never move.
6. Give each mentor edit access to their pod tab. Pin the form link from **Settings** in every pod's #Announcements.

## What you get

| Sheet | Who | Shows |
|---|---|---|
| **Monday Review** | Tracking Coordinator | Everyone not Active across all pods, plus counts per pod |
| **Pod 1A … Pod 3B** | One mentor each | 25 mentees × 21 weeks: S1 / S2 attendance (P · AE · AU), Lab (1 · 0.5 · 0), attendance %, labs %, status, eligibility |
| **Leaderboard** | Everyone | Students ranked by reps, then hours. *Volume beats talent.* |
| **Board** | Mentors | Every student × 21 weeks, colored by self-reported hours |
| **Totals** | Leads | Check-ins, hours, weeks shipped, reps, reviews, posts, and a **Check in Monday** alert |
| **Students · Responses · Settings** | Leads | Roster, raw check-ins, dates and thresholds |

## Status rules

Looks at the last 14 days (the report week and the week before).

| Status | When |
|---|---|
| **At-Risk** | 2 unexcused absences in a row, or 2 missing labs in a row |
| **Needs Check-in** | Any unexcused absence, or a lab under 1 |
| **No data** | The mentor hasn't logged the report week |
| **Active** | Everything else |

**Eligible** = attendance 75%+ (P and AE count) and labs 80%+ and the triad sprint ticked.

## The weekly loop

| When | Who | Does |
|---|---|---|
| Saturday by 20:00 EAT | Mentors | Fill S1, S2 and Lab |
| Sunday | Everyone | Rest |
| Monday morning | Tracking Coordinator | Read **Monday Review** |
| Monday 09:00 | Community team | DM every At-Risk mentee |

The report week is last week from Monday to Friday, and this week on Saturday and Sunday. Change `CONFIG` at the top of `Code.gs` for more weeks, students or pod size.

<div align="center">
<br>
<img src="assets/mark.svg" alt="" width="40">
<br>
<sub>WTM Ethiopia × GDGoC BITS College · Talent Roadmap 2027</sub>
</div>
