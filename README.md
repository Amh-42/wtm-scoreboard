<div align="center">

<img src="assets/banner.svg" alt="WTM Ethiopia Scoreboard: what gets measured gets done" width="100%">

<h3>One click builds your cohort's weekly check-in, hours board and reps leaderboard.</h3>

<p>
  <a href="#set-up-in-5-minutes">Setup</a> ·
  <a href="#what-you-get">What you get</a> ·
  <a href="#how-the-colors-work">Colors</a> ·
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

1. Create a blank **Google Sheet**. Name it `Scoreboard · Cohort 1`.
2. **Extensions → Apps Script.** Delete what's there, paste [`Code.gs`](Code.gs), save.
3. Choose **`setupScoreboard`** → **Run**. Allow the permissions (it creates one form in your Drive).
4. Back in the sheet: add your students to **Students** (name, track, pod).
5. Menu **WTM Scoreboard → Update student list in form.**
6. Share the form link from **Settings** in your pod chats. Students fill it in every Saturday.

## What you get

| Sheet | Shows |
|---|---|
| **Leaderboard** | Students ranked by reps, then hours. *Volume beats talent.* |
| **Board** | Every student × 21 weeks, colored by hours |
| **Totals** | Check-ins, hours, weeks shipped, reps, reviews, posts, and a **Call within 48h** alert |
| **Students** | Your roster. The form's name list comes from here. |
| **Responses** | Every check-in, straight from the form |
| **Settings** | Start date, current week, form links, color thresholds |

## How the colors work

| | Hours that week | Means |
|---|---|---|
| 🟢 | 10 or more | On track |
| 🟡 | 7 to 9.9 | Watch |
| 🔴 | under 7, or no check-in | Two reds in a row → **Call within 48h** shows in Totals |

Change the start date or thresholds in **Settings**. Change `CONFIG` at the top of `Code.gs` for more weeks or students.

<div align="center">
<br>
<img src="assets/mark.svg" alt="" width="40">
<br>
<sub>Women Techmakers Ethiopia · Talent Roadmap 2027</sub>
</div>
