# Lunch Menu

A phone web app for daily lunch orders. Built the same way as the tote scanner: a static page, a Google Apps Script backend, and a Google Sheet in Drive.

Each Sunday morning an admin uploads the supplier's menu image, checks what was read, and publishes it. Every morning employees sign in and choose for that day only. Admins see who hasn't ordered and download an Excel file for a day or a week.

App: https://neliahg.github.io/lunch-orpi/ (after GitHub Pages is turned on)

## Files
- `index.html`: the app
- `menu-parser.js`: cuts the menu image into days and sorts the lines into dishes
- `apps-script/Code.gs`: the backend, pasted into the Google Sheet

## Sheet tabs (created automatically)
| Tab | Columns |
|---|---|
| **Orders** | תאריך, שם מלא, מספר עובד, פינת שף/מנה עיקרית, תוספת, סלט, עודכן, Username, הערות |
| **Menu** | Date, Section, Kind, Item |
| **Settings** | cutoff, sides |
| **Users**, **Sessions** | as in the tote scanner, plus an Employee number column in Users (passwords and tokens are stored only as hashes) |

Uploaded menu images are kept in a **תפריטים** folder next to the sheet.

## Setup
1. Open the `lunch orpi` sheet in the `lunch-orpi` Drive folder.
2. In the sheet: **Extensions → Apps Script**. Paste `apps-script/Code.gs`, save.
3. **Services → + → Drive API → Add** (needed to read the menu image).
4. Reload the sheet. Run **Lunch Menu → Check photo reading setup** and approve the permissions, then **Lunch Menu → Create admin user**.
5. **Deploy → New deployment → Web app** (Execute as: Me, Access: Anyone). Copy the `/exec` URL into `SCRIPT_URL` in `index.html`.
6. Publish the folder with GitHub Pages.
7. Add employees: **Lunch Menu → Import users from the Import tab**. The first run creates the tab: Employee number, Name, Password, Role, Username. Paste the list, run it again, and check the Result column. An empty Username means people sign in with their employee number; an empty Password creates a random one. Delete the passwords from the tab after handing them out.

## Rules
- The server decides what today is (Israel time). Ordering ahead, or changing a past day, is refused.
- An order can be changed until the closing time in Settings (10:00 until an admin changes it; empty = end of day).
- Exactly one main dish is required, from the chef's corner, the main dishes or the build-your-own salad. A side is optional.
- A build-your-own salad is saved as "סלט בהרכבה: <topping>" in the main dish column. Side salads are offered under תוספת. The סלט column in the Orders tab is no longer filled.
- An admin can delete one day's menu. Orders already placed for that day are kept.
- Only dishes on the published menu are accepted.
- In the chef's corner each line is marked as main, side, or not selectable. The app guesses, and the admin corrects before publishing.
