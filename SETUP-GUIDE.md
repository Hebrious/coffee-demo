# Yettu Coffee for Excel: demo setup guide

This guide puts the demo add-in online for free (about 10 minutes, no coding) so your team can load it in Excel on the web.

Nothing in this demo touches real money, real orders or Yettu's domain.

---

## Step 1: Put in your GitHub username (2 min)

1. Create a free account at **github.com** if you don't have one. Note your **username**.
2. Open these two files in a text editor (Notepad, TextEdit or VS Code):
   - `manifest.xml`
   - `functions.json`
3. In each file, use **Find & Replace → Replace All**:
   - Find: `YOUR-GITHUB-USERNAME`
   - Replace with: your GitHub username (for example `gr8catch`)
4. Save both files.

> If you name the repository something other than `coffee-demo` in Step 2, also replace `coffee-demo` in both files with that name.

## Step 2: Upload the files to GitHub (3 min)

1. On GitHub, click **New repository**.
   - Name: `coffee-demo`
   - Visibility: **Public** (free GitHub Pages needs a public repository)
   - Click **Create repository**.
2. On the new repository page, click **"uploading an existing file"**.
3. Drag in **everything inside this folder**: the `assets` folder and all the `.html`, `.js`, `.json` and `.xml` files.
4. Click **Commit changes**.

## Step 3: Switch on GitHub Pages (2 min)

1. In the repository, go to **Settings → Pages**.
2. Under **Build and deployment**, set Source to **Deploy from a branch**, Branch to **main**, folder to **/(root)**, then click **Save**.
3. Wait 1–2 minutes, then open:
   `https://YOUR-USERNAME.github.io/coffee-demo/index.html`
   If you see the "Yettu Coffee for Excel" page, the add-in is online.

## Step 4: Share with the team

Send your team:
- the edited **`manifest.xml`** (the only file they need)
- **`HOW-TO-TRY.md`** (the 2-minute instructions)

---

## Changing things later

- **Price:** `store.js`, line `PRICE_PER_CUP = 149`
- **Starting counter number:** `store.js`, line `COUNTER_START = 36`
- **Text in the cells:** `functions.js`, function `display`
- After editing, upload the changed file to GitHub again. Changes can take a few minutes to show up because of browser caching.

## How the demo differs from the real build

| Real version | Demo |
|---|---|
| Hosted on `excel.yettu.in` | Hosted on GitHub Pages |
| Real SMS OTP | OTP is always `1234` |
| Razorpay checkout | Clearly labelled demo checkout, no money taken |
| Server and database enforce one order at a time | The same rules run in each person's own browser |
| Address checked against NOW delivery zones | "In a NOW delivery zone" toggle in Demo settings |
| Courier marks the order delivered | "Mark delivered" button in the panel |
| Counter counts real free cups delivered | Counter starts at 36 so it looks live |

## Adding Yettu's logo and colours

- **Logo in the panel header:** save a light (white or cream) version of the logo as `assets/logo.png`. The header is dark, so a light logo reads best. Until the file exists, the panel shows the text "Yettu Coffee".
- **Logo on the checkout window:** save a dark version as `assets/logo-dark.png`. If it's missing, the checkout just shows no logo.
- **Ribbon icons:** replace `assets/icon-16.png`, `icon-32.png`, `icon-64.png`, `icon-80.png` and `icon-128.png` with the Yettu mark at those pixel sizes.
- **Colours:** at the top of `taskpane.html`, under "BRAND COLOURS", replace the four hex values with Yettu's website colours.
