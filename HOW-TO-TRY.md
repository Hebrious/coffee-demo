# ☕ Try it: order coffee from an Excel cell (internal demo)

This is a **demo**: no real payment is taken and no coffee is delivered. It takes about 2 minutes.

## 1. Load the add-in (once)

1. Go to **excel.cloud.microsoft** (or office.com → Excel) and sign in with any Microsoft account.
2. Open a **new blank workbook**.
3. Go to **Home → Add-ins → More Add-ins** (sometimes shown as *Get Add-ins*).
4. Open **My Add-ins** and click **Upload My Add-in**.
5. Choose the **`manifest.xml`** file you were sent, then click **Upload**.
6. A **Yettu Coffee** button appears on the **Home** tab.

*Menu names can differ slightly between Excel versions. Look for "Upload My Add-in".*

## 2. Set up (20 seconds)

Click **Yettu Coffee** on the Home tab and enter your name, phone (the OTP is always **1234**), address and pincode.

## 3. Order

In any cell, type:

```
=COFFEE.ORDER.NOW(2)
```

Press Enter, then click **Pay** in the Yettu panel. If Excel asks to open a window, click **Allow**.

Then watch the cell.

## Things to try

| Try this | What you'll see |
|---|---|
| Drag the formula down 10 rows | Only one order is placed. The other cells just show its status |
| `=COFFEE.ORDER.NOW(5)` | "Max 2 cups per order" |
| Demo settings → turn off **In a NOW delivery zone**, then type `=COFFEE.ORDER.NOW(1)` in a new cell | NOW refuses and suggests `=COFFEE.ORDER(1)` |
| `=COFFEE.ORDER(2)` | Standard delivery (2–4 days) instead of 30 minutes |
| **Mark delivered** in the panel | The cell shows "Delivered", and you can order again from a **new** cell |
| Demo settings → turn off **First-200 surprise** and order again | The normal (demo) payment flow |
| The number in the top-right of the panel | No hints. What do you think it counts? |

## Good to know

- Each formula cell is single-use. To order again after delivery, type the formula in a **new** cell.
- `#NAME?` in a cell means the add-in is still loading. Wait a few seconds and press Enter on the cell again.
- If the Yettu button disappears after you reopen Excel, upload `manifest.xml` again.
- **Demo settings → Reset demo** gives you a clean slate.

Please share feedback on: what confused you, what made you smile, and whether you'd post a screenshot of it.
