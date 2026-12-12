# Lacquered Nailz order form — setup

Two files:
- `index.html` — the order form customers see (goes on GitHub Pages)
- `apps-script/Code.gs` — the backend (goes inside your Google Sheet)

## 1. Backend (Google Sheet), about 10 min
Do all of this signed into the **business** Google account.

1. Open **Lacquered Nailz Orders** → **Extensions → Apps Script**.
2. Delete what's in `Code.gs`, paste in the whole `apps-script/Code.gs`, then save.
3. Optional: in `SHOP` at the top, put your Instagram handle in `instagram`.
4. In the function menu, pick **setup**, then **Run**. Approve the permissions (Advanced → Go to project).
   This creates the tabs: Orders, Prices, Collateral, Expenses.
5. **Deploy → New deployment →** type **Web app**
   - Execute as: **Me**
   - Who has access: **Anyone**
6. Copy the Web app URL (ends in `/exec`).

## 2. Connect the form
Open `index.html` and paste the URL into `var BACKEND = "";` near the top of the script.
Leave it empty to test without saving anything (demo mode).

## 3. Put it online (GitHub Pages, free)
1. In the new GitHub account, create a **public** repo, e.g. `lacquered-nailz`.
2. **Add file → Upload files**: upload `index.html` and `admin.html`. Commit. Do **not** upload `Code.gs`: it holds your dashboard password and the repo is public.
3. **Settings → Pages →** Source: *Deploy from a branch*, Branch: `main`, folder `/ (root)`. Save.
4. After a minute your link is `https://<username>.github.io/lacquered-nailz/`. Put that in your Instagram bio.

## Changing things later
- **Prices:** edit column C of the **Prices** tab. Blank means "Price TBA". No code changes.
- **Backend code changes:** after editing Code.gs, go to **Deploy → Manage deployments → ✏️ → Version: New version → Deploy**. The URL stays the same.
- **Form changes:** upload the new `index.html` to the repo, replacing the old one.

## 4. Admin dashboard (admin.html)
1. Paste the newest `Code.gs` into Apps Script, save, and reload the Google Sheet.
2. A **Lacquered Nailz** menu appears in the Sheet. Choose **Set dashboard password** and pick one (8+ characters).
3. **Deploy → Manage deployments → ✏️ → Version: New version → Deploy.**
4. Upload `admin.html` to the GitHub repo next to `index.html`.
5. Open `https://<username>.github.io/admin.html` on your phone, sign in, and add it to your home screen.

The page itself is public, but nothing shows without the password. The password is saved on your phone after you sign in; use Sign out (on the Sales screen) on shared devices.

## 5. Payments (Venmo / PayPal)
1. Run **setup** once more (Lacquered Nailz menu → Run setup). It adds a **Settings** tab.
2. In **Settings**, fill in your Venmo username (no @), your PayPal.me name, and your Instagram handle.
3. Invoices from the dashboard now include Venmo and PayPal buttons with the amount and order number filled in, plus a PDF copy saved to the order's folder.
