# aten-inspire

Landing page for **Salarpuria Inspire**, live at **https://inspire.atengroup.co**.
It is styled in Salarpuria and Inspire branding. Aten Realty appears only as the disclosed authorised channel partner, in the enquiry form, the FAQ, the code email box and the footer. Keep that disclosure: WB-RERA requires the agent's name and registration on channel-partner ads.

```
site/          → the website (Cloudflare Pages serves only this folder)
apps-script/   → Code.gs for the ATEN Website Data sheet (copy it into Apps Script; it is not served)
```

The full plans, masterplan and cost sheet are **not** in this repo. They live in Google Drive
(`ATEN Website Files → projects → salarpuria-inspire`) and reach a visitor only after an enquiry.
`.gitignore` blocks PDFs and the `drive-private-files/` folder, so they can't be committed by mistake.

---

## 1. Put this on GitHub

**Option A: in the browser (no Git needed)**

1. On github.com: **New repository** → name `aten-inspire` → **Private** → **Create repository**.
2. On the empty repo page, click **uploading an existing file**.
3. Drag in the **contents** of this folder: `site`, `apps-script`, `README.md` and `.gitignore`.
   On a Mac, press Cmd+Shift+. in Finder to see `.gitignore`.
4. **Commit changes**.

**Option B: from a terminal**

This folder is already a Git repository with a first commit.

```bash
cd aten-inspire-repo
git remote add origin https://github.com/<your-account>/aten-inspire.git
git branch -M main
git push -u origin main
```

## 2. Connect Cloudflare Pages to the repo

1. Cloudflare dashboard → **Workers & Pages → Create → Pages → Connect to Git**.
2. Authorise GitHub if asked, then pick the **aten-inspire** repo.
3. Use these build settings:
   | Setting | Value |
   |---|---|
   | Production branch | `main` |
   | Framework preset | None |
   | Build command | *(leave empty)* |
   | Build output directory | `site` |
4. **Save and Deploy**. You get a test address like `aten-inspire.pages.dev`.
5. Project → **Custom domains → Set up a custom domain** → `inspire.atengroup.co`.
   - If atengroup.co's DNS is on Cloudflare, the record is added for you.
   - If DNS is at GoDaddy, add a **CNAME** record: name **inspire**, value **aten-inspire.pages.dev**.

From now on, **every push or edit to `main` redeploys the site within about a minute.**
To change prices or open towers, edit `CONFIG` near the bottom of `site/index.html` on GitHub (✏️ icon) and commit.

## 3. Backend and private files (once)

1. **Apps Script:** open the ATEN Website Data sheet → Extensions → Apps Script. Replace `Code.gs` with `apps-script/Code.gs` and save. Run **`setup`**, then **Deploy → Manage deployments → ✏️ → New version → Deploy**. The URL doesn't change.
2. **Drive:** in *ATEN Website Files → projects*, create a folder named **`salarpuria-inspire`**. Upload every file from `drive-private-files/`, which comes separately and is not in this repo.
3. **Link the files:** back in Apps Script, run **`linkInspireFiles`**. It shares the files by link, fills the `project_private` tab and builds the ZIP that visitors download.

After you change a file in that Drive folder, run `linkInspireFiles` again.

## How a lead comes in

1. The floor plans and floors 3 to 12 of the cost sheet show blurred. Tapping one, or "Join the Tower 9 list", scrolls to the enquiry form.
2. The visitor enters a name and mobile number, with email optional. There is no code to confirm: the form calls `project.enquire` directly.
3. A row is saved in **project_leads** (`project_slug = salarpuria-inspire`), with the email, if given, added to the `action` text. The ZIP of the price list and plans downloads automatically, and the page opens up.

Spam protection: at most 8 enquiries per mobile number per hour and 300 per project per hour. The same action from the same person within 30 minutes is saved once.

## Test before sharing

- Open the site in a private window. The plans and prices should be blurred.
- Enquire with your own number. A row should appear in `project_leads`, the ZIP should download, and the plans and prices should open.
