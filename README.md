# Rivercity By Winser · Performance dashboard

A static site for GitHub Pages, built on the same design as the GCC Projects dashboard. No server, nothing to build.

Project: Rivercity By Winser, Mankol, Ahmedabad. All money is in INR.

## Put it live (one time)

1. Create a new **public** repository on GitHub, for example `Rivercity-Campaigns-Report`.
2. Upload everything in this folder to the repository root, keeping the folders as they are: `index.html`, `assets/`, `data/`, `.nojekyll`, `README.md`.
3. Open **Settings → Pages**. Set *Source* to **Deploy from a branch**, pick `main` / `/ (root)`, and click Save.
4. After a minute the site is at `https://<your-username>.github.io/Rivercity-Campaigns-Report/`.

## Login

Only `@propertypistol.com` emails can sign in. The rule is `checkLogin` in `assets/app.js`.

- Everyone sees Overall, Daily, Weekly, Monthly and Campaigns.
- Only the emails listed in `PUBLISHERS` in `assets/app.js` also get Data & publish, Visits & EOI and Settings.

## Daily routine

1. Download the Google Ads campaign report (CSV) and the Meta Ads campaign report (.xlsx or .csv), both **broken down by Day**, and the CRM lead export. A report without days still loads, but only as one total for its period.
2. Sign in → **Data & publish** → drop each file in its box and check the dates, spend and campaign count it reports.
3. **Visits & EOI**: add site visits, EOI and bookings by date and channel.
4. Check the Overall tab, then click **Publish**.

Re-uploading replaces only the dates the new file covers.

## How the numbers are counted

- Same rules as the GCC dashboard. Website and WhatsApp leads count as Google Search, Google-Discovery as Demand Gen, Facebook as Meta. Other sources are not counted.
- Test leads are dropped: status "Test Lead", or "test" in the customer name.
- QL = Lead Qualifying Status "Q".
- Campaigns in the ad reports whose name has no Rivercity keyword are left out (*Settings → Project matching*).

## Publishing

**With a token:** GitHub → Settings → Developer settings → Fine-grained tokens, access to this repository only, **Contents: Read and write**. Paste it in *Publish to GitHub*.

**Without a token:** click **Download data.json**, then upload it into the repo's `data` folder.

## Privacy

`data/data.json` holds only daily counts and campaign names, no customer names or numbers. Anyone who finds the file in a public repository can read it; the login hides the page, it does not lock the file.
