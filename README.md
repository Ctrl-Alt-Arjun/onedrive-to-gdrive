# OneDrive → Google Drive

A website your family can use to copy their OneDrive into their Google Drive. Each person opens the link, signs in to their own Microsoft and Google accounts, and presses **Start**. It works on Windows, Mac, phones and tablets.

- **Private.** Files go straight from Microsoft to Google through the person's own browser tab. There's no server in between, and the site never stores anyone's files or passwords.
- **Copy only.** OneDrive is opened read-only and never changed.
- **Limited Google access.** The site can only see the files it adds to Google Drive, nothing else in it.
- **Keeps** the folder structure and each file's "last modified" date, and checks every file's size.
- **Resumable.** If the tab closes, the laptop sleeps or the internet drops, open the page again, press the two buttons, and it carries on. Files already copied are skipped.

Not copied (listed on the page): OneNote notebooks (export them from OneNote) and items other people shared.

The site is in [`web/`](web/): plain HTML, CSS and JavaScript, with no build step and no server code.

---

## Setting it up (one time, about 20 minutes)

You need the site's web address before you register it with Microsoft and Google, so host it first.

### 1. Host the site

Upload the contents of `web/` to any static host. The simplest is **GitHub Pages** (free): put `web/` in a GitHub repository, then go to **Settings → Pages** and choose to deploy from the branch. Your address looks like `https://YOUR-NAME.github.io/REPO/`.

Below, `SITE` means that address, with the trailing `/`.

### 2. Register with Microsoft (for OneDrive)

1. Go to <https://portal.azure.com> → **App registrations** → **New registration**.
2. Name: `OneDrive to Google Drive`. Supported account types: **Personal Microsoft accounts only**.
3. Redirect URI: platform **Single-page application (SPA)**, URI `SITE` + `auth.html` (e.g. `https://you.github.io/repo/auth.html`).
   For local testing, also add `http://localhost:8080/auth.html`.
4. Click **Register**, then copy the **Application (client) ID** into `web/config.js` → `microsoftClientId`.

### 3. Register with Google (for Google Drive)

1. Go to <https://console.cloud.google.com> and create a project.
2. **APIs & Services → Library**: enable **Google Drive API**.
3. **OAuth consent screen** (also called "Google Auth Platform"): choose **External** and fill in the app name and your email.
   - **Audience → Test users:** add the Gmail address of every family member who will use it (up to 100).
4. **Credentials → Create credentials → OAuth client ID**: type **Web application**.
   **Authorized JavaScript origins:** your site's origin only, without a path (e.g. `https://you.github.io`). For local testing, also add `http://localhost:8080`.
5. Copy the **Client ID** into `web/config.js` → `googleClientId`, then upload `config.js` again.

Both IDs only name the app, not anyone's account, so they're safe to publish.

> Family will see a "Google hasn't verified this app" screen the first time. They click **Continue**; it's expected for a private family app. Only people on the test-user list can sign in.

### Trying it locally

```bash
python3 -m http.server 8080 --directory web
```

Then open <http://localhost:8080>.

---

## Instructions to send your family

1. Open **SITE** on a computer if possible. Phones work too, but keep the screen on and the page open.
2. Press **Sign in to OneDrive**, then **Sign in to Google**. If the browser blocks the pop-up, allow pop-ups for the site.
3. Press **Start copying** and leave the tab open. Copying begins straight away while it keeps finding files. On a computer, keep it plugged in.
4. About once an hour, Google asks to confirm. A yellow bar appears at the top: press **Continue with Google**.
5. If it stops, just open the page again, sign in and press Start. Files already copied are skipped.

How long it takes depends on your internet **upload** speed, because every file passes through your browser: roughly 1 TB per day at 100 Mbps. Google also limits each account to **750 GB of uploads per day**. If you hit that, the page says so; press Resume the next day. Free Google accounts have 15 GB of space.

---

## Command-line version (for very large drives)

`transfer.py` does the same job from a terminal, without the hourly Google click. It suits a big transfer you run yourself on your own computer. It needs a **Desktop app** client from Google (download it as `client_secret.json`) and a Microsoft registration with platform **Mobile and desktop applications** and redirect `http://localhost`.

```bash
python3 -m venv .venv
```
```bash
.venv/bin/pip install -r requirements.txt
```
```bash
.venv/bin/python transfer.py --dry-run
```

Put the Microsoft client ID in `config.json`. Run `transfer.py --help` for options.
