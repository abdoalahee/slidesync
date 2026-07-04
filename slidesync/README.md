# SlideSync Remote — Setup Guide

This lets your phone (Android or iPhone, via the browser) control a PowerPoint
slideshow running on your PC, and display each slide's speaker notes as
high-contrast white-on-black text.

## How it fits together

```
PowerPoint Add-in (taskpane)  <--->  Firebase Realtime Database  <--->  Phone web app
   reads slide notes                  (free, no server to run)         white text/black bg
   moves slides on command                                             Next/Prev buttons
```

You need two things hosted on HTTPS: the add-in files and the phone page.
GitHub Pages is the easiest free option and is what these steps assume.

---

## 1. Create a free Firebase Realtime Database

1. Go to https://console.firebase.google.com and create a new project (name doesn't matter).
2. In the left sidebar, go to **Build → Realtime Database → Create Database**.
   Choose any region, and start in **test mode** (fine for personal/demo use —
   see the security note at the bottom).
3. In **Project settings → General**, scroll to "Your apps" and click the
   `</>` (Web) icon to register a web app. Give it any nickname.
4. Firebase will show you a config object like:
   ```json
   {
     "apiKey": "AIza...",
     "authDomain": "yourproject.firebaseapp.com",
     "databaseURL": "https://yourproject-default-rtdb.firebaseio.com",
     "projectId": "yourproject",
     "storageBucket": "yourproject.appspot.com",
     "messagingSenderId": "...",
     "appId": "..."
   }
   ```
   Copy this whole object — you'll paste it into both the add-in and the phone
   page in a later step (no code editing needed, it's a text box in the UI).

---

## 2. Host the files on GitHub Pages

1. Create a new GitHub repo (public or private) and upload this whole
   `slidesync` folder to it.
2. In the repo, go to **Settings → Pages**, set source to your main branch, root folder.
3. After it publishes, your files will be reachable at:
   - `https://YOUR_USERNAME.github.io/YOUR_REPO/src/taskpane/taskpane.html`
   - `https://YOUR_USERNAME.github.io/YOUR_REPO/phone/index.html`
4. Open `manifest.xml` and replace every `https://YOUR_HOSTED_URL/...` with
   your actual GitHub Pages URL above.

---

## 3. Sideload the add-in in PowerPoint

**PowerPoint desktop (Windows/Mac):**
1. Insert tab → My Add-ins → **Upload My Add-in** (or "..." → Upload My Add-in).
2. Select your edited `manifest.xml`.
3. A "SlideSync" group with a "Remote Control" button appears on the Home tab.

**PowerPoint on the web:**
1. Insert → Add-ins → Upload My Add-in → choose `manifest.xml`.

Click **Remote Control** to open the taskpane.

---

## 4. Connect everything

1. In the taskpane, paste your Firebase config JSON → **Connect**.
2. A 6-digit session code appears.
3. Click **Load slide text** — this reads every slide's speaker notes (or
   slide title/body if a slide has no notes) once, so switching slides is instant.
4. On your phone, open `phone/index.html`'s hosted URL in Safari (iPhone) or
   Chrome (Android).
5. Paste the *same* Firebase config, type in the 6-digit code, tap **Connect**.
6. The phone now shows the current slide's text in white on black, with
   Next/Prev buttons that move the actual PowerPoint slideshow.

**Make it feel like an app:**
- iPhone: Share → **Add to Home Screen**.
- Android (Chrome): ⋮ menu → **Add to Home screen** / "Install app".

---

## What "controls the slideshow" means here

The phone's Next/Prev buttons call PowerPoint's slide-navigation API directly,
so they work whether you're in edit view or full Slide Show mode — this is a
real remote, not just a viewer.

## Notes & limits

- **Text source:** it prefers each slide's **Speaker Notes**. If a slide has
  no notes, it falls back to the slide's title + body text. For a true
  "summarized talking points" experience, write short notes per slide.
- **Security:** test-mode Firebase rules allow anyone with your database URL
  to read/write. Fine for personal use; for anything shared more widely,
  tighten the Realtime Database rules to require the session code to match,
  or add Firebase Authentication.
- **Multiple presentations:** just click "Generate new code" in the taskpane
  for a fresh session; give the new code to the phone.
- **Offline/local networks:** since this goes through Firebase (internet),
  it works even if the phone and PC aren't on the same Wi-Fi.
