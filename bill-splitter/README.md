# Hatian: split bills

A prototype bill-splitting app. "Hatian" (Filipino for "sharing out") is a working name.

It's built as a plain HTML/CSS/JS web app, with no framework and no build step, so the same code runs in three places:

1. **In a browser** as an installable, offline PWA.
2. **On iPhone/iPad** through [Capacitor](https://capacitorjs.com), as an App Store app.
3. **On Android** through Capacitor, as a Google Play app.

## What it does (v0.1)

- **People:** add names quickly. Recent names come back as one-tap chips. You are added automatically.
- **Bill:** choose one of two modes.
  - **One total:** split equally, by exact amounts, by %, or by shares.
  - **By item:** enter each item, then tap faces to say who had it. Tap several faces to share an item. Items nobody is assigned to are shared by everyone, and a warning is shown.
- **Service charge, tax, tip and discount:** presets such as 10% service and 12% VAT. Extras are shared in proportion to what each person ordered.
- **Receipt check:** type the receipt's total and the app tells you whether yours matches.
- **Settle up:** choose who paid (or several payers). The app works out the fewest payments needed, and you can mark each one as paid.
- **Groups:** for trips, housemates or the barkada. Members are set once, and each expense includes everyone by default (remove anyone who wasn't part of it). Balances carry across every expense, settle-up suggests the fewest payments, and you tap **Record** as each one is paid. Renaming someone updates every expense. You can share the balances to the group chat.
- **Receipt scanning:** take or choose a photo, and the items, service charge and total fill in automatically. The text recognition (Tesseract) runs on the phone, works offline and uploads nothing. You then just tap who had what.
- **Categories and notes** on each expense, with spending-by-category bars in groups.
- **Search** across every split and group: names, items, notes and categories.
- **Archive** a group when the trip is over. It moves to a folded "Archived" section on the home screen.
- **Add a one-off split to a group** later. People are matched by name, and anyone new joins the group.
- **Payment details:** your GCash/Maya number, other payment info and a QR code (Settings). They're added to shared summaries, and friends can scan the QR on your screen.
- **Reminders:** a bell on each unpaid payment shares a polite, pre-written reminder that includes your payment details.
- **Other currencies in groups:** for trips abroad, enter an expense in ¥, $ or € with your own exchange rate. Balances convert exactly, and an expense without a rate is flagged.
- **Share:** one tap opens the phone's share sheet (or copies a clean text summary) for Messenger, Viber or WhatsApp.
- **Private by design:** everything is saved on the device only. There is no sign-up and no server.
- **Polish:** undo instead of confirmation dialogs, dark mode, safe-area aware, haptics in the native app, and the Android back button works.
- **Exact money:** all amounts are handled in integer centavos, so the totals always add up exactly.

## Project layout

```
bill-splitter/
├── www/                  # the app (Capacitor's webDir)
│   ├── index.html
│   ├── css/app.css
│   ├── js/app.js         # screens, events
│   ├── js/split.js       # pure splitting math (unit-tested)
│   ├── js/storage.js     # Capacitor Preferences, falling back to localStorage
│   ├── js/native.js      # share, haptics, back button, with web fallbacks
│   ├── js/receipt.js     # turns receipt text into items (unit-tested)
│   ├── js/scan.js        # on-device OCR (loads www/vendor/tesseract)
│   ├── sw.js             # offline cache (browser only)
│   ├── privacy.html      # DRAFT privacy policy for store listings
│   └── icons/
├── assets/               # 1024px icon + splash sources for @capacitor/assets
├── store/                # listing text, screenshots, feature graphic
├── scripts/              # listing length check, screenshot generator
├── tests/split.test.mjs
├── capacitor.config.json
└── package.json
```

## Run it

```bash
cd bill-splitter
npm install
npm run dev      # http://localhost:5600
npm test         # splitting math tests
```

## Getting to the App Store and Google Play

### What you need

| | Apple App Store | Google Play |
|---|---|---|
| Developer account | Apple Developer Program, US$99/year | Google Play Console, US$25 one-time |
| Machine | A Mac with Xcode (required to build for iOS) | Any OS with Android Studio |
| Tooling | Node **24+** (Capacitor 9 requires it), CocoaPods or SPM via Xcode | Node **24+**, Android SDK via Android Studio |

### One-time setup

1. **Choose the final name and app ID.** Check that the name is free in both stores. Then replace `com.example.hatian` in `capacitor.config.json` with a reverse-domain ID you own, for example `com.yourcompany.hatian`. **The app ID can't be changed after the first release.**
2. Add the native projects:
   ```bash
   npm run cap:add          # creates android/ and ios/ (ios needs a Mac)
   npm run icons            # generates every icon and splash size from assets/
   ```
   Commit the generated `android/` and `ios/` folders. They're part of the source from then on.
3. Open and run them:
   ```bash
   npm run android          # opens Android Studio
   npm run ios              # opens Xcode
   ```
4. After any web change, run `npx cap sync` to copy `www/` into the native projects.
5. **Camera permission text (iOS, required for receipt scanning).** In Xcode, add these to `ios/App/App/Info.plist`, or Apple rejects the build:
   ```xml
   <key>NSCameraUsageDescription</key>
   <string>Hatian uses the camera to read receipts. Photos stay on your phone.</string>
   <key>NSPhotoLibraryUsageDescription</key>
   <string>Hatian lets you pick a receipt or QR code photo. Photos stay on your phone.</string>
   ```
   Android needs no extra setup.

`npm install` also copies the OCR engine (about 11 MB) into `www/vendor/` (git-ignored). Run `npm run vendor` if that folder is ever missing.

### Store listing checklist

- [ ] **Privacy policy URL.** Fill in the bracketed parts of `www/privacy.html` and host it, for example on your existing Vercel site.
- [ ] **Apple privacy label:** "Data Not Collected". **Google Data safety:** no data collected or shared. Both are true for v0.1.
- [x] **Screenshots:** iPhone 6.9" (1320×2868) and Android phone (1080×1920) are in `store/screenshots/`, plus the Play feature graphic. Add iPad screenshots only if you enable iPad support.
- [x] **Store text:** the name, subtitle, keywords and descriptions are in `store/STORE_LISTING.md`, and `npm run check:listing` checks them against each store's limits.
- [ ] **Content rating questionnaire** (Play) and **age rating** (App Store). Both should come out as Everyone or 4+.
- [ ] **Signing:** let Xcode manage iOS signing. For Android, use Play App Signing and keep the upload key safe.
- [ ] **Internal testing first:** TestFlight on iOS, the Internal testing track on Play.
- [ ] **Google Play, new personal accounts:** you must run a closed test with at least 12 testers for 14 days before production access is granted. Start this early.

### Avoiding an App Store rejection (guideline 4.2, "minimum functionality")

Apple rejects apps that feel like a website in a wrapper. This app is built to avoid that:

- It works fully offline, ships every file inside the app and loads nothing remotely.
- It uses the native share sheet, haptics and on-device storage.
- It has no browser-like UI (no links out, no address-bar behaviour), and the status bar and notch are handled.

Before submitting, make sure the splash screen and icon are final. The "Coming soon" card has already been removed.

## Roadmap

- **Phase 2 (done):** groups with running balances and fewest-payments settle-up across expenses.
- **Phase 2 and its follow-ups (done):** partial payments, search, archiving, and adding a one-off split to a group.
- **Phase 3 (done, all on-device):** receipt scanning, GCash/Maya details and QR, reminders, and other currencies in groups.
- **Not built: shareable links** so friends can open a split on their own phones and claim their items. This needs a backend (Supabase fits). It would also change the privacy policy, the "Data Not Collected" store labels and the app's offline-only design, so it's a deliberate product decision rather than a missing piece.
