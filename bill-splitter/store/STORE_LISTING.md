# Hatian: store listing (v1.0)

Text to paste into App Store Connect and the Google Play Console. Character counts are checked against each store's limit (run `npm run check:listing`).

## Shared

- **Category:** Finance (both stores). Productivity is a possible alternative.
- **Price:** Free. No in-app purchases, no ads.
- **Age rating:** 4+ (Apple) and Everyone (Google Play). There is no user-generated content shared with others, no web access and no purchases.
- **Privacy policy URL:** host `www/privacy.html` after filling in the bracketed parts.
- **Support URL / email:** _(yours)_

## App Store (Apple)

**App name** (max 30)
```
Hatian: Split Bills
```

**Subtitle** (max 30)
```
Split by item, settle in a tap
```

**Promotional text** (max 170, can be changed without a new release)
```
Scan a receipt, tap who had what, and see exactly who pays whom. Groups for trips and housemates, GCash reminders. No sign-up, works offline.
```

**Keywords** (max 100, comma-separated, no spaces)
```
kkb,ambagan,hati,splitter,expense,group,trip,barkada,roommate,tip,owe,restaurant,receipt,dutch,tab
```

**Description** (max 4000)
```
Hatian makes splitting the bill quick and fair, whether it's one dinner or a whole trip.

SPLIT ANY BILL IN SECONDS
• Scan the receipt and the items fill in by themselves. The photo is read on your phone and never uploaded
• Enter one total and split it equally, by exact amounts, by percentage or by shares
• Or go item by item: tap the faces of whoever had each dish, and tap several to share it
• Add service charge, tax, tip and discounts. They're shared fairly, based on what each person ordered
• Type the receipt total and Hatian checks that everything adds up

SETTLE UP WITHOUT THE MATH
• Pick who paid, or enter several payers
• Hatian works out the fewest payments needed to settle everyone
• Mark payments as done as people pay you back
• Share a clean summary to your group chat in one tap
• Add your GCash or Maya number or QR code so friends know where to pay
• Send a friendly reminder to anyone who hasn't paid yet

GROUPS FOR TRIPS AND HOUSEMATES
• Start a group for a trip, a household or the barkada
• Add expenses as you go, and leave out anyone who wasn't part of one
• Running balances show who gets back money and who owes
• Record full or partial payments, and balances update right away
• Travelling abroad? Add expenses in yen, dollars or euros with your own exchange rate
• Tag expenses by category and see where the money went
• Search every split by person, item or note, and archive groups when the trip is over

PRIVATE BY DESIGN
• No sign-up and no account
• Everything stays on your phone, and nothing is uploaded
• Works offline, anywhere

Every amount is calculated to the centavo, so totals always add up exactly.
```

**What's New** (first release)
```
First release. Scan receipts, split by total or by item, settle up with the fewest payments, and keep running balances in groups.
```

## Google Play

**App name** (max 30)
```
Hatian: Split Bills
```

**Short description** (max 80)
```
Scan receipts, split by item, and settle up fast with GCash reminders.
```

**Full description** (max 4000): use the App Store description above.

**Data safety form:**
- Does your app collect or share any of the required user data types? **No**
- Is all of the user data collected by your app encrypted in transit? Not applicable (nothing is collected)
- Do you provide a way for users to request that their data is deleted? Users can delete everything in the app (Settings → Delete everything) or uninstall it.

## Apple App Privacy

- Data collection: **Data Not Collected**

## Graphics

| Asset | Size | File |
|---|---|---|
| App icon | 1024×1024 | `assets/icon.png` (Apple adds the rounded corners) |
| iPhone 6.9" screenshots | 1320×2868 | `store/screenshots/ios-6.9/` |
| Android phone screenshots | 1080×1920 | `store/screenshots/android-phone/` |
| Play feature graphic | 1024×500 | `store/feature-graphic.png` |

Suggested screenshot order: `1-items`, `3-settle`, `4-group`, `6-payment`, `2-people`, `5-home`, `3-settle-dark`. The screenshots use sample names and amounts.

To regenerate the screenshots after UI changes, start `npm run dev`, then run `node scripts/store-screenshots.cjs`.
