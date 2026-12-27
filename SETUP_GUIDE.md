# Annual Sports Form — Google Sites Setup Guide

`C:\aSports Form` mein tumhare paas 2 main files ready hain:
- **`Code.gs`** → Google Apps Script backend (Sheet auto-create, duplicate Roll No block, Registration ID generator)
- **`index.html`** → Custom mobile-first conditional form (Gender filter, Max events limit, Dynamic Team/Jersey/Other fields, Receipt slip)

## Step 1: Pehle Local Browser Mein Test Karo
`C:\aSports Form\index.html` par double-click karke Chrome mein kholo. Ye **Local Preview Mode** mein chalega taaki tum saari conditions test kar sako.

## Step 2: Google Sheet & Apps Script Set Karo
1. Ek naya **Google Sheet** banao (e.g. `Annual Sports 2026 Registrations`).
2. Menu mein **`Extensions` → `Apps Script`** kholo.
3. Default `Code.gs` ka code delete karke yahan ka `Code.gs` paste karo aur Save (`Ctrl+S`) karo.
4. Left sidebar mein `+` → **`HTML`** click karo, file ka exact naam **`index`** rakho (`.html` automatically lag jayega).
5. `index.html` ka code paste karke Save karo.
6. Top dropdown se **`setupSheet`** select karke **Run** click karo (permission allow kar dena). Isse Sheet mein formatted headers ban jayenge.

## Step 3: Web App Deploy Karo
1. Top-right **`Deploy` → `New deployment`** click karo.
2. Gear icon (`Select type`) se **`Web app`** choose karo.
3. Settings:
   - **Execute as:** `Me`
   - **Who has access:** `Anyone`
4. **`Deploy`** click karo aur jo **Web App URL** mile usko copy kar lo.

## Step 4: Google Site Mein Embed Karo
1. [sites.google.com](https://sites.google.com) kholo aur apna site open/create karo.
2. Right panel mein **`Insert` → `Embed` → `By URL`** click karo.
3. Copied **Web App URL** paste karke **Whole page** / **Insert** select karo.
4. Frame ki height lambi drag karke adjust kar do aur **Publish** kar do.

## Events & Limits Kaise Change Karein?
- `index.html` mein upar **`APP_CONFIG`** object mein apne events, title, badge, aur `maxIndividual` / `maxTeam` edit karo.
- Same `MAX_INDIVIDUAL_EVENTS` aur `MAX_TEAM_EVENTS` values `Code.gs` ke **`CONFIG`** mein bhi update karo.
- Edit karne ke baad Apps Script mein **`Deploy` → `Manage deployments` → Pencil icon → Version: `New version` → `Deploy`** karna zaroori hai tabhi live Google Site update hoga.
