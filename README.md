# Native Ad Swiper (Google Sheets + Grok)

Paste Facebook ad URLs into a Google Sheet. For each ad, the sheet:

1. **Pulls the ad**: primary text, headline and the static image.
2. **Downloads the static image** to a Google Drive folder and previews it in the sheet.
3. **Reads the text printed on the image** with Grok vision.
4. **Swipes the copy for your brand** with Grok. It keeps the hook, structure, length and angle and rewrites every word using your brand settings.
5. **Finds native-looking images** on Pinterest (no Pinterest API or key) that match the new copy, and/or **generates one with Grok Imagine**. Images are saved to Drive and previewed in the sheet. A Pinterest image is never reused for a second ad.

The only API key is your **Grok (xAI) key**. Everything runs inside Google Sheets (Apps Script), so you don't need a server.

---

## Setup (about 5 minutes)

### 1. Create the sheet
1. Go to <https://sheets.new> and name the spreadsheet, for example **Native Ad Swiper**.
2. Click **Extensions → Apps Script**.

### 2. Paste the code
1. In the Apps Script editor, delete everything in `Code.gs` and paste in the contents of [`apps-script/Code.gs`](apps-script/Code.gs).
2. Click **Project Settings** (gear icon) and tick **"Show 'appsscript.json' manifest file in editor"**.
3. Go back to **Editor**, open `appsscript.json` and replace its contents with [`apps-script/appsscript.json`](apps-script/appsscript.json).
4. Click **Save** (💾).

### 3. Authorize and build the tabs
1. Reload the Google Sheet tab. A new menu called **Ad Swiper** appears.
2. Click **Ad Swiper → 1) Set up sheets**. Google asks you to authorize the script. Choose your account, click **Advanced → Go to (project) (unsafe)** and then **Allow**. This warning is normal for your own scripts.
3. You now have two tabs:
   - **Ads**: one row per Facebook ad
   - **Settings**: your brand info and options

### 4. Add your Grok key
1. Get a key at <https://console.x.ai> (API Keys).
2. Click **Ad Swiper → 2) Set Grok API key** and paste it. The key is stored privately in Script Properties, not in a cell.
3. Optional: click **Ad Swiper → List my Grok models** to see which model names your key can use. If `grok-4` or `grok-imagine-image` is not on the list, put the right names into **Settings → Text Model / Vision Model / Image Model**.

### 5. Fill in Settings
Fill in at least **Brand Name, Product / Offer, Product Description, Target Audience, Key Benefits** and **Words / Claims To Avoid**. The better this tab is, the better the swipes.

| Setting | What it does |
|---|---|
| Image Source | `pinterest`, `ai`, `both` or `none` |
| Pinterest Images Per Ad | 1–6 images saved per ad |
| Rank Pinterest With AI | Grok looks at the candidates and picks the most native and relevant ones |
| Read Text On Image With AI | Grok reads the headline printed on the original static ad |
| Drive Folder ID | Leave blank. A **Native Ad Swiper** folder is created for you |
| Make Drive Files Public | Needed for the `=IMAGE()` previews to show in the sheet |

### 6. Use it
1. On the **Ads** tab, paste one Facebook link per row in column A. Both kinds work:
   - **Post links** such as `https://www.facebook.com/61575064170764/posts/122185499246835472` (also `/share/p/…`, `permalink.php?…` and photo links)
   - **Ad Library links** such as `facebook.com/ads/library/?id=…`

   For post links the script tries three ways to read the post, in this order. It stops once it has both the text and the image:
   1. The post page itself (the preview tags Facebook adds for link sharing, plus the page's embedded data)
   2. Facebook's public **embed widget** for that post, the same one websites use to embed posts. It usually shows the full caption without a login.
   3. Grok, which reads the embed's text and picks out the caption and the main image

   The Log column shows which method found the text and the image.
2. Click **Ad Swiper → ▶ Process new rows**. This processes every row whose Status is empty or `RETRY`.
3. Optional: click **Start auto-run (every 10 min)**. New rows you paste are then processed automatically, even with the sheet closed.

Other menu items:
- **▶ Process selected row(s)**: re-runs only the rows you selected.
- **↻ Redo only the swipe**: writes new copy and new images without re-scraping Facebook. Use it when you tweak Settings or want another variation.

---

## Ads columns

| Col | Column | Filled by |
|---|---|---|
| A | Facebook Ad URL | you |
| B | Status | script (set it to `RETRY` to run a row again) |
| C | Original Primary Text | script, **or paste it yourself** |
| D | Original Headline | script or you |
| E | Original Image URL | script, **or paste it yourself** (an image address or a Google Drive link) |
| F–G | Original image preview + Drive link | script |
| H | Text on the original image | Grok vision |
| I–K | **Swiped primary text, headline, on-image text** | Grok |
| L | Swipe notes (angle / why it works) | Grok |
| M–O | Pinterest query, preview, Drive links + pin links | script |
| P–R | AI image preview, Drive link, prompt | Grok Imagine |
| S | Log (what worked and what failed) | script |
| T | Updated | script |

---

## When Facebook won't give up the ad

Facebook often serves a login wall or an empty JavaScript shell to automated requests. When that happens the row is set to **NEEDS INPUT**. Fix it in about 20 seconds:

1. Open the ad in your browser.
2. Copy the primary text into **column C**.
3. Right-click the image, choose **Copy image address**, and paste it into **column E**. You can also save a screenshot to Google Drive and paste its Drive link.
4. Set **Status** to `RETRY` and run again.

Everything after that (download, on-image text, swipe, Pinterest, AI image) runs automatically. If you leave column E empty but fill column C, you still get the swipe and the new images. You won't get the original image.

## Notes and limits

- **Pinterest without an API** uses the same public search endpoint the Pinterest website uses. It can change or rate-limit at any time. If it returns nothing, the log says so and the AI image still runs when Image Source is `both`.
- **Rights:** Pinterest images belong to their creators. Use them as visual references, or get permission before running one in a paid ad. AI-generated images avoid this problem.
- Apps Script runs are capped at 6 minutes. The script stops after `Max Seconds Per Run` (default 300) and continues with the remaining rows on the next run. Each ad takes roughly 20–60 seconds.
- Grok usage is billed to your xAI account. Each ad costs 2–3 chat calls plus 1 image generation when AI images are on.
