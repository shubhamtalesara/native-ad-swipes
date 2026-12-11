/**
 * Native Ad Swiper — Google Sheets + Grok (xAI)
 *
 * Paste a Facebook ad URL into the "Ads" sheet. The script:
 *   1. Pulls the ad's primary text, headline and static image from the page.
 *   2. Saves the original static image to Google Drive.
 *   3. Reads the text that is printed ON the image (Grok vision).
 *   4. Swipes the copy for your brand (Grok), using the "Settings" sheet.
 *   5. Finds native-looking images on Pinterest (no API key, public search)
 *      and/or generates one with Grok Imagine, and saves them to Drive.
 *
 * The only API key used is your xAI (Grok) key, stored in Script Properties.
 */

// ---------------------------------------------------------------------------
// Layout
// ---------------------------------------------------------------------------

const ADS_SHEET = 'Ads';
const SETTINGS_SHEET = 'Settings';
const USED_PINS_SHEET = '_used_pins';

const COL = {
  URL: 1,
  STATUS: 2,
  ORIG_TEXT: 3,
  ORIG_HEADLINE: 4,
  ORIG_IMAGE_URL: 5,
  ORIG_IMAGE_PREVIEW: 6,
  ORIG_IMAGE_DRIVE: 7,
  ORIG_ON_IMAGE_TEXT: 8,
  SWIPED_TEXT: 9,
  SWIPED_HEADLINE: 10,
  SWIPED_ON_IMAGE_TEXT: 11,
  SWIPE_NOTES: 12,
  PIN_QUERY: 13,
  PIN_PREVIEW: 14,
  PIN_LINKS: 15,
  AI_PREVIEW: 16,
  AI_DRIVE: 17,
  AI_PROMPT: 18,
  LOG: 19,
  UPDATED: 20,
};

const HEADERS = [
  'Facebook Ad URL',
  'Status',
  'Original Primary Text (auto, or paste)',
  'Original Headline (auto, or paste)',
  'Original Image URL (auto, or paste)',
  'Original Image',
  'Original Image (Drive)',
  'Text On Original Image',
  'Swiped Primary Text',
  'Swiped Headline',
  'Swiped On-Image Text',
  'Swipe Notes (angle / hook)',
  'Pinterest Search Query',
  'Pinterest Pick',
  'Pinterest Images (Drive + pin link)',
  'AI Image',
  'AI Image (Drive)',
  'AI Image Prompt',
  'Log',
  'Updated',
];

const SETTINGS_DEFAULTS = [
  ['Brand Name', '', 'Your brand name.'],
  ['Product / Offer', '', 'What you sell + the current offer (e.g. "Magnesium gummies, 40% off first order").'],
  ['Product Description', '', 'A few sentences about the product and how it works.'],
  ['Target Audience', '', 'Who you sell to (age, gender, pain points, situation).'],
  ['Key Benefits', '', 'Main benefits, one per line or comma separated.'],
  ['Proof / Credibility', '', 'Reviews count, ratings, certifications, guarantees, founder story…'],
  ['Brand Voice / Tone', 'Conversational, honest, native — reads like a real person, not a brand.', 'How the copy should sound.'],
  ['Call To Action', 'Shop Now', 'The CTA you want to push.'],
  ['Words / Claims To Avoid', 'No medical claims, no guarantees of results, no "cure".', 'Compliance rules Grok must follow.'],
  ['Landing Page URL', '', 'Optional, gives Grok extra context only.'],
  ['Image Source', 'both', 'pinterest | ai | both'],
  ['Pinterest Images Per Ad', '3', 'How many Pinterest images to save per ad (1–6).'],
  ['Rank Pinterest With AI', 'yes', 'yes = Grok looks at the candidates and picks the best fit. no = take the top results.'],
  ['Read Text On Image With AI', 'yes', 'yes = Grok vision reads the headline printed on the static ad.'],
  ['Drive Folder ID', '', 'Leave blank: a folder "Native Ad Swiper" is created automatically.'],
  ['Make Drive Files Public', 'yes', 'yes = "anyone with the link can view" so previews show in the sheet.'],
  ['Text Model', 'grok-4', 'xAI chat model. Use menu → "List my Grok models" to see what your key can use.'],
  ['Vision Model', 'grok-4', 'xAI model that accepts images.'],
  ['Image Model', 'grok-imagine-image', 'xAI image generation model.'],
  ['Max Seconds Per Run', '300', 'Apps Script stops at 6 min; rows left over are picked up next run.'],
];

// ---------------------------------------------------------------------------
// Menu
// ---------------------------------------------------------------------------

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Ad Swiper')
    .addItem('1) Set up sheets', 'setupSheets')
    .addItem('2) Set Grok API key', 'setApiKey')
    .addSeparator()
    .addItem('▶ Process new rows', 'processNewRows')
    .addItem('▶ Process selected row(s)', 'processSelectedRows')
    .addItem('↻ Redo only the swipe (selected rows)', 'reswipeSelectedRows')
    .addSeparator()
    .addItem('Start auto-run (every 10 min)', 'startAutoRun')
    .addItem('Stop auto-run', 'stopAutoRun')
    .addSeparator()
    .addItem('List my Grok models', 'listModels')
    .addToUi();
}

function setupSheets() {
  const ss = SpreadsheetApp.getActive();

  let ads = ss.getSheetByName(ADS_SHEET);
  if (!ads) ads = ss.insertSheet(ADS_SHEET, 0);
  ads.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
    .setFontWeight('bold').setBackground('#1f2937').setFontColor('#ffffff').setWrap(true);
  ads.setFrozenRows(1);
  ads.setFrozenColumns(1);
  const widths = {
    [COL.URL]: 260, [COL.STATUS]: 110, [COL.ORIG_TEXT]: 320, [COL.ORIG_HEADLINE]: 180,
    [COL.ORIG_IMAGE_URL]: 160, [COL.ORIG_IMAGE_PREVIEW]: 180, [COL.ORIG_IMAGE_DRIVE]: 160,
    [COL.ORIG_ON_IMAGE_TEXT]: 200, [COL.SWIPED_TEXT]: 360, [COL.SWIPED_HEADLINE]: 200,
    [COL.SWIPED_ON_IMAGE_TEXT]: 200, [COL.SWIPE_NOTES]: 220, [COL.PIN_QUERY]: 180,
    [COL.PIN_PREVIEW]: 180, [COL.PIN_LINKS]: 260, [COL.AI_PREVIEW]: 180, [COL.AI_DRIVE]: 160,
    [COL.AI_PROMPT]: 260, [COL.LOG]: 260, [COL.UPDATED]: 140,
  };
  Object.keys(widths).forEach(c => ads.setColumnWidth(Number(c), widths[c]));
  ads.getRange('A2:T1000').setVerticalAlignment('top').setWrap(true);
  ads.getRange(2, COL.STATUS, 999, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(['', 'RETRY', 'PROCESSING', 'DONE', 'NEEDS INPUT', 'ERROR'], true)
      .setAllowInvalid(true).build());

  let settings = ss.getSheetByName(SETTINGS_SHEET);
  if (!settings) settings = ss.insertSheet(SETTINGS_SHEET, 1);
  const existing = readSettingsRaw_(settings);
  const rows = SETTINGS_DEFAULTS.map(([k, v, help]) => [k, existing[k] !== undefined ? existing[k] : v, help]);
  settings.clear();
  settings.getRange(1, 1, 1, 3).setValues([['Setting', 'Value', 'Help']])
    .setFontWeight('bold').setBackground('#1f2937').setFontColor('#ffffff');
  settings.getRange(2, 1, rows.length, 3).setValues(rows).setWrap(true).setVerticalAlignment('top');
  settings.setColumnWidth(1, 220).setColumnWidth(2, 420).setColumnWidth(3, 420);
  settings.setFrozenRows(1);

  let used = ss.getSheetByName(USED_PINS_SHEET);
  if (!used) {
    used = ss.insertSheet(USED_PINS_SHEET);
    used.getRange(1, 1, 1, 3).setValues([['pin image url', 'row', 'date']]);
    used.hideSheet();
  }

  ss.setActiveSheet(ads);
  toast_('Sheets ready. Fill in Settings, then set your Grok API key.');
}

function setApiKey() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('Grok (xAI) API key', 'Paste your key from console.x.ai (stored privately in Script Properties, not in the sheet):', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const key = res.getResponseText().trim();
  if (!key) return;
  PropertiesService.getScriptProperties().setProperty('XAI_API_KEY', key);
  toast_('Grok API key saved.');
}

function listModels() {
  const res = xaiFetch_('https://api.x.ai/v1/models', { method: 'get' });
  const ids = (res.data || []).map(m => m.id).sort();
  SpreadsheetApp.getUi().alert('Models available to your key:\n\n' + ids.join('\n'));
}

function startAutoRun() {
  stopAutoRun();
  ScriptApp.newTrigger('processNewRows').timeBased().everyMinutes(10).create();
  toast_('Auto-run on: new rows are processed every 10 minutes.');
}

function stopAutoRun() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'processNewRows')
    .forEach(t => ScriptApp.deleteTrigger(t));
}

// ---------------------------------------------------------------------------
// Entry points
// ---------------------------------------------------------------------------

function processNewRows() {
  withLock_(() => {
    const sheet = getAdsSheet_();
    const last = sheet.getLastRow();
    if (last < 2) return;
    const data = sheet.getRange(2, 1, last - 1, COL.ORIG_TEXT).getValues();
    const rows = [];
    data.forEach((r, i) => {
      const hasInput = String(r[COL.URL - 1]).trim() || String(r[COL.ORIG_TEXT - 1]).trim();
      const status = String(r[COL.STATUS - 1]).trim().toUpperCase();
      if (hasInput && (status === '' || status === 'RETRY')) rows.push(i + 2);
    });
    runRows_(rows, false);
  });
}

function processSelectedRows() {
  withLock_(() => runRows_(selectedRows_(), false));
}

function reswipeSelectedRows() {
  withLock_(() => runRows_(selectedRows_(), true));
}

function runRows_(rows, swipeOnly) {
  if (!rows.length) { toast_('Nothing to process.'); return; }
  const cfg = getSettings_();
  const started = Date.now();
  let done = 0;
  for (const row of rows) {
    if ((Date.now() - started) / 1000 > cfg.maxSeconds) {
      toast_(`Time limit reached after ${done} row(s). Run again (or use auto-run) to continue.`);
      break;
    }
    processRow_(row, cfg, swipeOnly);
    done++;
  }
  toast_(`Finished ${done} row(s).`);
}

// ---------------------------------------------------------------------------
// One row, end to end
// ---------------------------------------------------------------------------

function processRow_(row, cfg, swipeOnly) {
  const sheet = getAdsSheet_();
  const get = c => String(sheet.getRange(row, c).getValue() || '').trim();
  const set = (c, v) => sheet.getRange(row, c).setValue(v);
  const log = [];

  set(COL.STATUS, 'PROCESSING');
  SpreadsheetApp.flush();

  try {
    const adUrl = get(COL.URL);
    let primary = get(COL.ORIG_TEXT);
    let headline = get(COL.ORIG_HEADLINE);
    let imageUrl = get(COL.ORIG_IMAGE_URL);
    let onImage = get(COL.ORIG_ON_IMAGE_TEXT);
    let visual = '';

    // 1) Scrape the ad (only fills what the user hasn't pasted manually).
    if (!swipeOnly && (!primary || !imageUrl)) {
      try {
        const ad = scrapeFacebookAd_(adUrl, cfg);
        if (!primary && ad.primaryText) { primary = ad.primaryText; set(COL.ORIG_TEXT, primary); }
        if (!headline && ad.headline) { headline = ad.headline; set(COL.ORIG_HEADLINE, headline); }
        if (!imageUrl && ad.imageUrl) { imageUrl = ad.imageUrl; set(COL.ORIG_IMAGE_URL, imageUrl); }
        log.push(`Scrape: text=${!!ad.primaryText} image=${!!ad.imageUrl} [${ad.source.join(', ')}]`);
      } catch (e) {
        log.push('Scrape failed: ' + e.message);
      }
    }

    // 2) Download the static image to Drive.
    let imageBlob = null;
    if (imageUrl) {
      try {
        imageBlob = downloadImage_(imageUrl);
        if (!swipeOnly || !get(COL.ORIG_IMAGE_DRIVE)) {
          const file = saveToDrive_(imageBlob, `row${row}_original`, cfg);
          set(COL.ORIG_IMAGE_DRIVE, file.getUrl());
          set(COL.ORIG_IMAGE_PREVIEW, imageFormula_(driveThumb_(file)));
        }
      } catch (e) {
        log.push('Image download failed: ' + e.message);
      }
    }

    // 3) Read text on the image + describe the visual (Grok vision).
    if (imageBlob && cfg.readOnImage && (!onImage || !swipeOnly)) {
      try {
        const v = describeAdImage_(imageBlob, cfg);
        onImage = v.on_image_text || '';
        visual = v.visual_description || '';
        set(COL.ORIG_ON_IMAGE_TEXT, onImage);
      } catch (e) {
        log.push('Vision failed: ' + e.message);
      }
    }

    if (!primary && !onImage && !headline) {
      set(COL.STATUS, 'NEEDS INPUT');
      set(COL.LOG, log.concat([
        'Could not read the ad automatically (Facebook often hides it from bots).',
        'Paste the primary text into column C and/or the image address into column E, then set Status to RETRY.',
      ]).join('\n'));
      set(COL.UPDATED, new Date());
      return;
    }

    // 4) Swipe the copy for the brand.
    const swipe = swipeCopy_({ primary, headline, onImage, visual }, cfg);
    set(COL.SWIPED_TEXT, swipe.swiped_primary_text || '');
    set(COL.SWIPED_HEADLINE, swipe.swiped_headline || '');
    set(COL.SWIPED_ON_IMAGE_TEXT, swipe.swiped_on_image_text || '');
    set(COL.SWIPE_NOTES, [swipe.angle, swipe.why_it_works].filter(Boolean).join('\n\n'));
    set(COL.AI_PROMPT, swipe.image_prompt || '');
    SpreadsheetApp.flush();

    // 5) Images: Pinterest and/or Grok Imagine.
    if (cfg.imageSource === 'pinterest' || cfg.imageSource === 'both') {
      try {
        const pins = findPinterestImages_(swipe, row, cfg);
        set(COL.PIN_QUERY, pins.query);
        if (pins.saved.length) {
          set(COL.PIN_PREVIEW, imageFormula_(pins.saved[0].imageUrl));
          set(COL.PIN_LINKS, pins.saved.map(p => `${p.driveUrl}\n(pin: ${p.pinUrl})`).join('\n\n'));
        } else {
          log.push('Pinterest: no usable images found.');
        }
      } catch (e) {
        log.push('Pinterest failed: ' + e.message);
      }
    }

    if (cfg.imageSource === 'ai' || cfg.imageSource === 'both') {
      try {
        const blob = generateImage_(swipe.image_prompt, cfg);
        const file = saveToDrive_(blob, `row${row}_ai`, cfg);
        set(COL.AI_DRIVE, file.getUrl());
        set(COL.AI_PREVIEW, imageFormula_(driveThumb_(file)));
      } catch (e) {
        log.push('AI image failed: ' + e.message);
      }
    }

    set(COL.STATUS, 'DONE');
  } catch (e) {
    log.push('ERROR: ' + e.message);
    set(COL.STATUS, 'ERROR');
  }
  set(COL.LOG, log.join('\n'));
  set(COL.UPDATED, new Date());
  SpreadsheetApp.flush();
}

// ---------------------------------------------------------------------------
// Facebook scraping (no API: public page HTML, embed widget, Grok fallback)
// ---------------------------------------------------------------------------

const BROWSER_UA = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36';

/**
 * Works with Ad Library links (facebook.com/ads/library/?id=…) and with
 * normal post links (facebook.com/<page>/posts/<id>, /share/p/…, photo links).
 * Strategy, stopping as soon as we have both text and image:
 *   1. The page itself: embedded JSON + og: meta tags.
 *   2. Facebook's public embed widget for the post (plugins/post.php), which
 *      is server-rendered and usually readable without logging in.
 *   3. Grok reads the cleaned embed text and picks the copy + main image.
 */
function scrapeFacebookAd_(url, cfg) {
  if (!/facebook\.com|fb\.com|fb\.me|fb\.watch/i.test(url)) throw new Error('Not a Facebook URL');
  const isAdLibrary = /\/ads\/library/i.test(url);
  const result = { primaryText: '', headline: '', imageUrl: '', source: [] };
  const merge = (r, label) => {
    if (!r) return;
    if (r.primaryText && r.primaryText.length > result.primaryText.length) { result.primaryText = r.primaryText; result.source.push(label + ':text'); }
    if (!result.headline && r.headline) result.headline = r.headline;
    if (!result.imageUrl && r.imageUrl) { result.imageUrl = r.imageUrl; result.source.push(label + ':image'); }
  };

  // 1) The page itself.
  let finalUrl = url;
  try {
    const page = fetchFb_(url);
    finalUrl = page.finalUrl || url;
    merge(parsePageHtml_(page.html, url), 'page');
  } catch (e) { result.source.push('page failed: ' + e.message); }

  // 2) Embed widget (posts only). og:description is often cut off, so always try it for posts.
  if (!isAdLibrary) {
    const postUrl = canonicalPostUrl_(finalUrl) || canonicalPostUrl_(url) || url;
    try {
      const embedUrl = 'https://www.facebook.com/plugins/post.php?href=' + encodeURIComponent(postUrl) + '&show_text=true&width=500';
      const embed = fetchFb_(embedUrl).html;
      const parsed = parseEmbedHtml_(embed);
      merge(parsed, 'embed');

      // 3) Let Grok make sense of the embed if the markup changed.
      if ((!result.primaryText || !result.imageUrl) && cfg && embed.length > 500) {
        try { merge(grokExtractPost_(embed, cfg), 'grok'); } catch (e) { result.source.push('grok extract failed'); }
      }
    } catch (e) { result.source.push('embed failed: ' + e.message); }
  }

  result.primaryText = cleanPostText_(result.primaryText);
  return result;
}

function fetchFb_(url) {
  const res = UrlFetchApp.fetch(url, {
    muteHttpExceptions: true,
    followRedirects: true,
    headers: {
      'User-Agent': BROWSER_UA,
      'Accept-Language': 'en-US,en;q=0.9',
      'Accept': 'text/html,application/xhtml+xml',
      'Sec-Fetch-Mode': 'navigate',
    },
  });
  if (res.getResponseCode() >= 400) throw new Error('HTTP ' + res.getResponseCode());
  const html = res.getContentText();
  const canon = (html.match(/<link rel="canonical" href="([^"]+)"/) || [])[1];
  return { html, finalUrl: canon ? decodeHtml_(canon) : '' };
}

/** Turns /share/p/…, permalink.php?story_fbid=…&id=…, etc. into a URL the embed widget accepts. */
function canonicalPostUrl_(u) {
  if (!u) return '';
  u = u.replace(/^https?:\/\/(m|mbasic|web|business)\.facebook\.com/i, 'https://www.facebook.com');
  if (/\/(posts|photos|videos|permalink\.php|story\.php|photo\.php|photo\/)/i.test(u)) return u.split('#')[0];
  return '';
}

function parsePageHtml_(html, url) {
  // Ad Library pages can embed several ads: focus on the one whose id is in the URL.
  const idMatch = url.match(/[?&]id=(\d+)/);
  if (/\/ads\/library/i.test(url) && idMatch) {
    const at = html.indexOf('"ad_archive_id":"' + idMatch[1] + '"');
    if (at > -1) html = html.slice(Math.max(0, at - 20000), at + 60000);
  }
  const jsonStr = (re) => {
    const m = html.match(re);
    if (!m) return '';
    try { return JSON.parse('"' + m[1] + '"'); } catch (e) { return ''; }
  };
  const meta = (prop) => {
    const re = new RegExp('<meta[^>]+(?:property|name)="' + prop + '"[^>]+content="([^"]*)"', 'i');
    const m = html.match(re);
    return m ? decodeHtml_(m[1]) : '';
  };
  const S = '"((?:[^"\\\\]|\\\\.)*)"';

  let primaryText =
    jsonStr(new RegExp('"body":\\{"text":' + S)) ||
    jsonStr(new RegExp('"message":\\{(?:"[a-z_]+":[^{}]*?,)?"text":' + S)) ||
    meta('og:description') || meta('description');
  const headline =
    jsonStr(new RegExp('"title":' + S + ',"link_description"')) ||
    jsonStr(new RegExp('"link_title":' + S)) || '';
  let imageUrl =
    jsonStr(new RegExp('"original_image_url":' + S)) ||
    jsonStr(new RegExp('"resized_image_url":' + S)) ||
    jsonStr(new RegExp('"photo_image":\\{"uri":' + S)) ||
    jsonStr(new RegExp('"video_preview_image_url":' + S)) ||
    meta('og:image');

  if (/\{\{product\./.test(primaryText)) primaryText = '';
  if (/^Facebook$|log in|log into facebook|see posts, photos and more/i.test(primaryText)) primaryText = '';
  if (!isContentImage_(imageUrl)) imageUrl = '';
  return { primaryText: primaryText.trim(), headline: headline.trim(), imageUrl };
}

function parseEmbedHtml_(html) {
  // Post text lives in the "post_message" / "userContent" block.
  let primaryText = '';
  const start = html.search(/data-testid="post_message"|class="[^"]*userContent[^"]*"/);
  if (start > -1) {
    let block = html.slice(start, start + 30000);
    const end = block.search(/<div[^>]+(?:class="[^"]*(?:mtm|_3x-2|uiScaledImageContainer|_5pcm)[^"]*"|data-testid="(?:UFI|story-subtitle))/);
    if (end > 0) block = block.slice(0, end);
    block = block.replace(/<span class="text_exposed_hide">[\s\S]*?<\/span>/g, '');
    primaryText = htmlToText_(block.replace(/^[^>]*>/, ''));
  }

  // Main image: the biggest scontent/fbcdn image that is not an avatar or emoji.
  let imageUrl = '';
  const imgs = [];
  const re = /<img[^>]+src="([^"]+)"[^>]*>/gi;
  let m;
  while ((m = re.exec(html))) {
    const tag = m[0];
    const src = decodeHtml_(m[1]);
    if (!isContentImage_(src)) continue;
    const w = Number((tag.match(/width="(\d+)"/) || [])[1] || 0);
    const scaled = /scaledImageFit|_46-i|img _1-?/.test(tag) ? 1000 : 0;
    imgs.push({ src, score: w + scaled });
  }
  imgs.sort((a, b) => b.score - a.score);
  if (imgs.length) imageUrl = imgs[0].src;
  return { primaryText, headline: '', imageUrl, _images: imgs.map(i => i.src) };
}

function isContentImage_(src) {
  if (!src || !/^https?:\/\//.test(src)) return false;
  if (!/scontent|fbcdn\.net/.test(src)) return false;
  if (/static\.xx\.fbcdn|rsrc\.php|\/emoji|_s\.jpg/.test(src)) return false;
  if (/\/t1\.6435-1\/|\/t39\.30808-1\//.test(src)) return false; // profile pictures
  // Thumbnails like p50x50 / s40x40 are avatars; real post images are bigger.
  const sizes = (src.match(/[ps](\d{2,4})x(\d{2,4})/g) || []).map(t => Math.max.apply(null, t.slice(1).split('x').map(Number)));
  if (sizes.length && Math.max.apply(null, sizes) < 200) return false;
  return true;
}

function grokExtractPost_(html, cfg) {
  const imgs = [];
  const re = /<img[^>]+src="([^"]+)"/gi;
  let m;
  while ((m = re.exec(html)) && imgs.length < 12) {
    const src = decodeHtml_(m[1]);
    if (isContentImage_(src)) imgs.push(src);
  }
  const text = htmlToText_(html).slice(0, 8000);
  const out = grokJson_(cfg.textModel, [{ role: 'user', content:
    'Below is the visible text of a public Facebook post embed, followed by its image URLs. ' +
    'Return JSON {"primary_text": the post\'s caption exactly as written (keep line breaks and emojis, drop UI words ' +
    'like Like, Comment, Share, See more, page name, date), "headline": link headline if any else "", ' +
    '"image_index": index of the main post image in the list (-1 if none)}.\n\nTEXT:\n"""' + text + '"""\n\nIMAGES:\n' +
    imgs.map((u, i) => i + ': ' + u).join('\n') }], 0);
  const idx = Number(out.image_index);
  return {
    primaryText: String(out.primary_text || '').trim(),
    headline: String(out.headline || '').trim(),
    imageUrl: idx >= 0 && idx < imgs.length ? imgs[idx] : '',
  };
}

function htmlToText_(html) {
  return decodeHtml_(html
    .replace(/<script[\s\S]*?<\/script>|<style[\s\S]*?<\/style>/gi, '')
    .replace(/<img[^>]+alt="([^"]*)"[^>]*>/gi, '$1')          // emojis are <img alt="😀">
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|li|h\d)>/gi, '\n')
    .replace(/<[^>]+>/g, ''))
    .replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
}

function cleanPostText_(t) {
  return String(t || '')
    .replace(/(…|\.\.\.)\s*See more\s*$/i, '')
    .replace(/\s*See more\s*$/i, '')
    .replace(/\s*See translation\s*$/i, '')
    .trim();
}

function decodeHtml_(s) {
  return s.replace(/&amp;/g, '&').replace(/&quot;/g, '"').replace(/&#0?39;|&#x27;/g, "'")
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>')
    .replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n)))
    .replace(/&nbsp;/g, ' ');
}

// ---------------------------------------------------------------------------
// Grok (xAI)
// ---------------------------------------------------------------------------

function xaiFetch_(url, opts) {
  const key = PropertiesService.getScriptProperties().getProperty('XAI_API_KEY');
  if (!key) throw new Error('No Grok API key. Use menu Ad Swiper → Set Grok API key.');
  const params = Object.assign({
    contentType: 'application/json',
    muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + key },
  }, opts);
  for (let attempt = 0; attempt < 4; attempt++) {
    const res = UrlFetchApp.fetch(url, params);
    const code = res.getResponseCode();
    if (code === 429 || code >= 500) { Utilities.sleep(2000 * Math.pow(2, attempt)); continue; }
    const body = res.getContentText();
    if (code >= 400) throw new Error(`Grok HTTP ${code}: ${body.slice(0, 300)}`);
    return JSON.parse(body);
  }
  throw new Error('Grok is rate-limiting or unavailable; try again later.');
}

function grokJson_(model, messages, temperature) {
  const res = xaiFetch_('https://api.x.ai/v1/chat/completions', {
    method: 'post',
    payload: JSON.stringify({
      model,
      messages,
      temperature: temperature === undefined ? 0.7 : temperature,
      response_format: { type: 'json_object' },
    }),
  });
  const text = res.choices[0].message.content || '';
  try { return JSON.parse(text); } catch (e) {
    const m = text.match(/\{[\s\S]*\}/);
    if (m) return JSON.parse(m[0]);
    throw new Error('Grok did not return JSON: ' + text.slice(0, 200));
  }
}

function blobToDataUrl_(blob) {
  return 'data:' + (blob.getContentType() || 'image/jpeg') + ';base64,' + Utilities.base64Encode(blob.getBytes());
}

function describeAdImage_(blob, cfg) {
  return grokJson_(cfg.visionModel, [{
    role: 'user',
    content: [
      { type: 'image_url', image_url: { url: blobToDataUrl_(blob), detail: 'high' } },
      { type: 'text', text:
        'This is a static Facebook ad. Return JSON with:\n' +
        '"on_image_text": every piece of text printed on the image, in reading order, exactly as written (empty string if none),\n' +
        '"visual_description": 2-3 sentences on what the image shows, the style (UGC phone photo, meme, screenshot, ' +
        'studio product shot, etc.), composition and why it feels native.' },
    ],
  }], 0.2);
}

function swipeCopy_(orig, cfg) {
  const b = cfg.brand;
  const system =
    'You are a senior direct-response copywriter who specialises in "native" Facebook ads ' +
    '(ads that look and read like organic posts). You swipe winning ads: keep the proven structure, ' +
    'hook type, length, rhythm, formatting (line breaks, emojis, lists) and persuasion angle, but rewrite ' +
    'every word for a different brand. Never copy distinctive phrases, names, numbers or claims from the ' +
    'original. Never invent stats, reviews or results that are not in the brand info. Follow the compliance ' +
    'rules strictly. Respond with JSON only.';
  const user =
`BRAND INFO
Brand: ${b.name}
Product / offer: ${b.offer}
Description: ${b.description}
Audience: ${b.audience}
Key benefits: ${b.benefits}
Proof / credibility: ${b.proof}
Voice / tone: ${b.tone}
CTA: ${b.cta}
Avoid: ${b.avoid}
Landing page: ${b.landing}

ORIGINAL AD
Primary text:
"""${orig.primary || '(none)'}"""
Headline: """${orig.headline || '(none)'}"""
Text on the image: """${orig.onImage || '(none)'}"""
Image description: """${orig.visual || '(unknown)'}"""

Return JSON with these keys:
"angle": one line naming the original's angle and hook type,
"why_it_works": 1-2 sentences,
"swiped_primary_text": the rewritten primary text for my brand (same structure and similar length),
"swiped_headline": rewritten headline (short),
"swiped_on_image_text": short text to put on the new static image (mirror the original's on-image text style; empty if original had none),
"visual_concept": 1-2 sentences describing a native-looking image that fits the new copy,
"pinterest_queries": 3 short Pinterest search queries (2-5 words each) that would surface authentic, amateur-looking photos for that concept (no brand names),
"image_prompt": a detailed prompt for an AI image generator to create that native image: realistic amateur smartphone photo, natural light, slightly imperfect framing, real-life setting, no logos, no watermarks${orig.onImage ? ', include the swiped on-image text rendered naturally' : ', no text in the image'}.`;
  return grokJson_(cfg.textModel, [
    { role: 'system', content: system },
    { role: 'user', content: user },
  ], 0.8);
}

function generateImage_(prompt, cfg) {
  if (!prompt) throw new Error('No image prompt');
  const res = xaiFetch_('https://api.x.ai/v1/images/generations', {
    method: 'post',
    payload: JSON.stringify({ model: cfg.imageModel, prompt, n: 1, response_format: 'b64_json' }),
  });
  const item = (res.data || [])[0];
  if (!item) throw new Error('No image returned');
  if (item.b64_json) return Utilities.newBlob(Utilities.base64Decode(item.b64_json), 'image/jpeg', 'ai.jpg');
  if (item.url) return downloadImage_(item.url);
  throw new Error('Unexpected image response');
}

function rankPinsWithGrok_(candidates, swipe, cfg) {
  const content = [{ type: 'text', text:
    `Ad copy: """${swipe.swiped_primary_text}"""\nWanted visual: ${swipe.visual_concept}\n\n` +
    `Below are ${candidates.length} candidate images, numbered from 0 in order. Rank them by how well they would ` +
    'work as a NATIVE Facebook ad image for this copy: authentic, amateur/UGC look, relevant, scroll-stopping, ' +
    'no visible watermark, logo or other brand. Return JSON {"ranking":[indices best first],"reason":"..."} ' +
    'and leave out unusable images.' }];
  candidates.forEach(c => content.push({ type: 'image_url', image_url: { url: c.imageUrl, detail: 'low' } }));
  const out = grokJson_(cfg.visionModel, [{ role: 'user', content }], 0.2);
  return (out.ranking || []).map(Number).filter(i => i >= 0 && i < candidates.length);
}

// ---------------------------------------------------------------------------
// Pinterest (no API key: public search endpoints)
// ---------------------------------------------------------------------------

function findPinterestImages_(swipe, row, cfg) {
  const queries = (swipe.pinterest_queries || []).filter(Boolean);
  if (!queries.length) throw new Error('No Pinterest queries from Grok');
  const used = loadUsedPins_();
  let candidates = [];
  let usedQuery = queries[0];
  for (const q of queries) {
    const found = pinterestSearch_(q).filter(p => !used.has(p.imageUrl));
    candidates = candidates.concat(found);
    if (candidates.length >= 12) { usedQuery = q; break; }
  }
  // de-duplicate
  const seen = new Set();
  candidates = candidates.filter(c => (seen.has(c.imageUrl) ? false : seen.add(c.imageUrl)));
  if (!candidates.length) return { query: queries.join(' | '), saved: [] };

  let ordered = candidates.slice(0, 10);
  if (cfg.rankPins) {
    try {
      const ranking = rankPinsWithGrok_(ordered, swipe, cfg);
      if (ranking.length) ordered = ranking.map(i => ordered[i]);
    } catch (e) { /* fall back to Pinterest's own order */ }
  }

  const saved = [];
  for (const pin of ordered) {
    if (saved.length >= cfg.pinsPerAd) break;
    try {
      const blob = downloadImage_(pin.imageUrl);
      const file = saveToDrive_(blob, `row${row}_pin${saved.length + 1}`, cfg);
      saved.push({ imageUrl: pin.imageUrl, pinUrl: pin.pinUrl, driveUrl: file.getUrl() });
    } catch (e) { /* skip broken image */ }
  }
  markUsedPins_(saved.map(s => s.imageUrl), row);
  return { query: queries.join(' | '), saved };
}

function pinterestSearch_(query) {
  const browserHeaders = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36',
    'Accept-Language': 'en-US,en;q=0.9',
  };

  // A) Pinterest's own public JSON endpoint used by its website.
  try {
    const sourceUrl = '/search/pins/?q=' + encodeURIComponent(query) + '&rs=typed';
    const data = { options: { query, scope: 'pins', rs: 'typed', redux_normalize_feed: true }, context: {} };
    const url = 'https://www.pinterest.com/resource/BaseSearchResource/get/?source_url=' +
      encodeURIComponent(sourceUrl) + '&data=' + encodeURIComponent(JSON.stringify(data));
    const res = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      headers: Object.assign({
        'Accept': 'application/json, text/javascript, */*; q=0.01',
        'X-Requested-With': 'XMLHttpRequest',
        'X-Pinterest-AppState': 'active',
        'X-Pinterest-Source-Url': sourceUrl,
        'Referer': 'https://www.pinterest.com/',
      }, browserHeaders),
    });
    if (res.getResponseCode() === 200) {
      const json = JSON.parse(res.getContentText());
      const results = (((json || {}).resource_response || {}).data || {}).results || [];
      const pins = results
        .filter(r => r && r.images && !r.videos && !r.story_pin_data && !r.is_promoted)
        .map(r => ({
          imageUrl: (r.images.orig || r.images['736x'] || {}).url,
          pinUrl: 'https://www.pinterest.com/pin/' + r.id + '/',
        }))
        .filter(p => p.imageUrl);
      if (pins.length) return pins;
    }
  } catch (e) { /* try HTML fallback */ }

  // B) Plain search page: harvest pinimg URLs from the HTML.
  const res = UrlFetchApp.fetch('https://www.pinterest.com/search/pins/?q=' + encodeURIComponent(query),
    { muteHttpExceptions: true, headers: browserHeaders });
  const html = res.getContentText();
  const found = {};
  const re = /https:\/\/i\.pinimg\.com\/(?:\d+x|originals)\/([0-9a-f]{2}\/[0-9a-f]{2}\/[0-9a-f]{2}\/[0-9a-f]+)\.(jpg|jpeg|png|webp)/gi;
  let m;
  while ((m = re.exec(html))) {
    const key = m[1];
    if (!found[key]) found[key] = `https://i.pinimg.com/736x/${key}.${m[2]}`;
  }
  return Object.keys(found).map(k => ({ imageUrl: found[k], pinUrl: 'https://www.pinterest.com/search/pins/?q=' + encodeURIComponent(query) }));
}

function loadUsedPins_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(USED_PINS_SHEET);
  if (!sh || sh.getLastRow() < 2) return new Set();
  return new Set(sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => r[0]));
}

function markUsedPins_(urls, row) {
  const sh = SpreadsheetApp.getActive().getSheetByName(USED_PINS_SHEET);
  if (!sh || !urls.length) return;
  sh.getRange(sh.getLastRow() + 1, 1, urls.length, 3).setValues(urls.map(u => [u, row, new Date()]));
}

// ---------------------------------------------------------------------------
// Drive + image helpers
// ---------------------------------------------------------------------------

function downloadImage_(url) {
  const driveId = (url.match(/drive\.google\.com\/(?:file\/d\/|open\?id=|uc\?id=)([\w-]+)/) || [])[1];
  if (driveId) return DriveApp.getFileById(driveId).getBlob();
  const res = UrlFetchApp.fetch(url, {
    muteHttpExceptions: true,
    followRedirects: true,
    headers: { 'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36' },
  });
  if (res.getResponseCode() >= 400) throw new Error('HTTP ' + res.getResponseCode() + ' for image');
  const blob = res.getBlob();
  const type = blob.getContentType() || '';
  if (!/^image\//.test(type)) throw new Error('URL did not return an image (' + type + ')');
  return blob;
}

function getFolder_(cfg) {
  if (cfg.folderId) {
    try { return DriveApp.getFolderById(cfg.folderId); } catch (e) { /* recreate */ }
  }
  const folder = DriveApp.createFolder('Native Ad Swiper');
  setSetting_('Drive Folder ID', folder.getId());
  cfg.folderId = folder.getId();
  return folder;
}

function saveToDrive_(blob, baseName, cfg) {
  const type = blob.getContentType() || 'image/jpeg';
  const ext = (type.split('/')[1] || 'jpg').replace('jpeg', 'jpg');
  const stamp = Utilities.formatDate(new Date(), 'Etc/UTC', 'yyyyMMdd-HHmmss');
  const file = getFolder_(cfg).createFile(blob.setName(`${baseName}_${stamp}.${ext}`));
  if (cfg.publicFiles) {
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { /* blocked by admin */ }
  }
  return file;
}

function driveThumb_(file) {
  return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w800';
}

function imageFormula_(url) {
  return '=IMAGE("' + String(url).replace(/"/g, '%22') + '")';
}

// ---------------------------------------------------------------------------
// Settings + misc
// ---------------------------------------------------------------------------

function readSettingsRaw_(sheet) {
  const out = {};
  if (!sheet || sheet.getLastRow() < 2) return out;
  sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues()
    .forEach(([k, v]) => { if (k) out[String(k).trim()] = v; });
  return out;
}

function setSetting_(key, value) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SETTINGS_SHEET);
  const keys = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => r[0]);
  const i = keys.indexOf(key);
  if (i > -1) sh.getRange(i + 2, 2).setValue(value);
}

function getSettings_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SETTINGS_SHEET);
  if (!sh) throw new Error('Run Ad Swiper → Set up sheets first.');
  const s = readSettingsRaw_(sh);
  const str = k => String(s[k] === undefined ? '' : s[k]).trim();
  const yes = k => /^(y|yes|true|1)$/i.test(str(k));
  const src = str('Image Source').toLowerCase();
  return {
    brand: {
      name: str('Brand Name'), offer: str('Product / Offer'), description: str('Product Description'),
      audience: str('Target Audience'), benefits: str('Key Benefits'), proof: str('Proof / Credibility'),
      tone: str('Brand Voice / Tone'), cta: str('Call To Action'), avoid: str('Words / Claims To Avoid'),
      landing: str('Landing Page URL'),
    },
    imageSource: ['pinterest', 'ai', 'both', 'none'].indexOf(src) > -1 ? src : 'both',
    pinsPerAd: Math.min(6, Math.max(1, Number(str('Pinterest Images Per Ad')) || 3)),
    rankPins: yes('Rank Pinterest With AI'),
    readOnImage: yes('Read Text On Image With AI'),
    folderId: str('Drive Folder ID'),
    publicFiles: yes('Make Drive Files Public'),
    textModel: str('Text Model') || 'grok-4',
    visionModel: str('Vision Model') || 'grok-4',
    imageModel: str('Image Model') || 'grok-imagine-image',
    maxSeconds: Number(str('Max Seconds Per Run')) || 300,
  };
}

function getAdsSheet_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(ADS_SHEET);
  if (!sh) throw new Error('Run Ad Swiper → Set up sheets first.');
  return sh;
}

function selectedRows_() {
  const sheet = SpreadsheetApp.getActive().getActiveSheet();
  if (sheet.getName() !== ADS_SHEET) { toast_('Select rows on the Ads sheet.'); return []; }
  const rows = [];
  (sheet.getActiveRangeList() ? sheet.getActiveRangeList().getRanges() : [sheet.getActiveRange()])
    .forEach(r => { for (let i = r.getRow(); i < r.getRow() + r.getNumRows(); i++) if (i > 1) rows.push(i); });
  return Array.from(new Set(rows)).filter(r => String(sheet.getRange(r, COL.URL).getValue()).trim() ||
    String(sheet.getRange(r, COL.ORIG_TEXT).getValue()).trim());
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) { toast_('Another run is in progress.'); return; }
  try { fn(); } finally { lock.releaseLock(); }
}

function toast_(msg) {
  try { SpreadsheetApp.getActive().toast(msg, 'Ad Swiper', 6); } catch (e) { Logger.log(msg); }
}
