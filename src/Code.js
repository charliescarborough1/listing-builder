/**
 * Listing Builder — Google Sheets + Claude API
 * Upload item photos in a sidebar, pick a category and marketplace,
 * and Claude writes a title, description and condition. Each result is
 * logged as a row in the "Listings" tab, with the photos saved to Drive.
 */

const MODEL = 'claude-sonnet-5-5';
const SHEET_NAME = 'Listings';
const PHOTO_FOLDER = 'Listing Photos';
const HEADERS = ['Timestamp', 'Category', 'Marketplace', 'Brand / Author', 'Size / Format', 'Title', 'Description', 'Condition', 'Notes', 'Photos', 'Claude notes'];

// "Detailed" listing style: keyword-rich, features + uses + keywords.
// Edit this text to change how detailed listings are written.
const DETAILED_STYLE = `You write secondhand marketplace listings from photos of items being sold. The seller sometimes adds extra details (brand, size, what's included).

Title (maximum 100 characters): put the strongest search keywords first: brand, item type, color, size, key feature.

Description (under 2,000 characters), written to rank well in marketplace search, using relevant keywords naturally. Plain text only: no markdown, no ** bold markers, no headers. Use emojis in moderation (one or two in the opening line, ✨ before the Features heading). Use * for the Features bullets and • for the "Great for" bullets.

Description structure:
- Opening line: bright, friendly and enthusiastic, describing the item and listing the ways it can be used.
- ✨ Features: bullet list of the item's features and what's included.
- Condition: honest, with any visible wear mentioned, ending with "Please review all photos for the exact condition."
- Great for: bullet list of uses, occasions or buyer types.
- Keywords: one line of 10 to 15 comma-separated search phrases, covering synonyms and related terms buyers might search for.

Example of the style:

Bright and fun insulated cooler tote in a cheerful lemon print! 🍋 Perfect for beach days, picnics, grocery shopping, road trips, work lunches, or keeping snacks and drinks cold while on the go.

✨ Features:

* Large insulated main compartment
* Zip-top closure
* Front zip pocket for utensils, napkins, or small essentials
* Side mesh pocket
* Carry handles
* Lightweight and easy to clean
* Cute blue, white, and yellow lemon design

Condition: Pre-owned and in good condition. Clean interior with normal light signs of use. Please review all photos for the exact condition.

Great for:
• Beach bag
• Picnic cooler
• Lunch tote
• Grocery shopping
• Pool days
• Camping
• Travel
• Teacher lunch bag

Keywords: insulated cooler bag, insulated lunch bag, cooler tote, beach cooler, picnic bag, reusable grocery bag, lemon print, summer bag, travel cooler, lunch tote, food storage, drink cooler, beach essentials.

Other rules:
- Use American English spelling and terms (color, gray, shipping, sneakers, purse).
- Use only details visible in the photos or given by the seller. Do not invent measurements, brands or materials.
- If something important is missing (size, condition), write the listing without it and say what is missing in "notes".
- If the photos show several different items, write it as a bundle listing with a short bundle and shipping line, and mention in "notes" that they could be listed separately instead.`;

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Listing Tools')
    .addItem('Open listing builder', 'showSidebar')
    .addItem('Set Claude API key', 'setApiKey')
    .addToUi();
}

/**
 * Serves the same page as a standalone web app, so it can be used from a
 * phone (the Google Sheets mobile app doesn't show sidebars or menus).
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('Listing Builder')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar').setTitle('Listing Builder');
  SpreadsheetApp.getUi().showSidebar(html);
}

function setApiKey() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('Claude API key', 'Paste your Anthropic API key:', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() === ui.Button.OK && res.getResponseText().trim()) {
    PropertiesService.getScriptProperties().setProperty('ANTHROPIC_API_KEY', res.getResponseText().trim());
    PropertiesService.getScriptProperties().setProperty('SHEET_ID', SpreadsheetApp.getActiveSpreadsheet().getId());
    ui.alert('API key saved.');
  }
}

/**
 * Called from the sidebar.
 * form = { itemType, marketplace, brand, size, notes, images: [{ name, mimeType, data(base64) }] }
 */
function generateListing(form) {
  const key = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  if (!key) throw new Error('No API key set. Use Listing Tools > Set Claude API key.');
  if (!form.images || !form.images.length) throw new Error('Add at least one photo.');

  const content = form.images.map(function (img) {
    return { type: 'image', source: { type: 'base64', media_type: img.mimeType, data: img.data } };
  });
  content.push({ type: 'text', text: buildPrompt(form) });

  const resp = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({
      model: MODEL,
      max_tokens: 2048,
      messages: [{ role: 'user', content: content }]
    }),
    muteHttpExceptions: true
  });

  const code = resp.getResponseCode();
  const body = JSON.parse(resp.getContentText());
  if (code !== 200) {
    throw new Error('Claude API error ' + code + ': ' + (body.error ? body.error.message : resp.getContentText()));
  }

  const text = body.content
    .filter(function (b) { return b.type === 'text'; })
    .map(function (b) { return b.text; })
    .join('');
  const listing = parseJson(text);

  const photoLinks = savePhotos(form.images, listing.title);
  getSheet().appendRow([
    new Date(),
    form.itemType,
    form.marketplace,
    listing.brand || form.brand || '',
    listing.size || form.size || '',
    listing.title,
    listing.description,
    listing.condition || '',
    form.notes || '',
    photoLinks.join('\n'),
    listing.notes || ''
  ]);

  return listing;
}

const CATEGORY_HINTS = {
  'Tops & shirts': 'Note neckline, sleeve length, fit (fitted, relaxed, oversized, cropped), and pattern.',
  'Sweaters & knits': 'Note knit type (cable, ribbed, chunky), neckline, and any pilling.',
  'Dresses & skirts': 'Note length (mini, midi, maxi), silhouette, neckline, and closures.',
  'Jeans & pants': 'Note rise, leg shape (skinny, straight, wide, flare, bootcut), wash, and inseam if given.',
  'Outerwear': 'Note type (puffer, trench, denim jacket, blazer), lining, closures, and hood.',
  'Activewear': 'Note type (leggings, sports bra, joggers), fabric feel, and features like pockets.',
  'Shoes': 'Note style, heel height, closure, and wear on soles and insides.',
  'Bags & accessories': 'Note type, material, hardware color, closures, straps, and interior condition.',
  'Baby & kids clothes': 'Give the size exactly as the tag shows it (e.g. 0-3M, 6-9M, 12M, 2T, 4T, Kids 6). Note item type (onesie, sleeper, romper, outfit set), color, print or character, closures (snaps, zipper), and how many pieces if it is a set or lot. Mention stains, fading, or pilling honestly.',
  'Home decor': 'Note item type (vase, frame, wall art, pillow cover, candle holder, basket, etc.), color, style (farmhouse, boho, modern, vintage, coastal), and material only if visible or given. Give dimensions only if the seller provides them. Note any chips, cracks, scratches, or fading.',
  'Other': 'Describe what the item is and its key style details.'
};

function sizeLine(form) {
  const isDecor = form.itemType === 'Home decor';
  if (form.size) return (isDecor ? 'Dimensions' : 'Size') + ' (from seller, accurate): ' + form.size;
  return isDecor
    ? 'Dimensions: not given; do not estimate them.'
    : 'Size: read it from a visible tag if there is one; otherwise leave it blank.';
}

function buildPrompt(form) {
  if (form.style === 'Detailed') return buildDetailedPrompt(form);
  if (form.itemType === 'Books') return buildBookPrompt(form);
  const categoryHints = CATEGORY_HINTS;
  const marketHints = {
    'Vinted': 'Title: short and natural, e.g. "Brand item type color". Description: friendly and concise; Vinted buyers browse casually.',
    'Poshmark': 'Title: concise with brand, item type, and a key style word. Description: warm and boutique-like, short lines.',
    'eBay': 'Title: 80 characters or fewer, keyword-rich for search (brand, item, size, color, style). Description: clear and factual.',
    'Generic': 'Title: concise and searchable with brand, item type, size, and color.'
  };

  return [
    'You are writing a secondhand marketplace listing from the attached photos.',
    'Category: ' + form.itemType + '. ' + (categoryHints[form.itemType] || ''),
    'Marketplace: ' + form.marketplace + '. ' + (marketHints[form.marketplace] || ''),
    form.brand ? 'Brand (from seller, accurate): ' + form.brand : 'Brand: read it from a visible tag or logo if there is one; otherwise leave it blank.',
    sizeLine(form),
    form.notes ? 'Seller notes (treat as accurate, e.g. measurements, flaws, fit): ' + form.notes : '',
    'Rules:',
    '- Only state details visible in the photos or given by the seller. Never guess brand, size, material, or measurements.',
    '- Read the care label for material if it is visible; otherwise do not state material.',
    '- Mention color, style, and occasions it suits, in plain buyer-friendly language.',
    '- Point out any visible flaws honestly (pilling, fading, stains, missing buttons, scuffs).',
    '- Include seller-provided measurements in the description if given.',
    '- Description: 3-6 short lines. No hashtags, no emojis, no shipping or payment policy.',
    '- Condition: one of "New with tags", "New without tags", "Very good", "Good", "Satisfactory".',
    'Respond with ONLY a JSON object, no other text:',
    '{"title": "...", "description": "...", "condition": "...", "brand": "...", "size": "..."}'
  ].filter(String).join('\n');
}

function buildDetailedPrompt(form) {
  const isBook = form.itemType === 'Books';
  return [
    DETAILED_STYLE,
    '',
    'This listing:',
    'Category: ' + form.itemType + '. Marketplace: ' + form.marketplace + '.',
    isBook ? 'This is a book. Read the title, author, format (paperback, hardcover, mass market), publisher, edition or series, and the ISBN from the back barcode if legible (never guess it). Describe what the book is about in your own words; never copy the back-cover blurb. Include the ISBN as a Features bullet if found. Put the author in "brand" and the format in "size".' : '',
    !isBook && CATEGORY_HINTS[form.itemType] ? 'Category tips: ' + CATEGORY_HINTS[form.itemType] : '',
    form.brand ? 'Brand (from seller, accurate): ' + form.brand : '',
    !isBook ? sizeLine(form) : '',
    form.notes ? 'Seller notes (treat as accurate): ' + form.notes : '',
    '',
    'Respond with ONLY a JSON object, no other text. Use \\n for line breaks inside the strings.',
    '{"title": "...", "description": "...", "condition": "short condition phrase", "brand": "brand or author, or empty", "size": "size or format, or empty", "notes": "anything missing or worth checking, or empty"}'
  ].join('\n');
}

function buildBookPrompt(form) {
  const marketHints = {
    'Vinted': 'Title: "Book title by Author" plus format if space allows, e.g. "The Midnight Library by Matt Haig - Paperback". Description: friendly and concise.',
    'Poshmark': 'Title: book title, author, and format. Description: warm, short lines.',
    'eBay': 'Title: 80 characters or fewer: title, author, format, edition/year if known, and "ISBN" if found.',
    'Generic': 'Title: book title, author, and format.'
  };

  return [
    'You are writing a secondhand book listing from the attached photos (usually the front cover and back cover).',
    'Marketplace: ' + form.marketplace + '. ' + (marketHints[form.marketplace] || ''),
    form.notes ? 'Seller notes (treat as accurate, e.g. condition, edition, flaws): ' + form.notes : '',
    'Read from the photos: book title, author, format (paperback, hardcover, mass market), publisher, edition or series if shown, and the ISBN from the back barcode if legible.',
    'Rules:',
    '- Only state details visible in the photos or given by the seller. If the ISBN is not legible, leave it out rather than guessing.',
    '- Write a 1-2 sentence summary of what the book is about in your own words. Do NOT copy the back-cover blurb.',
    '- Mention genre and who would enjoy it (e.g. "great for fans of cozy mysteries").',
    '- Note visible wear honestly: creased spine, bent corners, shelf wear, stickers, yellowed pages.',
    '- Description: 3-6 short lines, including "ISBN: ..." on its own line if found. No hashtags, no emojis, no shipping or payment policy.',
    '- Condition: one of "New", "Like new", "Very good", "Good", "Acceptable".',
    'Respond with ONLY a JSON object, no other text. Put the author in "brand" and the format in "size":',
    '{"title": "...", "description": "...", "condition": "...", "brand": "author name", "size": "format"}'
  ].filter(String).join('\n');
}

function parseJson(text) {
  const cleaned = text.replace(/```json|```/g, '');
  const start = cleaned.indexOf('{');
  const end = cleaned.lastIndexOf('}');
  if (start === -1 || end === -1) throw new Error('Could not read Claude\'s response: ' + text);
  return JSON.parse(cleaned.slice(start, end + 1));
}

function savePhotos(images, title) {
  const folders = DriveApp.getFoldersByName(PHOTO_FOLDER);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(PHOTO_FOLDER);
  const prefix = (title || 'item').replace(/[^\w\- ]/g, '').slice(0, 40).trim();
  return images.map(function (img, i) {
    const blob = Utilities.newBlob(Utilities.base64Decode(img.data), img.mimeType, prefix + ' ' + (i + 1) + '.jpg');
    return folder.createFile(blob).getUrl();
  });
}

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet() ||
    SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sheet.setColumnWidth(6, 300);
    sheet.setColumnWidth(7, 400);
  }
  return sheet;
}
