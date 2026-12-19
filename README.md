# Listing Builder

A Google Sheets add-in that turns photos of secondhand items into marketplace listings with Claude. Add up to 6 photos, pick a category and marketplace, and get a title, description and condition you can copy. Each listing is saved as a row in your Sheet, and the photos are saved to your Google Drive.

<img src="docs/sidebar.png" alt="Listing Builder form with a finished example listing" width="300">

- **Marketplaces:** Vinted, Poshmark, eBay, or a generic style
- **Categories:** clothing, shoes, bags, baby and kids, home decor, books and more
- **Two styles:** detailed (features, uses, keywords) or short and simple
- **Works on a phone** as a private web app

It writes listings for you to copy. It doesn't post to any marketplace.

## What you need

- A Google account
- An [Anthropic API key](https://platform.claude.com/). Each listing is a paid API call, so set a spending limit on your account.

## Set up

1. Create a Google Sheet and choose **Extensions → Apps Script**.
2. Replace the contents of `Code.gs` with [src/Code.js](src/Code.js).
3. Add an HTML file named exactly `Sidebar` and paste in [src/Sidebar.html](src/Sidebar.html).
4. Save, then reload the Sheet. A **Listing Tools** menu appears.
5. Choose **Listing Tools → Set Claude API key** and approve the permissions Google asks for.
6. Choose **Listing Tools → Open listing builder**.

## Use it on your phone

Set your API key from the Sheet first (step 5). Then, in Apps Script, choose **Deploy → New deployment → Web app** and set:

- **Execute as:** Me
- **Who has access:** Only myself

Open the web app link on your phone while signed in to the same Google account.

> **Keep access on "Only myself."** The web app runs as you. Anyone else who can open it can spend your API credits and add files to your Drive.

## Good to know

- Your photos and notes are sent to Anthropic's API to write the listing.
- The API key is stored in the project's Script Properties. Anyone with edit access to the Sheet can read it.
- Google asks for Drive access because photos are saved to a folder called **Listing Photos**.
- Claude can misread a tag or miss a flaw. Check each listing before you post it.
- To change the model or the writing style, edit `MODEL` and `DETAILED_STYLE` at the top of `Code.js`.

## Development

With [Node.js](https://nodejs.org/) 22 or later, run the tests (no account or API key needed):

```sh
node --test
```

To sync with [clasp](https://github.com/google/clasp), copy `.clasp.json.example` to `.clasp.json`, add your script ID and run `clasp push`.

## License

[MIT](LICENSE). Not affiliated with Vinted, Poshmark, eBay, Google or Anthropic.
