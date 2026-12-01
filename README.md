# Igikoni – recipe helper

Author: Elies Bazine

A phone app for a home cook in Kigali. Give it a Swedish or English recipe (a photo, a saved web page, a PDF, a link, or Share → Igikoni from Chrome) and get:

- the recipe in Kinyarwanda and simple English
- every amount in grams (liquids also in ml), oven in °C
- YouTube search links for inspiration
- a combined shopping list for the recipes you tick, with prices paid in RWF
- read-aloud in Kinyarwanda or English: one step, all steps in a row, or a short summary before you start; cooking timers

Open the app: **https://ebazine.github.io/igikoni/**
On Android, open the link in Chrome, then choose ⋮ → **Add to home screen**.

## Recipes from the internet

- **Link:** paste the link in the app (or tap Paste). With the Google Sheet connected, the script gets the page for the app; otherwise Gemini opens the page.
- **Share:** when Igikoni is on the home screen, open a recipe in Chrome, tap Share → Igikoni.
- **Saved page:** in Chrome tap ⋮ → download (↓). Then choose the saved `.mhtml` file with "Saved web page or PDF". PDFs and `.html` files work too.

Most recipe sites include structured recipe data (schema.org `Recipe`); the app uses it when it is there, and otherwise the page text without menus and adverts.

## What is stored where

- This repository holds only the app. There are no keys and no recipes in it.
- The Gemini API key and the recipes are saved on each phone (browser storage).
- If a Google Sheet is connected, recipes, the shopping list and prices paid are also kept in that Sheet.

## Gemini key

The app reads photos, translates and reads aloud with Google Gemini. Get a key at https://aistudio.google.com/apikey and paste it in the app under **Settings → Gemini key**.

## Google Sheet sync (optional)

Keeps recipes and the shopping list the same on two phones, and logs what was bought.

1. Make a new Google Sheet. Choose Extensions → Apps Script and paste [`google-sheet-script.gs`](google-sheet-script.gs).
2. Change `SECRET` in the script to your own secret word. (The script also fetches recipe links for the app, so Google asks you to allow access to external web pages.)
3. Deploy → New deployment → Web app. Execute as: Me. Who has access: Anyone. Copy the link.
4. In the app: Settings → Google Sheet. Paste the link and the secret word, then press Connect.
5. Press **Connect another phone** to send a one-tap link to the second phone.

## Updating

Replace `index.html` in this repository. Phones get the new version the next time they open the app with internet.
If you change `sw.js`, `manifest.webmanifest` or the icons, also change `VERSION` at the top of `sw.js`.
