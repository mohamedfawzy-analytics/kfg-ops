# Weekly presentation: repacking the deck

The Weekly Presentation button in the app shows the real WBR deck as slide images.
Nothing in the app reads the deck at runtime except these files:

- `wbr/s1.js` ... `wbr/s8.js` - the slides, as base64 WebP data URIs, loaded in order
  when the button is first pressed. Each file stays under 250 KB because the GitHub
  web editor will not accept a larger paste.
- `app.html` - `WBR_TITLES` holds the 27 side-button labels and `WBR_PARTS` the number
  of chunk files. Both must match the new deck.

## Repack a new deck

    # 1. deck to PDF, then to one WebP per slide (1600 px wide, quality 60)
    soffice --headless --norestore --convert-to pdf --outdir deck "KFG WBR ....pptx"
    pdftoppm -jpeg -r 144 -jpegopt quality=78 deck/*.pdf deck/s
    for f in deck/s-*.jpg; do magick "$f" -resize 1600x -quality 60 "deck/w/${f%.jpg}.webp"; done

    # 2. pack the slides into chunks under 250 KB each, in slide order
    #    (greedy: add slides until the next one would push the file over the cap)

    # 3. commit wbr/s1.js ... wbr/sN.js, then app.html with the new WBR_TITLES

## Notes

- Slide titles for the side buttons come from the deck itself: the first text on each
  slide. Section dividers show as `01`..`05`, so they are renamed by hand.
- The offline single-file build carries the same slides inline as data URIs, so it
  needs no network. Rebuild it from the app with the Save button after the deploy, or
  patch the previous copy with the same chunk files.
- Verify after deploying: open the app, press the button, and check the counter reads
  `1 / N` with N equal to the slide count, and that the last slide renders.

## Cache-busting (do this on every deploy)

GitHub Pages caches `.css` and `.js` for 10 minutes, so a changed file can keep
serving the old copy to a phone that already loaded it. Every asset link therefore
carries a version string:

- `styles.css` and `config.js` are linked as `...?v=<first 8 hex of the file's md5>`.
  After editing either file, run `md5sum styles.css config.js`, take the first 8
  characters of the new hash, and update the `?v=` in **both** `index.html` and
  `app.html`. A file whose hash did not change keeps its old stamp.
- `wbr/s1.js` ... `wbr/sN.js` are loaded with `WBR_V` (a constant in `app.html`).
  Bump that stamp whenever the slide chunks are replaced, for example to the deploy
  date plus a letter (`?v=20261215b`).
- The single-file build copies the stylesheet from the link's own `href`, so it
  always inlines the version the page is using.

Nothing else in the app is linked; icons and slide images are data URIs.
