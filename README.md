# X Article to DOCX

A local web app that downloads public [X Articles](https://x.com) (long-form posts) and saves them as Word documents (`.docx`) on your machine.

Paste an article URL, click download, and get a file with the title, cover image, formatting, and embedded inline images — no X login required.

## What it does

1. Accepts an X Article URL from your browser
2. Fetches the full article content via the public [FxTwitter API](https://github.com/FixTweet/FxTwitter)
3. Converts the article's rich content (headings, bold/italic text, lists, images, dividers) into a `.docx` file
4. Downloads the file locally

The output includes:

- Article title
- Cover image (embedded)
- Section headings
- Bold and italic text
- Bullet and numbered lists
- Inline images (embedded, fully offline)
- Section dividers

## Requirements

- Python 3.10+
- Internet access (to fetch the article and images)

## Installation

```bash
git clone <repo-url>
cd x-article-to-docx
pip install -r requirements.txt
```

## Usage

Start the local server:

```bash
python run.py
```

Open **http://127.0.0.1:8000** in your browser, paste an X Article URL, and click **Download DOCX**.

### Supported URL formats

- `https://x.com/username/article/1234567890`
- `https://x.com/username/status/1234567890`
- `https://twitter.com/username/article/1234567890`
- `https://twitter.com/username/status/1234567890`

Both `/article/` and `/status/` links work, as long as the post contains an X Article.

### Example

```
https://x.com/sairahul1/article/2067171101978071501
```

## Limitations

- **Public articles only** — content must be accessible without logging in. If FxTwitter cannot retrieve the full article, conversion will fail.
- **X Articles only** — regular tweets, threads without an article, and protected accounts are not supported.
- **Formatting** — the DOCX mirrors the article structure (headings, emphasis, images, lists) but will not be pixel-identical to X's web layout (fonts, exact spacing, etc.).

## Project structure

```
x-article-to-docx/
  app/
    main.py           # FastAPI web server
    fetcher.py        # URL parsing and FxTwitter API client
    docx_builder.py   # Article content to DOCX conversion
    templates/
      index.html      # Web UI
  requirements.txt
  run.py              # Entry point
```
