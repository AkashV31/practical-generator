# TCET Practical Generator

**Open it: https://akashv31.github.io/practical-generator/**

Makes practicals and project reports in the TCET format, as Word or PDF. Runs entirely in the browser, on a laptop or a phone. Nothing you type is uploaded; it is saved in the browser you use.

## Use it

- **Laptop:** double-click `index.html`, or open the website.
- **Phone:** open the website. To keep it like an app, choose *Add to Home screen* in the browser menu. After the first visit it also opens without internet.

## Advanced mode: headings and line spacing

Tick **Advanced mode** beside **Fewer pages** (on a phone, under **Layout**) to see the controls below. Unticking it only hides them; the document stays as you made it.

**Add heading** gives a practical a heading of your own, with text, tables, pictures and code. Drag the dots beside any heading to move it; the page folds down to its headings while you drag. The arrow keys work on the dots too. **Remove** takes any heading out. A college heading keeps what was in it, and **Bring back** beside **Add heading** returns it. A new practical starts with the same headings in the same order. Reports work the same way.

Under **Conclusion**, set how many ruled lines are left for handwriting, and use − and + to change the space between them.

## Content from an AI chat

Paste [ai-prompt.txt](ai-prompt.txt) into a new AI chat first. After that, ask for any practical or report in the same chat, copy the code block it answers with, and put it in the app with **Paste all**.

## Fewer pages

The **Fewer pages** box is ticked by default (on a phone, tap *Layout* to find it). It closes the gaps between sections, puts pictures side by side, and lets report sections follow each other. Pictures, code (down to 8 pt) and the marks table are made smaller only when that saves a page. Untick it for the roomier college look. A picture you set to full or half width keeps that size.

## Put it on GitHub Pages

1. Create a new **public** repository on GitHub.
2. Upload these: `index.html`, `sw.js`, `manifest.webmanifest`, `.nojekyll`, and the `app` and `icons` folders. **Do not upload `reference`**: it holds sample reports with names and roll numbers.
3. In the repository open **Settings → Pages**. Under *Branch* choose `main` and `/ (root)`, then **Save**.
4. After a minute or two the address appears on the same page: `https://<your-username>.github.io/<repository>/`

To update the website later, run `python tools/set_versions.py`, then upload the changed files and `index.html` again. The new version appears the next time the page is opened.

## Writing in the text boxes

| Type | Get |
|---|---|
| `## Name` | sub-heading |
| `- text`, `  - text` | bullet, sub-point |
| `1. text` | numbered list |
| `**text**`, `*text*` | bold, italic |
| `\| a \| b \|` | table |
| `[image 1]` | where picture 1 goes |

## Files

- `app/template.js`: the college header, watermark and marks table, taken from a finished practical by `tools/make_template.py`.
- `app/fonts.js`: Tinos, a free font with the same letter widths as Times New Roman, packed by `tools/make_fonts.py`. Licence in `app/fonts-license.txt`.
