# TCET Practical Generator

**Open it: https://akashv31.github.io/practical-generator/**

Makes practicals and project reports in the TCET format, as Word or PDF. Runs entirely in the browser, on a laptop or a phone. Nothing you type is uploaded; it is saved in the browser you use.

## Use it

- **Laptop:** double-click `index.html`, or open the website.
- **Phone:** open the website. To keep it like an app, choose *Add to Home screen* in the browser menu. After the first visit it also opens without internet.

## Editing

- **Side by side** shows the finished pages next to the editor while you type, on screens at least 1180 px wide. Click anything on a page to edit it.
- An empty document opens with a **Start here** box: paste the whole answer from an AI chat, import a file, or just type below.
- **Before you print**, above the pages, lists what is missing, such as the number or the screenshots. Click a line to go there. It also finds sentences that were cut over two lines, as happens with text copied from a PDF, and **Join them** repairs those.
- **Undo** and **Redo** (Ctrl + Z, Ctrl + Y) cover everything: typing, pictures, headings, sizes and **Paste all**. They last until the page is closed.
- Each picture can have a **caption**, numbered "Fig. 1:" and so on in the order of the document, and can be **cropped**.
- **Conclusion** can be typed. Leave it empty to print ruled lines for writing by hand.

## Advanced mode: headings and line spacing

Turn on **Advanced mode** beside **Fewer pages** (on a phone, under **Layout**) to see the controls below. Turning it off only hides them; the document stays as you made it.

**Edit** under a picture, or a click on it in the preview, opens a window to set its size, its side of the page and its place under any heading, to sharpen a slightly blurry or small screenshot, to make it lighter so that it needs less ink, and to invert its colours for screenshots of dark terminals. With a mouse, pictures can also be dragged to another place on the pages, and resized by the dot at their corner. Pictures that fit next to each other share a row: two at 50%, three at 33% and so on, or drop one beside another on the page. Pictures go between lines of text; text does not flow around them.

**Add heading** gives a practical a heading of your own, with text, tables, pictures and code. Drag the dots beside any heading to move it; the page folds down to its headings while you drag. The arrow keys work on the dots too. **Remove** takes any heading out. A college heading keeps what was in it, and **Bring back** beside **Add heading** returns it. A new practical starts with the same headings in the same order. Reports work the same way.

Under **Conclusion**, set how many ruled lines are left for handwriting, and use − and + to change the space between them.

## Content from an AI chat

Paste [ai-prompt.txt](ai-prompt.txt) into a new AI chat first. After that, ask for any practical or report in the same chat, copy the code block it answers with, and put it in the app with **Paste all**.

**Import file** does the same with a `.txt` or `.md` file: ask the chat for a file, then choose it or drop it on the page. The app sees by itself whether it is a practical or a report. The file fills the open document if that is empty or has the same number or title. Otherwise it gets a new one, so nothing you wrote is replaced. Several files can be chosen at once.

The **Start here** box of an empty document, which Advanced mode shows on every document as **Fill from text**, does the same without a file: paste the whole answer there and press **Use this text**.

## Fewer pages

**Fewer pages** is on by default (on a phone, tap *Layout* to find it). It always:

- starts text on the same line as its heading, as in "Theory: A join combines…". Turn off **Text beside headings** to start it on the line below, or in Advanced mode untick **Start beside this heading** under a single heading. Tables, pictures and code always start below. Reports leave this off until you turn it on.
- closes the gaps between headings, puts pictures side by side, and lets report sections follow each other.

And only when it saves a page, no more than needed: smaller pictures, code down to 8 pt, a lower marks table, and ruled lines and headings closer together. Your text and heading sizes, and pictures you sized yourself, are never changed. The line above the preview says how many pages it saved and what was made smaller.

Points and questions line up below their heading. If that would cost a page, the first one goes beside the heading instead.

**Points in two columns**, shown in Advanced mode, saves more: the short points of a list go side by side, so they use the right half of the page too. Lists that would not get clearly shorter stay as they are, and if the columns would add a page, the app leaves them out.

Turn **Fewer pages** off for the roomier college look.

**Visually clean** spreads the document out so that its pages look full, down to the last one. It opens up the lines, the gaps between headings, the ruled lines and the marks table evenly, without adding pages. The page margins are narrower, and the college header, which the template squeezes, is printed in its true shape across the text. Lists line up below their heading, short code stays on one page where the pages allow it, and pictures get a thin edge. Text sizes, pictures and a line spacing you set yourself stay as they are. It works with **Fewer pages** on or off: with both on, the app first finds the fewest pages and then fills them. If the last page has only a few lines on it, the spacing stops before it looks stretched, so that page may keep some empty space.

## Sharing with share2.me

**Share** saves the document as PDF or Word and opens [share2.me](https://share2.me/) at the right page in a new tab. Choose the saved file there; share2.me does not accept files straight from other websites.

- **Get a code** opens its sending page. Press *Generate Share Code* and type that code on the computer that should get the file. Keep the page open until the file has arrived.
- **Send to a code** opens the inbox of the code you were given, such as `STY392`. The code is not remembered. A code with only numbers is for getting a file, not for sending one.

The app itself uploads nothing: only the file you add on share2.me goes there.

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
