# CVtype — Word CV to LaTeX

A small, static web app that converts a Word or PDF CV (or pasted CV text) into clean, copy-ready LaTeX.

## Run it on a Mac

Double-click **Start CVtype.command** and keep its small Terminal window open while using the app. Your browser will open automatically at:

`http://127.0.0.1:8765/`

If macOS asks for confirmation the first time, right-click the launcher, choose **Open**, then confirm.

## How it works

- `.docx` files are read locally with Mammoth.js and PDFs with PDF.js.
- Word headings, paragraph breaks, lists, table rows, and bold runs are preserved where the source format exposes them.
- Legacy `.doc` files are converted locally using macOS `textutil`, avoiding garbled binary output.
- The first non-empty line is treated as the candidate's name.
- Familiar CV section headings and bullet points are detected automatically.
- LaTeX special characters are escaped to prevent compilation errors.
- Users can choose Classic, Modern, or Compact formatting and A4 or US Letter paper.
- Simple controls cover visual style, paper size, and one-page or natural-length output; typography and spacing are chosen automatically.
- An optional JPG or PNG profile photo can be placed at the top-left or top-right.
- The generated `.tex` can be copied or downloaded.

No CV data is uploaded or stored. The app needs an internet connection on first load for the fonts and Mammoth.js CDN dependency.
