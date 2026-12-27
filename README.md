# SlideCount

SlideCount adds page numbers like **3/13** to PowerPoint. Group several slides into one page, leave hidden slides out of the total and start an appendix at **A1/5**. The numbers are editable PowerPoint text boxes, so viewers can see them without installing anything.

**[Download for Windows and Mac](https://kenjitsuji.github.io/SlideCount/SlideCount-Addin.zip)** · [Install in PowerPoint](docs/INSTALL.md) · [Open the browser editor](https://kenjitsuji.github.io/SlideCount/) · [Example presentation](public/SlideCount-Example.pptx)

![SlideCount showing a shared page number for slides 2 and 3, a skipped hidden slide and a separate appendix](docs/editor.png)

## In PowerPoint

1. Open **Home → SlideCount**. See [installation and task pane screenshots](docs/INSTALL.md) for first-time setup.
2. Select two or more slide thumbnails and click **Group**. Each selected slide will show the same page number. Use **Ungroup** to separate them.
3. In **Settings**, keep **Skip hidden slides** on and choose the first appendix slide under **Appendix starts at**. Choose **None** to count the entire deck together.
4. Check the **Page** column, choose **Apply numbers** and save your presentation.

With **Update automatically** enabled, SlideCount checks the presentation while the pane is open, visible and free of pending edits. Changes normally appear within one check, about 12 seconds on a small deck. Reopen the pane after editing with it closed. Use **Update numbers** before presenting or exporting if you want an immediate refresh.

## How the count works

In the [eight-slide example](public/SlideCount-Example.pptx), slides 2 and 3 show two steps of one idea. Slide 4 is hidden. The appendix begins on slide 7.

| PowerPoint slide | 1   | 2       | 3       | 4   | 5   | 6   | 7        | 8        |
| ---------------- | --- | ------- | ------- | --- | --- | --- | -------- | -------- |
| Page number      | 1/4 | **2/4** | **2/4** | —   | 3/4 | 4/4 | **A1/2** | **A2/2** |

- **Group** counts the first included slide in a group once. Later members reuse that number, even if you select nonadjacent slides. A group crossing the appendix boundary counts once per section.
- **Exclude** omits selected slides without hiding them in PowerPoint. **Include** clears that exclusion. The hidden-slide and first-slide switches still apply.
- **Appendix starts at** follows the chosen slide when you reorder the deck. If you delete that slide, choose a new start or clear the appendix. If the start is hidden, the next included slide gets A1.
- **Appearance** controls the position, margin, font size, bold weight and color. Manual updates reapply these settings to SlideCount numbers.
- **Remove numbers** removes only SlideCount text boxes and keeps your rules. Turn off PowerPoint's built-in slide numbers separately to avoid duplicates.

## Browser and offline use

Open the [browser editor](https://kenjitsuji.github.io/SlideCount/) or open `SlideCount.html` from the ZIP. Drop in an unsigned, unencrypted `.pptx` file up to 64 MB and choose **Save a copy**. Reopen the downloaded copy to adjust its settings. The bundled example includes rendered slide previews. Other decks show the slide title and highlight the number position at the correct aspect ratio.

SlideCount processes your presentation on your device. The Office pane reads a compressed copy to identify hidden slides, then uses Office.js to write the page numbers. It requires access to the current presentation, PowerPointApi 1.5 and a working compressed-file API. The hosted add-in needs internet access. The standalone HTML file works offline. See [compatibility and limits](docs/INSTALL.md#compatibility-and-limits).

## Development

Use Node.js 22.12 or newer and npm.

```sh
npm ci
npm run dev
```

To build and verify both the browser editor and PowerPoint add-in, run the following commands.

```sh
npm test
npm run package
npx playwright install chromium webkit
npm run test:e2e
```

The package command builds the site in `dist/` and the downloads in `release/`. Browser tests use Chromium and WebKit, including an Office.js test double. For desktop checks, follow the [PowerPoint checklist](docs/INSTALL.md#check-the-installation). See [deployment](docs/INSTALL.md#hosting) to change the HTTPS host.

## License

[MIT](LICENSE). The installer includes the licenses for the bundled libraries, icons and font in `THIRD-PARTY.txt`.
