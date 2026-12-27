# SlideTeX

Write LaTeX equations in PowerPoint on Windows and Mac. Preview each equation as you type, then select it on the slide whenever you want to edit the source.

**[Download the add-in](https://kenjitsuji.github.io/SlideTeX/SlideTeX-Addin.zip)** · [Setup guide](docs/INSTALL.md) · [Example slides](https://kenjitsuji.github.io/SlideTeX/SlideTeX-Example.pptx) · [Try the browser editor](https://kenjitsuji.github.io/SlideTeX/)

![The SlideTeX button on the Home ribbon, a Gaussian integral selected on slide 2, and its LaTeX source and live preview in the right pane](docs/powerpoint.png)

_The [SlideTeX task pane](docs/taskpane.png) running in a simulated PowerPoint window._

## From the ribbon to the slide

1. [Install the add-in](docs/INSTALL.md) and open **Home → SlideTeX**.
2. Type `\frac{a}{b}` or pick an example from **Templates & history**. Try typing `\fr` and pressing **Tab** to complete the fraction. Press **Tab** again to move to the denominator.
3. Choose **Insert equation** or press **Ctrl+Enter** on Windows or **⌘+Enter** on Mac.
4. Select a SlideTeX equation to recover its original LaTeX, size, color and math style. Edit it and choose **Update equation**. Use **New** to start another one.

To try the example above, open the [sample presentation](https://kenjitsuji.github.io/SlideTeX/SlideTeX-Example.pptx) and select the Gaussian integral on slide 2. Pick a new color in the pane and choose **Update equation**. Slide 3 shows how to align a calculation across two lines.

The source is stored on the shape and travels with the PowerPoint file. Other people can view the slides without the add-in. They need SlideTeX to edit the original source.

On recent Microsoft 365 builds, SlideTeX updates a high-resolution transparent image fill on the same shape. It keeps the shape ID, center, manual scale and stacking order. Width and height follow the new equation's proportions. Animation references stay attached to the shape.

For vector output, open the arrow beside the main button and choose **Insert as a new SVG**. Older supported clients use SVG by default. In the task pane, updating an SVG replaces the picture. PowerPoint can lose picture-specific animations, links and other customizations during replacement.

## Standalone editor

Use the [online editor](https://kenjitsuji.github.io/SlideTeX/) or open `SlideTeX.html` from the [download package](https://kenjitsuji.github.io/SlideTeX/SlideTeX-Addin.zip) in a modern browser. The HTML file runs offline with no TeX installation, account or local server.

<details>
<summary>Preview the browser editor</summary>

![SlideTeX browser editor with a live preview of a Gaussian integral and a gallery of equation templates](docs/editor.png)

</details>

- **Save as PowerPoint** exports a slide with the original source, an SVG and a transparent PNG fallback.
- **Open** loads a .pptx file. Select an equation or choose **Add equation** on a slide. **Save a copy** downloads the full presentation with the current edit and leaves the original file untouched. Use the slide number to switch slides. Each save includes your previous saves from this session. Other drafts stay in the editor until you save them individually.
- Select **New** for another equation on the same slide. The **×** next to the filename closes the presentation and keeps the current formula in the editor. **Save equation only** exports that formula on its own slide.
- **Copy image** puts a transparent PNG on the clipboard. The export menu also includes SVG and PNG downloads. Keep the .pptx if you want to edit the source later.
- Use the bookmark to save a favorite. Select **History** to revisit equations you have exported or inserted.

Open standard, unsigned .pptx files up to 64 MB. The editor skips password-protected files, macro-enabled presentations and digital signatures. Open only files you trust. Embedded objects in the original remain in the copy. Review the result in PowerPoint before sharing.

## Math support

The editor uses MathJax 4. It supports AMS math, matrices, cases, `\text{speed}`, colors, chemistry with `\ce` and macros defined in the expression with `\newcommand`. Paste a single expression with or without delimiters such as `$...$` or `\[...\]`. The input limit is 4,096 UTF-16 code units.

For multiple lines, choose **Templates & history → Aligned equations** or use `align`, `align*` or `aligned`. Put `&` before each equals sign and use `\\` between lines. SlideTeX does not number equations automatically.

SlideTeX does not compile full LaTeX documents, load arbitrary packages, render TikZ or edit native PowerPoint equations. Text that uses system fonts can look different on another computer.

## Privacy

- Rendering and .pptx processing stay on your device. The add-in loads its interface from its HTTPS host and Office.js from Microsoft.
- Everyone with the file can read the source stored in its shape tags. Omit sensitive information from LaTeX comments.
- The editor stores up to 24 recent equations and 60 favorites locally when storage is available. Unsaved drafts tied to slide selections last only while the pane is open.

## Development

Use Node.js 22.12 or later and npm.

```sh
npm ci
npm run dev
```

```sh
npm run package
npm test
npx playwright install chromium webkit
npm run test:e2e
```

`npm run package` builds the standalone editor, task pane, icons and manifest in `dist/` and creates the downloadable files in `release/`. See [hosting and deployment](docs/INSTALL.md#self-hosting) to change the HTTPS origin.

Automated Office tests use a simulated PowerPoint host. Follow the [desktop check](docs/INSTALL.md#check-your-installation) to verify your version of PowerPoint before a live presentation.

## License

SlideTeX is available under the [MIT License](LICENSE). Bundled libraries, icons and fonts retain their [own licenses](https://kenjitsuji.github.io/SlideTeX/THIRD-PARTY.txt). The download includes `LICENSE.txt` and `THIRD-PARTY.txt`. Both notices are also embedded in the standalone editor and the task pane.
