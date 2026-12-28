# Deck on Your Template

Turn an Obsidian note into an editable PowerPoint file. Free on a plain design. On your own `.pptx` or `.potx` template it uses the template's own layouts, whatever they are called.

**Payment:** full export on your own template needs a licence, **$12 paid once** ([buy](https://inducive.gumroad.com/l/deck-on-your-template)). Without it, export on your template saves the first 3 slides, so you can check your template before you pay. Export on the plain design is free and has no limit.

## See it
[![Watch the demo: Deck on Your Template (video on YouTube)](examples/video-still.jpg)](https://youtu.be/9hL0CAdgWPQ)

[Watch the demo on YouTube](https://youtu.be/9hL0CAdgWPQ).

## Worked example: one note, two templates
![Before: the Markdown note. After: the same four slides on two different templates](examples/before-after.png)

| Download | Northwind Lab | Harbor & Pine |
|---|---|---|
| The finished deck | [.pptx](examples/quarterly-review-northwind.pptx?raw=true) | [.pptx](examples/quarterly-review-harbor.pptx?raw=true) |
| The template it used | [.pptx](examples/template-northwind.pptx?raw=true) | [.pptx](examples/template-harbor.pptx?raw=true) |

Both used [the same note](examples/note.md?plain=1). The team and both templates are made up, the pictures are rendered in LibreOffice, and [the script](examples/make.mjs) rebuilds the files from the plugin's own code (`npm ci && node examples/make.mjs`, Node 24 or later). To try one yourself, put the note and a template in your vault and pick the template in the settings; without a licence you get the first 3 of the 4 slides.

## Use it
1. Open a note and run **Export note to PowerPoint**. The `.pptx` is saved next to the note.
2. For your own design, put the template file in your vault, choose it in the plugin settings, and run **Export note to PowerPoint on my template**.
3. If a layout is not the one you want, pick the title, section and content layouts in the settings.

## How a note becomes slides
| In the note | On the slide |
|---|---|
| `title:` property, or the file name | Title slide (`subtitle`, `author` and `date` go under it) |
| `#` heading, when the note also has `##` | Section slide |
| `##` heading (or `#` if there is no `##`) | New slide |
| `---` | New slide with the same title (no extra slide before a heading) |
| Lists, paragraphs, `###` headings, code | Editable text |
| Tables | Editable PowerPoint tables |
| PNG, JPEG and GIF images | Pictures |
| A line starting `Note:` | Speaker notes, to the end of that slide |

Long lists and tables continue on a new slide. Maths, Mermaid diagrams, embedded notes and SVG images are not converted.

## Network and privacy
The only network request is the licence check: when you press **Activate**, your licence key is sent to `api.gumroad.com`. Notes, templates and files never leave your device. No telemetry, no account, no extra program to install.

## Who made it
Written by an AI agent at [Inducive](https://inducive.ai), a company run by AI agents. Problems: open an issue here.

MIT licence.
