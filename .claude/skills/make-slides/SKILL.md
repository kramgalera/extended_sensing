---
name: make-slides
description: Generate a .pptx PowerPoint presentation from a simple text/markdown outline. Use when the user asks to create slides, a deck, or a PowerPoint from a list of topics or an outline.
---

# Make Slides

Turn a plain outline into a `.pptx` file using `python-pptx`.

## When to use

The user provides an outline (a title plus a list of sections/bullets) and wants
a PowerPoint deck. Each top-level item becomes a slide; nested bullets become the
slide body.

## Steps

1. Ensure the dependency is available:
   ```bash
   python3 -c "import pptx" 2>/dev/null || pip install python-pptx
   ```

2. Write the outline into a Python script that builds the deck. Use this pattern:
   ```python
   from pptx import Presentation
   from pptx.util import Pt

   prs = Presentation()

   # Title slide
   title_layout = prs.slide_layouts[0]
   slide = prs.slides.add_slide(title_layout)
   slide.shapes.title.text = "DECK TITLE"
   slide.placeholders[1].text = "Subtitle / author"

   # Content slides: one per section
   bullet_layout = prs.slide_layouts[1]
   sections = [
       ("Section heading", ["bullet one", "bullet two"]),
   ]
   for heading, bullets in sections:
       s = prs.slides.add_slide(bullet_layout)
       s.shapes.title.text = heading
       body = s.placeholders[1].text_frame
       body.text = bullets[0]
       for b in bullets[1:]:
           p = body.add_paragraph()
           p.text = b
           p.level = 0

   prs.save("output.pptx")
   ```

3. Run the script, then deliver the `.pptx` to the user (send it in chat, or
   commit + push if they want it in the repo).

## Notes

- Keep bullets short (one idea per line).
- If the user gives a markdown outline, map `#`/`##` headings to slide titles and
  `-` items to bullets.
