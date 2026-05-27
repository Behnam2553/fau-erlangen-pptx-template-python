# FAU PowerPoint Template Generator

This folder is a reusable Python project for generating a four-slide FAU-style PowerPoint template.

## Slides

1. Title page
2. Contents page generated from `content.md`
3. General content page
4. Thank-you page

## Setup

```powershell
python -m pip install -r requirements.txt
```

## Generate

```powershell
python generate_template.py
```

The generated deck is saved to:

```text
output/fau_template_deck.pptx
```

If that file is already open and cannot be overwritten, the generator saves a timestamped copy such as:

```text
output/fau_template_deck_YYYYMMDD_HHMMSS.pptx
```

Preview PNGs are saved to:

```text
output/previews/
```

## Editing

Edit the generic constants near the top of `generate_template.py` to change the default title, subtitle, presenter placeholder, footer text, and example slide copy.

Edit `content.md` to change the contents slide. Numbered list items and bullet list items are both supported.
