<div align="center">

# All-in-one

**Everything you reach for in PowerPoint, in a single ribbon tab.**

![PowerPoint for Windows](https://img.shields.io/badge/PowerPoint-Windows-B7472A?style=flat-square&logo=microsoftpowerpoint&logoColor=white)
[![Release](https://img.shields.io/github/v/release/etoome/All-in-one?style=flat-square)](https://github.com/etoome/All-in-one/releases/latest)
[![Downloads](https://img.shields.io/github/downloads/etoome/All-in-one/total?style=flat-square)](https://github.com/etoome/All-in-one/releases)
[![Stars](https://img.shields.io/github/stars/etoome/All-in-one?style=flat-square)](https://github.com/etoome/All-in-one/stargazers)

[**Download**](https://github.com/etoome/All-in-one/releases/latest) · [Features](#features) · [Changelog](CHANGELOG.md) · [Contributing](CONTRIBUTING.md)

<img src="docs/screenshots/ribbon.png" alt="All-in-one ribbon in PowerPoint" width="900">

</div>

## Install

Requires Windows and desktop PowerPoint.

1. Download `All-in-one-v1.4.0.zip` from the [latest release](https://github.com/etoome/All-in-one/releases/latest).
2. Open the zip and double-click **Install.cmd**.
3. If Windows shows a security warning, choose **Run**.
4. Restart PowerPoint. The **All-in-one** tab appears first on the ribbon.

No administrator rights needed; the add-in installs for your user only.

The add-in checks for updates daily. When a new version is out, an **Update** group appears at the start of the tab.

<details>
<summary>Uninstall</summary>

Run `Install.cmd -Uninstall` from the extracted folder, then restart PowerPoint and the tab is gone.

</details>

## Features

Each group below has its own screenshot. Buttons that are unavailable for the current selection are greyed out.

### Update

![Update group](docs/screenshots/update.png)

This group appears when a new release is available.

| Icon | Button | What it does |
| --- | --- | --- |
| <img src="src/ui/icons/update.png" width="20" alt=""> | Update | Open the download page for the new version. |
| <img src="src/ui/icons/info.png" width="20" alt=""> | What's new | Open the changelog. |
| <img src="src/ui/icons/remindLater.png" width="20" alt=""> | Remind me later | Hide the update notice for 7 days. |

### Slides

![Slides group](docs/screenshots/slides.png)

New Slide and Layout use PowerPoint's built-in galleries (Layout is unavailable in Slide Master view). Slide Master opens Master View; Close Master View returns to the previous view.

### Shape

![Shape group](docs/screenshots/shape.png)

Insert shapes, use Edit Shape to change a shape or edit its points, and apply Shape Effects such as shadows, glows, or reflections.

### Edit

![Edit group](docs/screenshots/edit.png)

Use the built-in Fill, Outline, and Font Color controls to change colours. The Format Shape launcher opens options for fill, line, size, and text box settings.

### Text

![Text group](docs/screenshots/text.png)

Choose a font and size, increase or decrease font size, apply Italic, Strikethrough, Bold, or Underline, change case, clear formatting, and align text left, center, right, or justified. The Text Align gallery provides additional alignment options. The Font launcher opens character formatting options.

### Paragraph

![Paragraph group](docs/screenshots/paragraph.png)

Set bullets or numbering, decrease or increase indent, change text direction, and adjust line spacing. The Paragraph launcher opens indent, spacing, and alignment options.

### Size

![Size group](docs/screenshots/size.png)

Width and Height use PowerPoint's built-in controls.

| Icon | Button | What it does |
| --- | --- | --- |
| <img src="src/ui/icons/aspectRatioLocked.png" width="20" alt=""> / <img src="src/ui/icons/aspectRatioUnlocked.png" width="20" alt=""> | Lock aspect ratio | Toggle proportional resizing for the selected shapes. |
| <img src="src/ui/icons/sameWidth.png" width="20" alt=""> | Same Width | Match all selected shapes to the first-selected shape's width. |
| <img src="src/ui/icons/sameHeight.png" width="20" alt=""> | Same Height | Match all selected shapes to the first-selected shape's height. |
| <img src="src/ui/icons/matchSize.png" width="20" alt=""> | Same Size | Match all selected shapes to the first-selected shape's size. |

### Transform

![Transform group](docs/screenshots/transform.png)

Rotate left or right by 90 degrees and flip horizontally or vertically with PowerPoint's built-in controls.

| Icon | Button | What it does |
| --- | --- | --- |
| <img src="src/ui/icons/swapShapePositions.png" width="20" alt=""> | Switch Position | Swap the top-left positions of two selected shapes. |

### Arrange

![Arrange group](docs/screenshots/arrange.png)

Group or ungroup shapes, bring shapes to the front or forward one level, and send them to the back or backward one level.

### Alignment

![Alignment group](docs/screenshots/alignment.png)

Align selected shapes to the first shape you selected, or use the arrow menu to align to the slide or group. Distribute shapes between the outer shapes, or use the arrow menu's **Space Around** and **No Space Around** options. Increase or decrease horizontal and vertical spacing. See the [Align and Distribute guide](docs/user-guide/align-distribute.md) for details.

| Icon | Button | What it does |
| --- | --- | --- |
| <img src="src/ui/icons/alignHorizontalLeft.png" width="20" alt=""> | Align Left | Align left edges to the first-selected shape. |
| <img src="src/ui/icons/alignHorizontalCenter.png" width="20" alt=""> | Align Center | Center horizontally on the first-selected shape. |
| <img src="src/ui/icons/alignHorizontalRight.png" width="20" alt=""> | Align Right | Align right edges to the first-selected shape. |
| <img src="src/ui/icons/alignVerticalTop.png" width="20" alt=""> | Align Top | Align top edges to the first-selected shape. |
| <img src="src/ui/icons/alignVerticalCenter.png" width="20" alt=""> | Align Middle | Center vertically on the first-selected shape. |
| <img src="src/ui/icons/alignVerticalBottom.png" width="20" alt=""> | Align Bottom | Align bottom edges to the first-selected shape. |
| <img src="src/ui/icons/alignLeftToContainer.png" width="20" alt=""> <img src="src/ui/icons/alignCenterToContainer.png" width="20" alt=""> <img src="src/ui/icons/alignRightToContainer.png" width="20" alt=""> <img src="src/ui/icons/alignTopToContainer.png" width="20" alt=""> <img src="src/ui/icons/alignMiddleToContainer.png" width="20" alt=""> <img src="src/ui/icons/alignBottomToContainer.png" width="20" alt=""> | Align to Slide/Group | From each Align button's arrow: align to the slide, or to the group when the shapes are inside one. |
| <img src="src/ui/icons/distributeHorizontal.png" width="20" alt=""> | Distribute Horizontally | Even out the gaps between three or more shapes; the outer shapes stay put. |
| <img src="src/ui/icons/distributeVertical.png" width="20" alt=""> | Distribute Vertically | Even out the gaps between three or more shapes; the outer shapes stay put. |
| <img src="src/ui/icons/distributeHorizontalSpaceAround.png" width="20" alt=""> <img src="src/ui/icons/distributeVerticalSpaceAround.png" width="20" alt=""> | Space Around | From the Distribute arrow: spread shapes across the slide or group with equal gaps at the edges. |
| <img src="src/ui/icons/distributeHorizontalNoSpaceAround.png" width="20" alt=""> <img src="src/ui/icons/distributeVerticalNoSpaceAround.png" width="20" alt=""> | No Space Around | From the Distribute arrow: spread shapes across the slide or group with the outer shapes against its edges. |
| <img src="src/ui/icons/spacingHorizontalIncrease.png" width="20" alt=""> | Increase Horizontal Spacing | Add space between the selected shapes, keeping them centered. |
| <img src="src/ui/icons/spacingHorizontalDecrease.png" width="20" alt=""> | Decrease Horizontal Spacing | Reduce space between the selected shapes, keeping them centered. |
| <img src="src/ui/icons/spacingVerticalIncrease.png" width="20" alt=""> | Increase Vertical Spacing | Add space between the selected shapes, keeping them centered. |
| <img src="src/ui/icons/spacingVerticalDecrease.png" width="20" alt=""> | Decrease Vertical Spacing | Reduce space between the selected shapes, keeping them centered. |

### Formatting

![Formatting group](docs/screenshots/formatting.png)

Copy formatting from one shape, then apply all of it or choose individual properties on other selected shapes. Format Painter is also available.

| Icon | Button | What it does |
| --- | --- | --- |
| <img src="src/ui/icons/copyShapeFormatting.png" width="20" alt=""> | Copy Formatting | Copy the selected shape's formatting for reuse. |
| <img src="src/ui/icons/applyAllFormatting.png" width="20" alt=""> | Apply All | Apply all copied formatting to selected shapes. |
| <img src="src/ui/icons/applyFillColor.png" width="20" alt=""> | Apply Fill Color | Apply the copied fill colour and transparency. |
| <img src="src/ui/icons/applyLineStyle.png" width="20" alt=""> | Apply Line Style | Apply the copied outline colour, weight, dash, and transparency. |
| <img src="src/ui/icons/applyTextColor.png" width="20" alt=""> | Apply Text Color | Apply the copied text colour and transparency. |
| <img src="src/ui/icons/applyWidth.png" width="20" alt=""> | Apply Width | Apply the copied width, ignoring the aspect ratio lock. |
| <img src="src/ui/icons/applyHeight.png" width="20" alt=""> | Apply Height | Apply the copied height, ignoring the aspect ratio lock. |
| <img src="src/ui/icons/applyPosition.png" width="20" alt=""> | Apply Position | Move shapes to the copied left and top position. |
| <img src="src/ui/icons/applyShapeType.png" width="20" alt=""> | Apply Type | Change selected AutoShapes to the copied shape type. |
| <img src="src/ui/icons/applyShapeAngles.png" width="20" alt=""> | Apply Angles | Apply the copied rotation and corner or handle angles. |
| <img src="src/ui/icons/applyTextMargins.png" width="20" alt=""> | Apply Margins | Apply the copied internal text margins. |
| <img src="src/ui/icons/applyFontSize.png" width="20" alt=""> | Apply Font Size | Apply the copied font size to text in selected shapes. |
| <img src="src/ui/icons/applyBulletStyle.png" width="20" alt=""> | Apply Bullet | Apply the copied bullet or numbering style. |
| <img src="src/ui/icons/applyLineSpacing.png" width="20" alt=""> | Apply Line Spacing | Apply copied line and paragraph spacing. |

### Merge

![Merge group](docs/screenshots/merge.png)

PowerPoint's built-in Merge Shapes controls include Union, Subtract, Fragment, Intersect, Combine, and Convert to Freeform.

| Icon | Button | What it does |
| --- | --- | --- |
| <img src="src/ui/icons/mergeTextShape.png" width="20" alt=""> | Merge Text/Shape | Merge selected text boxes, or move their text into a selected shape while preserving formatting. |
| <img src="src/ui/icons/convertShapesToTable.png" width="20" alt=""> | Shapes to Table | Convert grid-arranged shapes into a table with their text, font, and fill; deletes the original shapes. |

### Table

![Table group](docs/screenshots/table.png)

Insert a table, merge or split cells, insert rows above or below, insert columns left or right, and distribute table rows or columns with PowerPoint's built-in controls.

### Language

![Language group](docs/screenshots/language.png)

Set the editing and proofing language for text on every slide, slide master, and layout.

| Icon | Button | What it does |
| --- | --- | --- |
| <img src="src/ui/icons/proofingLanguage.png" width="20" alt=""> | Set Language | Choose a language for the presentation. |
| <img src="src/ui/icons/flagUnitedKingdom.png" width="20" alt=""> | English (UK) | Set the presentation language to English (UK). |
| <img src="src/ui/icons/flagUnitedStates.png" width="20" alt=""> | English (US) | Set the presentation language to English (US). |
| <img src="src/ui/icons/flagFrance.png" width="20" alt=""> | French | Set the presentation language to French. |
| <img src="src/ui/icons/flagNetherlands.png" width="20" alt=""> | Dutch | Set the presentation language to Dutch. |

### Slide Thumbnail Menu

![Slide thumbnail context menu](docs/screenshots/context-menu.png)

Right-click a slide thumbnail to access these commands.

| Icon | Button | What it does |
| --- | --- | --- |
| <img src="src/ui/icons/archiveSlides.png" width="20" alt=""> | Archive | Move selected slides to an Archive section at the end of the presentation. |
| <img src="src/ui/icons/restoreSlides.png" width="20" alt=""> | Restore | Move selected slides out of the Archive section. |

## For developers

Building from source or contributing? See [CONTRIBUTING.md](CONTRIBUTING.md).

## License

[MIT](LICENSE). Third-party icon attributions are in [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).
