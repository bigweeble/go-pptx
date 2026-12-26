# Differences from python-pptx

Some python-pptx 1.0.2 bugs are fixed here rather than reproduced, so output
differs from it in these places:

- Reading a `Color()` on a font or line, or the `Fill()` of a line or a
  background, does not change the file.
- Grouping existing shapes is an error if one is on another slide.
- Merging table cells keeps an equation that is a cell's only content.
- Cropping a picture to a different shape clears the old shape's adjustments.
- Setting a link keeps the rest of the link element, such as its screen tip.
- Creating a notes master also lists it in `presentation.xml`.
- Adding a movie uses the timing inside `mc:AlternateContent` when it is there,
  rather than adding a second `p:timing`.
- Generated chart axis ids are unsigned, as the schema requires.
- The up-down arrow has two adjustments, not four.
- `Categories()` returns "" for a blank label, not "None".
- Date categories keep their time of day.
- Shapes inside `mc:AlternateContent`, such as text boxes holding equations, are
  included. Only the preferred version is read and edited, not the fallback
  kept for older applications.
- A new presentation does not say Steve Canny last modified it.
- `SetFollowMasterBackground` exists; python-pptx documents it but has no setter.

## Fitting text

`FitText` diverges from python-pptx in one place deliberately: where a single
word is wider than the shape, python-pptx raises `TypeError` from inside its
line breaker, and go-pptx gives the word a line of its own and returns a size.

## Media format

`_MediaFormat` has no Go counterpart because it has no properties in python-pptx
either; it is an empty class.
