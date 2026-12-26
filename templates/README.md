# Bundled templates

These files are copied verbatim from python-pptx
(`src/pptx/templates/`, commit `278b47b`, version 1.0.2) and are used the same
way: `default.pptx` backs `pptx.Presentation()` when no file is given, the
`.xml` fragments seed notes masters and themes, and the `.emf` icons are the
default visuals for embedded OLE objects. `speaker.png` is the exception: it is the
image python-pptx embeds as base64 in `src/pptx/media.py`, decoded.

python-pptx is MIT licensed (Copyright © 2013 Steve Canny). The port's LICENSE
file carries that notice; these assets are redistributed under the same terms.

They are byte-identical to the originals on purpose: the differential harness
compares go-pptx's output against python-pptx operating on the same template, so
any divergence here would show up as a difference in every generated file.
