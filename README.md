# mpl_to_pptx

The program allows one to import an svg figure to powerpoint with text that inherits (and is also editable) the font and text size of the presentation.
When imported to powerpoint the file should be opened and copied to the slide in order to work properly.

Export Matplotlib figures to PowerPoint (`.pptx`) as a single grouped object containing:
1. Pure vector `.svg` plot geometry (curves, axes, ticks, markers, legend symbols).
2. Unified, multi-character PowerPoint text boxes that inherit your parent presentation's theme font, size, and color.

## Installation

```bash
pip install git+[https://github.com/](https://github.com/)<your-username>/mpl_to_pptx.git
```

## Usage

```python
import matplotlib.pyplot as plt
from mpl_to_pptx import save_figure_to_pptx

plt.plot([1, 2, 3], [1, 4, 9], label="Quadratic")
plt.title("Sample Plot")
plt.legend()

save_figure_to_pptx(plt, "figure.pptx")
plt.show()
```