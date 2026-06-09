# LaTeX2MSWord

A command-line interface (CLI) tool that automates the conversion of LaTeX equations into native Microsoft Word Equations (OMath) using the Windows COM API.

## Requirements

* Windows
* Microsoft Word
* Python 3.7 or higher

## Installation

1. Clone this repository:
   ```bash
   git clone https://github.com/kondziux1/LaTeX2MSWord.git
   cd LaTeX2MSWord
   ```
2. Install the required dependency:
   ```bash
   pip install pywin32
   ```

## Usage

Run the script by passing the input document and the desired output path.

```bash
python latex2word.py input.docx output.docx [options]
```

### Arguments & Flags

* `input` (Required): Path to the source `.docx` file containing raw LaTeX delimiters.
* `output` (Required): Path to save the converted `.docx` file.
* `-q`, `--quiet`: Run silently. Suppresses all console output and ensures MS Word runs entirely in the background. Recommended for automation or batch processing.
* `-v`, `--verbose`: Enable verbose logging to output the exact LaTeX string of each successfully converted equation.
* `--show-word`: Forces the MS Word GUI to remain visible during processing. Useful for debugging specific equations that fail to render natively. *(Note: This flag is ignored if `--quiet` is used).*

### Examples

**Standard Execution:**
```bash
python latex2word.py draft.docx final.docx
```

**Silent Execution (No Output/UI):**
```bash
python latex2word.py draft.docx final.docx -q
```

## Technical Details

The tool parses the document's content stream for standard LaTeX delimiters (`$$...$$` for display equations, `$...$` for inline). It sanitizes formatting edge-cases (such as carriage returns and degree symbols) and passes the cleaned string to Word's `OMaths.Add()` method. 

It attempts to construct the equation using the standard `BuildUp()` API. Because the COM API frequently fails to build inline equations natively, the script includes a fallback routine that simulates a UI-level text selection to force the rendering engine to evaluate the object.

## License

MIT License.