import argparse
import logging
import re
import sys
import time
from pathlib import Path
from typing import Tuple, Any

# Intercept the quiet flag early to silence even the missing dependency error
_is_quiet = "-q" in sys.argv or "--quiet" in sys.argv

try:
    import win32com.client
except ImportError:
    if not _is_quiet:
        print("Error: The 'pywin32' library is required.")
        print("Please install it using: pip install pywin32")
    sys.exit(1)

# Word COM constants
WD_COLLAPSE_END = 0
WD_MATH_DISPLAY = 0
WD_MATH_INLINE = 1
MAX_EQUATION_LENGTH = 2500

# Initialize logger (configured in main)
logger = logging.getLogger(__name__)


def preprocess_latex(text: str) -> str:
    """
    Cleans and formats LaTeX strings before inserting them into MS Word.
    Handles specific edge cases like degree Celsius formatting and strips newlines.
    """
    text = re.sub(r'\^\s*\\circ\s*\\text\{C\}', r'^{\\circ\\text{C}}', text)
    text = text.replace('\r', '').replace('\n', '').strip()
    return text


def process_equations(doc: Any, delimiter: str, math_type: int, math_type_label: str, word_app: Any) -> Tuple[int, int]:
    """
    Scans the document for LaTeX equations wrapped in the given delimiter,
    converts them to MS Word OMath objects, and builds them up.
    """
    logger.info(f"\nScanning for {delimiter}...{delimiter} ({math_type_label})...")
    
    success_count = 0
    error_count = 0
    delimiter_len = len(delimiter)
    
    rng = doc.Content
    rng.Find.ClearFormatting()
    rng.Find.Text = delimiter
    rng.Find.MatchWildcards = False 
    rng.Find.Forward = True
    rng.Find.Wrap = 0 
    
    while rng.Find.Execute():
        start_pos = rng.Start
        rng.Collapse(WD_COLLAPSE_END)
        
        if not rng.Find.Execute():
            break
            
        end_pos = rng.End
        eq_rng = doc.Range(start_pos, end_pos)
        
        if (end_pos - start_pos) > MAX_EQUATION_LENGTH:
            logger.warning(f"  [Warning] Skipped abnormally large block. Missing closing '{delimiter}'?")
            rng.SetRange(start_pos + delimiter_len, doc.Content.End)
            continue
            
        raw_text = eq_rng.Text
        
        if len(raw_text) >= delimiter_len * 2:
            clean_text = raw_text[delimiter_len:-delimiter_len]
        else:
            clean_text = ""
            
        clean_text = preprocess_latex(clean_text)
        
        eq_rng.Text = clean_text
        eq_rng.SetRange(start_pos, start_pos + len(clean_text))
        
        try:
            omath_range = doc.OMaths.Add(eq_rng)
            
            if omath_range.OMaths.Count > 0:
                omath = omath_range.OMaths.Item(1)
                omath.Type = math_type
                
                try:
                    # Standard API build-up
                    omath.BuildUp()
                except Exception:
                    # Workaround for stubborn equations
                    omath.Range.Select()
                    word_app.Selection.OMaths.BuildUp()
                    
                success_count += 1
                logger.debug(f"Converted: {raw_text[delimiter_len:-delimiter_len]}")
            else:
                error_count += 1
            
            next_start = omath_range.End
            
        except Exception as e:
            error_count += 1
            logger.error(f"  [Error] Failed to convert '{clean_text}' | Reason: {e}")
            next_start = eq_rng.End
            
        end_of_doc = doc.Content.End
        if next_start < end_of_doc:
            rng.SetRange(next_start, end_of_doc)
        else:
            break
            
    logger.info(f"  -> Converted {success_count} equations.")
    return success_count, error_count


def convert_latex_to_equations(input_path: Path, output_path: Path, show_word: bool = False) -> None:
    """
    Main controller function to launch MS Word, open the document,
    trigger the parsing logic, and save the result.
    """
    if not input_path.exists():
        logger.error(f"Error: Input file '{input_path}' does not exist.")
        sys.exit(1)

    logger.info("Initializing MS Word COM interface...")
    try:
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = show_word 
        word.DisplayAlerts = False 
    except Exception as e:
        logger.error(f"Failed to launch MS Word. Error: {e}")
        sys.exit(1)

    doc = None
    try:
        logger.info(f"Opening document: '{input_path}'...")
        doc = word.Documents.Open(str(input_path.resolve()))
        
        if show_word:
            word.Activate()
            time.sleep(1)

        display_success, display_errors = process_equations(doc, "$$", WD_MATH_DISPLAY, "Display / Centered", word)
        inline_success, inline_errors = process_equations(doc, "$", WD_MATH_INLINE, "Inline", word)

        logger.info("\nProcessing Complete!")
        logger.info(f"  [+] Display equations ($$...$$): {display_success} (Skipped: {display_errors})")
        logger.info(f"  [+] Inline equations ($...$):    {inline_success} (Skipped: {inline_errors})")
        
        logger.info(f"Saving output file to: '{output_path}'...")
        doc.SaveAs(str(output_path.resolve()))
        logger.info("Done.")

    except Exception as e:
        logger.critical(f"\n[CRITICAL ERROR] Execution failed: {e}")
    finally:
        if doc:
            try:
                doc.Close(SaveChanges=False)
            except Exception:
                pass
        try:
            word.Quit()
        except Exception:
            pass


def main() -> None:
    parser = argparse.ArgumentParser(
        description="CLI tool to batch convert LaTeX equations into native MS Word Equations.",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter
    )
    parser.add_argument("input", type=Path, help="Path to the input .docx file")
    parser.add_argument("output", type=Path, help="Path to save the output .docx file")
    
    # Group output verbosity arguments to be mutually exclusive
    output_group = parser.add_mutually_exclusive_group()
    output_group.add_argument("-v", "--verbose", action="store_true", help="Enable verbose output (shows every converted equation)")
    output_group.add_argument("-q", "--quiet", action="store_true", help="Suppress all console output and ensure MS Word runs hidden")
    
    parser.add_argument("--show-word", action="store_true", help="Make MS Word visible during processing (ignored if --quiet is used)")

    args = parser.parse_args()

    # Determine logging level based on arguments
    if args.quiet:
        log_level = logging.CRITICAL
    elif args.verbose:
        log_level = logging.DEBUG
    else:
        log_level = logging.INFO
        
    logging.basicConfig(level=log_level, format="%(message)s")

    # If quiet is passed, strictly enforce that Word remains invisible
    show_word_flag = False if args.quiet else args.show_word

    convert_latex_to_equations(args.input, args.output, show_word_flag)


if __name__ == "__main__":
    main()