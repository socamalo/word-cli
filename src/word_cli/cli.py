#!/usr/bin/env python3
"""
Word CLI for LLM - read and update Word document content via win32com on Windows.
"""

import argparse
import io
import json
import logging
import os
import sys
from typing import Any, Dict, Optional

from word_cli.word_modules.word_class import WordAutomation

logger = logging.getLogger(__name__)

# Global instance
word_automation = WordAutomation()


def _setup_logging(verbose: bool = False) -> None:
    """Configure logging. Logs go to stderr so stdout stays clean for JSON."""
    level = logging.DEBUG if verbose else logging.WARNING
    logging.basicConfig(
        level=level,
        format="%(levelname)s: %(message)s",
        stream=sys.stderr,
    )


def _error_json(message: str) -> None:
    """Write error as JSON to stderr."""
    print(json.dumps({"error": message}, ensure_ascii=False), file=sys.stderr)


def _write_stdout(text: str) -> None:
    """Write text to stdout as UTF-8, avoiding Windows GBK encode errors."""
    data = (text + "\n" if not text.endswith("\n") else text).encode("utf-8", errors="replace")
    sys.stdout.buffer.write(data)


def _resolve_document(file_path: Optional[str], document_id: Optional[str]):
    """Resolve document by --file or --document-id. Returns (doc, doc_id, error_msg)."""
    if document_id:
        doc = word_automation.get_document_by_id(document_id)
        if not doc:
            return None, None, f"Document with ID '{document_id}' not found"
        return doc, document_id, None
    if file_path:
        abs_path = os.path.abspath(file_path)
        if not os.path.exists(abs_path):
            return None, None, f"File not found: {abs_path}"
        doc = word_automation.get_document_by_path(abs_path)
        if not doc:
            return None, None, f"Failed to open document at path: {abs_path}"
        doc_id = word_automation.get_document_id(doc)
        return doc, doc_id, None
    return None, None, "Specify --file PATH or --document-id ID"


def _ensure_word_alive() -> Optional[str]:
    """Ensure Word is running. Returns error message or None."""
    if not word_automation.is_word_app_alive():
        if not word_automation.initialize():
            return "Word application is not running and could not be started"
    return None


def _output_result(result: Dict[str, Any], args: argparse.Namespace) -> None:
    """Write result JSON to stdout or file."""
    output = json.dumps(result, ensure_ascii=False, indent=2)
    if getattr(args, "output", None):
        with open(args.output, "w", encoding="utf-8") as f:
            f.write(output)
    else:
        _write_stdout(output)


def cmd_list_documents(args: argparse.Namespace) -> int:
    """List all open Word documents."""
    err = _ensure_word_alive()
    if err:
        _error_json(err)
        return 1

    docs = word_automation.get_open_documents()
    result = []
    for doc in docs:
        doc_id = word_automation.get_document_id(doc)
        doc_path = word_automation.get_document_path(doc)
        if doc_id:
            result.append({"id": doc_id, "name": doc.Name, "path": doc_path})

    _output_result(result, args)
    return 0


def cmd_open_document(args: argparse.Namespace) -> int:
    """Open a Word document by path."""
    path = os.path.abspath(args.path)
    if not os.path.exists(path):
        _error_json(f"File not found: {path}")
        return 1

    doc = word_automation.get_document_by_path(path)
    if not doc:
        _error_json(f"Failed to open document at path: {path}")
        return 1

    doc_id = word_automation.get_document_id(doc)
    result = {
        "status": "success",
        "document_id": doc_id,
        "name": doc.Name,
        "path": path,
    }
    _output_result(result, args)
    return 0


def cmd_get_content(args: argparse.Namespace) -> int:
    """Get document content and paragraphs."""
    doc, doc_id, err = _resolve_document(getattr(args, "file", None), getattr(args, "document_id", None))
    if err:
        _error_json(err)
        return 1

    try:
        content = doc.Content.Text
        paragraphs = []
        for i in range(1, doc.Paragraphs.Count + 1):
            para = doc.Paragraphs.Item(i)
            if para.Range.Text.strip():
                paragraphs.append({"index": i, "text": para.Range.Text})

        result = {
            "status": "success",
            "document_id": doc_id,
            "name": doc.Name,
            "full_content": content,
            "paragraphs": paragraphs,
            "paragraph_count": len(paragraphs),
        }
        _output_result(result, args)
        return 0
    except Exception as e:
        _error_json(f"Error getting document content: {str(e)}")
        return 1


def cmd_update_paragraph(args: argparse.Namespace) -> int:
    """Update a specific paragraph by index."""
    doc, doc_id, err = _resolve_document(getattr(args, "file", None), getattr(args, "document_id", None))
    if err:
        _error_json(err)
        return 1

    idx = args.paragraph_index
    try:
        if idx < 1 or idx > doc.Paragraphs.Count:
            _error_json(f"Paragraph index {idx} out of range")
            return 1

        paragraph = doc.Paragraphs.Item(idx)
        paragraph.Range.Text = args.text

        result = {
            "status": "success",
            "message": f"Paragraph {idx} updated successfully",
            "document_id": doc_id,
            "paragraph_index": idx,
        }
        _output_result(result, args)
        return 0
    except Exception as e:
        _error_json(f"Error updating paragraph: {str(e)}")
        return 1


def cmd_save_document(args: argparse.Namespace) -> int:
    """Save document, optionally to a new path."""
    doc, doc_id, err = _resolve_document(None, getattr(args, "document_id", None))
    if err:
        _error_json(err)
        return 1

    try:
        path = getattr(args, "path", None)
        if path:
            doc.SaveAs(path)
            save_path = path
        else:
            doc.Save()
            save_path = word_automation.get_document_path(doc)

        result = {
            "status": "success",
            "message": f"Document saved successfully to {save_path}",
            "document_id": doc_id,
            "path": save_path,
        }
        _output_result(result, args)
        return 0
    except Exception as e:
        _error_json(f"Error saving document: {str(e)}")
        return 1


def cmd_close_document(args: argparse.Namespace) -> int:
    """Close document, optionally without saving."""
    doc, doc_id, err = _resolve_document(None, getattr(args, "document_id", None))
    if err:
        _error_json(err)
        return 1

    try:
        doc_name = doc.Name
        doc.Close(SaveChanges=not args.no_save)
        result = {
            "status": "success",
            "message": f"Document '{doc_name}' closed successfully",
            "save_applied": not args.no_save,
        }
        _output_result(result, args)
        return 0
    except Exception as e:
        _error_json(f"Error closing document: {str(e)}")
        return 1


def cmd_get_selected_text(args: argparse.Namespace) -> int:
    """Get currently selected text in a Word document."""
    err = _ensure_word_alive()
    if err:
        _error_json(err)
        return 1

    document_id = getattr(args, "document_id", None)
    if document_id:
        doc = word_automation.get_document_by_id(document_id)
        if not doc:
            _error_json(f"Document with ID '{document_id}' not found")
            return 1
        doc.Activate()

    try:
        selection = word_automation.word_app.Selection
        selected_text = selection.Text
        try:
            paragraph_index = selection.Paragraphs[1].Range.Paragraphs.First.Index
        except Exception:
            paragraph_index = None

        result = {
            "status": "success",
            "selected_text": selected_text,
            "length": len(selected_text),
            "paragraph_index": paragraph_index,
            "has_selection": len(selected_text) > 0,
        }
        _output_result(result, args)
        return 0
    except Exception as e:
        _error_json(f"Error getting selected text: {str(e)}")
        return 1


def cmd_update_selected_text(args: argparse.Namespace) -> int:
    """Replace selected text with new text."""
    err = _ensure_word_alive()
    if err:
        _error_json(err)
        return 1

    document_id = getattr(args, "document_id", None)
    if document_id:
        doc = word_automation.get_document_by_id(document_id)
        if not doc:
            _error_json(f"Document with ID '{document_id}' not found")
            return 1
        doc.Activate()

    try:
        selection = word_automation.word_app.Selection
        original_text = selection.Text
        selection.Text = args.text

        result = {
            "status": "success",
            "message": "Selected text updated successfully",
            "original_text": original_text,
            "new_text": args.text,
            "length_diff": len(args.text) - len(original_text),
        }
        _output_result(result, args)
        return 0
    except Exception as e:
        _error_json(f"Error updating selected text: {str(e)}")
        return 1


def cmd_insert_after_text(args: argparse.Namespace) -> int:
    """Insert text after a specific search string."""
    err = _ensure_word_alive()
    if err:
        _error_json(err)
        return 1

    document_id = getattr(args, "document_id", None)
    if document_id:
        doc = word_automation.get_document_by_id(document_id)
        if not doc:
            _error_json(f"Document with ID '{document_id}' not found")
            return 1
    else:
        try:
            doc = word_automation.word_app.ActiveDocument
            if not word_automation.is_document_valid(doc):
                _error_json("No active document found")
                return 1
        except Exception:
            _error_json("No active document found")
            return 1

    search_text = args.search_text
    text_to_insert = args.text_to_insert
    create_new_paragraph = not getattr(args, "no_new_paragraph", False)

    try:
        rng = doc.Content
        found = rng.Find.Execute(FindText=search_text)
        if not found:
            _error_json(f"Text '{search_text}' not found in the document")
            return 1

        rng.Collapse(0)
        if create_new_paragraph:
            rng.InsertParagraphAfter()
            rng.Collapse(0)
        rng.Text = text_to_insert

        result = {
            "status": "success",
            "message": f"Text inserted successfully after '{search_text}'",
            "document_id": word_automation.get_document_id(doc),
            "inserted_text": text_to_insert,
            "search_text": search_text,
        }
        _output_result(result, args)
        return 0
    except Exception as e:
        _error_json(f"Error inserting text: {str(e)}")
        return 1


def _ensure_utf8_io() -> None:
    """Ensure stdout/stderr use UTF-8 on Windows to avoid GBK encode errors."""
    if sys.platform != "win32":
        return
    for name, stream in [("stdout", sys.stdout), ("stderr", sys.stderr)]:
        if hasattr(stream, "buffer"):
            setattr(sys, name, io.TextIOWrapper(stream.buffer, encoding="utf-8", errors="replace"))


def main() -> int:
    """Main entry point."""
    _ensure_utf8_io()
    parser = argparse.ArgumentParser(
        prog="word",
        description=(
            "Word CLI for LLM. Read and update Word document content via win32com on Windows. "
            "Outputs JSON by default for easy parsing. "
            "Commands: list-documents, open-document, get-content, update-paragraph, "
            "save-document, close-document, get-selected-text, update-selected-text, insert-after-text."
        ),
        epilog="Use 'word <command> --help' for detailed help on each command.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument(
        "-v", "--verbose",
        action="store_true",
        help="Enable verbose logging to stderr",
    )
    subparsers = parser.add_subparsers(dest="command", metavar="command")

    # list-documents
    p_list = subparsers.add_parser("list-documents", help="List all open Word documents")
    p_list.add_argument("-o", "--output", metavar="FILE", help="Write JSON to file instead of stdout")
    p_list.set_defaults(func=cmd_list_documents)

    # open-document
    p_open = subparsers.add_parser("open-document", help="Open a Word document by path")
    p_open.add_argument("path", metavar="PATH", help="Full path to the Word document")
    p_open.add_argument("-o", "--output", metavar="FILE", help="Write JSON to file instead of stdout")
    p_open.set_defaults(func=cmd_open_document)

    # get-content
    p_get = subparsers.add_parser("get-content", help="Get document content and paragraphs")
    p_get.add_argument("--file", metavar="PATH", help="Path to Word document")
    p_get.add_argument("--document-id", metavar="ID", help="Document ID (from list-documents or open-document)")
    p_get.add_argument("-o", "--output", metavar="FILE", help="Write JSON to file instead of stdout")
    p_get.set_defaults(func=cmd_get_content)

    # update-paragraph
    p_update = subparsers.add_parser("update-paragraph", help="Update a specific paragraph by index")
    p_update.add_argument("--file", metavar="PATH", help="Path to Word document")
    p_update.add_argument("--document-id", metavar="ID", help="Document ID")
    p_update.add_argument("--paragraph-index", type=int, required=True, metavar="N", help="Paragraph index (1-based)")
    p_update.add_argument("--text", required=True, metavar="TEXT", help="New text for the paragraph")
    p_update.add_argument("-o", "--output", metavar="FILE", help="Write JSON to file instead of stdout")
    p_update.set_defaults(func=cmd_update_paragraph)

    # save-document
    p_save = subparsers.add_parser("save-document", help="Save document")
    p_save.add_argument("--document-id", required=True, metavar="ID", help="Document ID")
    p_save.add_argument("--path", metavar="PATH", help="Path to save to (optional, saves to current path if omitted)")
    p_save.add_argument("-o", "--output", metavar="FILE", help="Write JSON to file instead of stdout")
    p_save.set_defaults(func=cmd_save_document)

    # close-document
    p_close = subparsers.add_parser("close-document", help="Close document")
    p_close.add_argument("--document-id", required=True, metavar="ID", help="Document ID")
    p_close.add_argument("--no-save", action="store_true", help="Close without saving")
    p_close.add_argument("-o", "--output", metavar="FILE", help="Write JSON to file instead of stdout")
    p_close.set_defaults(func=cmd_close_document)

    # get-selected-text
    p_sel = subparsers.add_parser("get-selected-text", help="Get currently selected text")
    p_sel.add_argument("--document-id", metavar="ID", help="Document ID (optional, uses active document)")
    p_sel.add_argument("-o", "--output", metavar="FILE", help="Write JSON to file instead of stdout")
    p_sel.set_defaults(func=cmd_get_selected_text)

    # update-selected-text
    p_upd_sel = subparsers.add_parser("update-selected-text", help="Replace selected text with new text")
    p_upd_sel.add_argument("--text", required=True, metavar="TEXT", help="New text to replace selection")
    p_upd_sel.add_argument("--document-id", metavar="ID", help="Document ID (optional, uses active document)")
    p_upd_sel.add_argument("-o", "--output", metavar="FILE", help="Write JSON to file instead of stdout")
    p_upd_sel.set_defaults(func=cmd_update_selected_text)

    # insert-after-text
    p_insert = subparsers.add_parser("insert-after-text", help="Insert text after a specific search string")
    p_insert.add_argument("--search-text", required=True, metavar="TEXT", help="Text to search for")
    p_insert.add_argument("--text-to-insert", required=True, metavar="TEXT", help="Text to insert after search text")
    p_insert.add_argument("--document-id", metavar="ID", help="Document ID (optional, uses active document)")
    p_insert.add_argument("--no-new-paragraph", action="store_true", help="Insert inline without new paragraph")
    p_insert.add_argument("-o", "--output", metavar="FILE", help="Write JSON to file instead of stdout")
    p_insert.set_defaults(func=cmd_insert_after_text)

    args = parser.parse_args()

    if not args.command:
        parser.print_help()
        return 0

    _setup_logging(args.verbose)
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
