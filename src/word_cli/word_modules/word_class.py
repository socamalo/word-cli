#!/usr/bin/env python3
"""
Word automation class - wraps win32com Word operations.
"""

from typing import List, Optional

import win32com.client


class WordAutomation:
    """Manages Word application and document operations via win32com."""

    def __init__(self):
        self.word_app = None
        self.initialized = False

    def initialize(self) -> bool:
        """Initialize Word application."""
        try:
            self.word_app = win32com.client.Dispatch("Word.Application")
            self.word_app.Visible = True
            self.initialized = True
            return True
        except Exception as e:
            print(f"Error initializing Word: {str(e)}")
            return False

    def cleanup(self) -> None:
        """Clean up Word application."""
        if self.word_app:
            try:
                self.word_app.Quit()
            except Exception:
                pass
            self.word_app = None
            self.initialized = False

    def is_word_app_alive(self) -> bool:
        """Check if Word application is running."""
        if not self.word_app:
            return False
        try:
            _ = self.word_app.Version
            return True
        except Exception:
            return False

    def is_document_valid(self, doc) -> bool:
        """Check if a document is valid."""
        if not doc:
            return False
        try:
            _ = doc.Name
            return True
        except Exception:
            return False

    def get_open_documents(self) -> List:
        """Get all open documents."""
        if not self.is_word_app_alive():
            if not self.initialize():
                return []

        try:
            docs = []
            for i in range(1, self.word_app.Documents.Count + 1):
                doc = self.word_app.Documents.Item(i)
                if self.is_document_valid(doc):
                    docs.append(doc)
            return docs
        except Exception:
            return []

    def get_document_path(self, doc) -> Optional[str]:
        """Get the path of a document."""
        if not self.is_document_valid(doc):
            return None

        try:
            path = doc.FullName
            return path if path and path.strip() != "" else None
        except Exception:
            return None

    def get_document_by_path(self, path: str):
        """Get a document by its path. Opens the file if not already open."""
        if not self.is_word_app_alive():
            if not self.initialize():
                return None

        try:
            open_docs = self.get_open_documents()
            for doc in open_docs:
                doc_path = self.get_document_path(doc)
                if doc_path and doc_path.lower() == path.lower():
                    return doc

            try:
                return self.word_app.Documents.Open(path)
            except Exception:
                return None
        except Exception as e:
            print(f"Error getting document by path: {str(e)}")
            return None

    def get_document_by_id(self, doc_id: str):
        """Get a document by its ID (path or Untitled_{id})."""
        if not self.is_word_app_alive():
            if not self.initialize():
                return None

        try:
            open_docs = self.get_open_documents()
            for doc in open_docs:
                if self.get_document_id(doc) == doc_id:
                    return doc
            return None
        except Exception:
            return None

    def get_document_id(self, doc) -> str:
        """Get a unique ID for a document."""
        if not self.is_document_valid(doc):
            return ""

        try:
            path = self.get_document_path(doc)
            if path:
                return path
            return f"Untitled_{id(doc)}"
        except Exception:
            return ""
