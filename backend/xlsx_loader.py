"""Backward-compatible re-export."""
from backend.quotes_loader import Quote, load_quotes

__all__ = ["Quote", "load_quotes"]
