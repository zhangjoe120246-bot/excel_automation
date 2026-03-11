class QuoteAutomationError(Exception):
    """Base exception for the application."""


class ValidationError(QuoteAutomationError):
    """Raised when input data does not satisfy the contract."""


class ExportError(QuoteAutomationError):
    """Raised when export generation fails."""
