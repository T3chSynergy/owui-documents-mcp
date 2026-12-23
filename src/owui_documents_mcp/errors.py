"""The one error type whose message is meant for the model."""


class DocumentError(Exception):
    """An expected problem. The message is shown to the model, so it says how to fix the call."""
