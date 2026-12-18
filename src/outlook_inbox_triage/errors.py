"""One error type for everything we refuse or cannot do.

The message is written for a person (and for Claude) to read, so it says what
went wrong and, where possible, what to do about it.
"""


class TriageError(Exception):
    """A problem the user can understand and act on."""
