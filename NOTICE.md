# Credits

Some of the Outlook-handling ideas in `src/outlook_inbox_triage/outlook.py` were
adapted from **outlook-com-mcp** by Astral0 (MIT License,
https://github.com/Astral0/outlook-com-mcp). Specifically: looking up a mailbox
by name or email address, the date/text filter syntax Outlook accepts, and the
trick for turning Exchange-style sender addresses into normal email addresses.
It also uses the same approach of attaching to the already-running Outlook with
`GetActiveObject`, and the same DASL property names for search.

The design idea of running all Outlook calls on one dedicated thread was inspired
by **outlook-desktop-mcp** by Aanerud. No code was copied from that project
(it is AGPL-licensed). See https://github.com/Aanerud/outlook-desktop-mcp.

## License text of outlook-com-mcp

    MIT License

    Copyright (c) 2026 Astral0

    Permission is hereby granted, free of charge, to any person obtaining a copy
    of this software and associated documentation files (the "Software"), to deal
    in the Software without restriction, including without limitation the rights
    to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
    copies of the Software, and to permit persons to whom the Software is
    furnished to do so, subject to the following conditions:

    The above copyright notice and this permission notice shall be included in all
    copies or substantial portions of the Software.

    THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
    IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
    FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
    AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
    LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
    OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
    SOFTWARE.
