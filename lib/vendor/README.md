# lib/vendor

Third-party code shipped unmodified. Never edit; replace the whole folder to update.

| Package | Version | Licence | Used by |
|---|---|---|---|
| pypdf | 6.17.0 (PyPI wheel `py3-none-any`) | BSD-3-Clause (`pypdf/LICENSE`) | `Services/pdf_post.py` (BatchOut PDF check, merge, size) |

Not on `sys.path` by default: `Services/pdf_post.py` adds this folder itself. CPython 3.9+ only.
