# Security policy

docdiff parses untrusted files. If you find a file that makes it hang, use excessive memory,
crash with a traceback, or output something unsafe (for example unescaped HTML in Markdown/HTML
reports), please report it privately via GitHub's "Report a vulnerability" button on the
Security tab instead of opening a public issue.

Built-in protections: DTD/entity declarations are refused, zip part count / size / total size /
compression ratio are capped and enforced while reading, no macros or external links are ever
executed or fetched, and reports escape all document content.
