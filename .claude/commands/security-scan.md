Perform a security review of ALL source files in `src/Umbraco.Community.Examine.OpenXml/`.

## Dependency Review
Run `dotnet list <project> package --vulnerable --include-transitive` for each package variant and
report any known CVEs:
- `src/Umbraco.Community.Examine.OpenXml.v17/Umbraco.Community.Examine.OpenXml.v17.csproj`
- `src/Umbraco.Community.Examine.OpenXml.v18/Umbraco.Community.Examine.OpenXml.v18.csproj`
- `src/Umbraco.Community.Examine.OpenXml.v19/Umbraco.Community.Examine.OpenXml.v19.csproj`

## Code Review

### Input Validation
- File paths from Umbraco media are used to open files — check for path traversal risks
- File extensions are parsed — check for injection via crafted extensions
- Shared string indices from Excel files are parsed — check for out-of-bounds access
- v19: `[Content_Types].xml` is parsed to detect the document type — check for XXE, DTD expansion and unbounded reads

### Resource Safety
- All `IDisposable` objects must be in `using` statements
- `OpenXmlReader`, `StreamReader`, and OpenXml document objects checked
- No unbounded memory allocation from malicious documents

### Exception Information Disclosure
- Error messages and log entries must not expose internal paths or stack traces to end users
- Exceptions from document parsing must be caught and logged, not propagated to HTTP responses

### Denial of Service
- Check for unbounded loops (e.g. `GetPagedDescendants` pagination)
- Check for excessive memory usage from large documents (very large spreadsheets, documents with millions of paragraphs)
- Shared string table is materialized to a List — check impact with very large tables
- v19: non-seekable streams are buffered into memory — check the 100 MB cap holds while copying

### OWASP Considerations
- No user input is rendered unescaped in the search view (XSS)
- Search query parameter is used in the Examine query (v17/18) or the Umbraco Search query (v19) — check for query injection
- No SQL or command injection vectors

Report findings with severity (Critical/High/Medium/Low), file path, line number, and recommended fix.
