# Security policy

## Supported versions

Security fixes go into the latest release of `excel-bridge`.

## Reporting a vulnerability

Use [GitHub private vulnerability reporting](https://github.com/KevinArce98/excel-bridge/security/advisories/new)
to send the report. Please do not open a public issue for a vulnerability.

Include the version, a minimal file or input that reproduces the problem, and what you observed.

## Writing user data

- **Strings cannot become formulas.** A plain string is always text, so `=HYPERLINK(...)` in a
  customer name is written as text. Only `{ formula }` writes a formula in a cell, so never pass it
  untrusted input. The `expression` of a conditional format and the `formula1` of a `custom`
  validation are formulas too.
- **Links are checked.** The writer accepts only `http:`, `https:` and `mailto:` URLs and locations
  inside the workbook, and throws for anything else.

## Reading files you did not make

`excel-bridge` parses `.xlsx` files in the process that calls it and holds the whole workbook in
memory. The reader has four limits, which `ExcelReader`, `parseExcel`, `ExcelBridge.read` and
`Workbook.fromBuffer` all accept:

| Option          | Counts                                                                 | Default   |
| --------------- | ---------------------------------------------------------------------- | --------- |
| `maxCells`      | Every cell the reader creates, including empty cells that pad short rows | 5,000,000 |
| `maxPartBytes`  | The declared size of any one part, or its stored size if uncompressed   | 256 MiB   |
| `maxTotalBytes` | The sum of the declared sizes of every part that is inflated           | 512 MiB   |
| `maxSheets`     | The sheets listed in the workbook                                      | 1,000     |

`maxPartBytes`, `maxTotalBytes` and `maxSheets` refuse a file before its sheets are inflated.
`maxCells` is checked while a sheet is parsed, after its XML is inflated. A limit that is hit throws
an `ExcelBridgeError` with the code `LIMIT_EXCEEDED`.

The limits are a floor, not a guarantee. A file under every default can still use a lot of memory:
reading a 205 MiB sheet peaked at 2.1 to 2.5 GB of resident memory, about 10 to 12 times the sheet
XML. So:

- cap the upload size before you parse, and set the limits to what your product needs;
- lower `maxSheets` for public uploads, because a file can list many sheets that point at one large
  part;
- parse untrusted uploads in a worker or a separate process that can be restarted;
- check hyperlink schemes before you render a link read from a file: `ExcelReader` returns hyperlink
  targets as stored, so a `javascript:` target comes back unchanged;
- escape text read from a file before you put it in HTML.

The XML reader rejects `DOCTYPE`, so a file cannot expand entities.

The ZIP and DEFLATE code is the library's own since 3.1, so a flaw in it is in scope here. The test
suite compares it with `node:zlib` on thousands of valid and damaged streams.

See [Security](https://excel-bridge.kevinarias.dev/security/) and
[Handle errors and limits](https://excel-bridge.kevinarias.dev/guide/errors/) in the docs.
