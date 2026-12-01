# MCP
[Model Context Protocol](https://en.wikipedia.org/wiki/Model_Context_Protocol) allows external chat applications such as Claude Code to have access to the Trilium database.

## Built-in MCP

v0.103.0 comes with a built-in MCP server that is not active by default. To activate it, go to <a class="reference-link" href="../Basic%20Concepts%20and%20Features/UI%20Elements/Options.md">Options</a> → AI/LLM and toggle the _MCP server_ option.

Once the MCP is active, simply add the MCP server to your AI assistant. The URL to use is displayed in the _Endpoint_ _URL_ information underneath the MCP toggle.

Only the HTTP transport is supported, the `stdio` method is not supported. If that is a blocker, consider using a third-party alternative listed below.

The tools exposed to the MCP are the same tools that are supported by the internal chat (see the _Note access_ section). Notes with the `#excludeFromLlm` label are hidden from both, see <a class="reference-link" href="Privacy.md">Privacy</a>.

### Approving tool calls

Trilium does not ask for approval of the calls an external assistant makes; that is left to the assistant's own permission settings. To help it decide, each tool tells the assistant whether it only reads your notes, only adds to them (creating a note, cloning it or appending to it), or can overwrite or remove something (editing, renaming, moving or deleting). An assistant that supports these hints can then run reads on their own and ask before changes, the way _Ask before changes_ does in Trilium's chat.

### Spreadsheet metadata

Use `get_spreadsheet_info` with a spreadsheet note's `noteId` to list its sheets without returning the workbook's cell contents. The result includes the note ID, title, current `blobId`, and each sheet's ID, name, declared row and column counts, and hidden status. A `null` count means that dimension is absent from the stored workbook.

If the spreadsheet has no saved workbook yet, make a change in the spreadsheet editor before requesting its metadata.

Sheets appear in workbook order, including hidden sheets. This operation reads the note without modifying it. Notes excluded with `#excludeFromLlm` remain hidden, and locked protected notes cannot be read.

### Reading a range of cells

Use `get_spreadsheet_range` to read part of one sheet instead of the whole workbook. Pass the spreadsheet note's `noteId`, the sheet's ID or name, and a range in A1 notation, such as `B3` or `A2:B5`. A sheet name works only when no other sheet shares it; otherwise use the sheet ID from `get_spreadsheet_info`.

The result includes the sheet's ID and name, the normalized range, the note's current `blobId` and `cells`, which holds the range row by row. An empty cell is `null`. For any other cell, `v` is the stored value, `f` is the formula when the cell has one (`v` is then its last stored result, which a write through `set_spreadsheet_range` does not recalculate), `si` is the shared formula group when the cell uses a formula that is stored once for several cells (`v` is then also a stored formula result, even when the cell has no `f`), and `t` is the stored value type.

A read covers at most 10,000 cells, and whole columns or rows such as `A:A` or `2:2` are not supported. This operation reads the note without modifying it. Notes excluded with `#excludeFromLlm` remain hidden, and locked protected notes cannot be read.

### Writing a range of cells

Use `set_spreadsheet_range` to change the values in a rectangle of cells on one sheet. Pass the spreadsheet note's `noteId`, the sheet's ID or name, a range in A1 notation, and `values`, which holds the new cells row by row in the exact shape of the range. Each value is a number, a string, a boolean, or `null` to clear the cell.

The call also needs `expectedBlobId`: the `blobId` returned by `get_spreadsheet_range`, by `get_spreadsheet_info` or by the previous write. If the spreadsheet changed since then, the write is refused and the note stays as it was; read the range again and retry. A successful write returns the sheet's ID and name, the normalized range and the note's new `blobId`. Trilium saves a revision of the note before changing it, unless the note has the `#disableVersioning` label.

A written cell keeps its formatting and loses its previous value and formula. Cells outside the range, the other sheets and the workbook's styles are not changed. Nothing is written when:

*   `values` does not match the shape of the range;
*   a string starts with `=`, because formulas cannot be written;
*   the range covers more than 10,000 cells or lies outside the sheet's rows and columns;
*   a value would land in a cell hidden by a merged cell;
*   the write would overwrite the cell that holds a shared formula while other cells outside the range still use it.

The tool does not recalculate formulas. A formula keeps its last stored result, so after a write that changes a cell the formula depends on, it shows an outdated value, both in `get_spreadsheet_range` and in the spreadsheet editor, which does not recalculate formulas when it opens a note. The value is updated once a cell it depends on is edited in the spreadsheet editor. When the workbook contains formulas, the result of the write includes `formulasNotRecalculated`, the number of formula cells that might be affected.

Notes excluded with `#excludeFromLlm` remain hidden, and locked protected notes cannot be modified.

### Authentication

To protect your notes from unauthorized access, the MCP server requires authentication. Generally MCP servers need to support OAuth for authentication, but Trilium uses a simpler mechanism using Bearer tokens.

To configure authentication, first create an <a class="reference-link" href="../Advanced%20Usage/ETAPI%20(REST%20API).md">ETAPI (REST API)</a> token by going to <a class="reference-link" href="../Basic%20Concepts%20and%20Features/UI%20Elements/Options.md">Options</a> → _ETAPI_. Then follow the instructions in <a class="reference-link" href="../Basic%20Concepts%20and%20Features/UI%20Elements/Options.md">Options</a> → _AI / LLM_, by looking at the _How to connect an assistant_ section under MCP.

### Creating spreadsheet notes

External assistants can create spreadsheet notes using the `create_note` tool. Set the note type to `spreadsheet` and provide an empty string as content.

Trilium automatically initializes a blank workbook containing a worksheet named `Sheet1`. The spreadsheet can then be opened and edited using the spreadsheet editor.

Non-empty initial content is not supported when creating spreadsheet notes through this tool.

## Third-party alternatives

The following are alternatives to Trilium's built-in MCP feature. Since Trilium's AI implementation is still experimental, its tooling might not be as mature as external tools.

*   [perfectra1n/triliumnext-mcp](https://github.com/perfectra1n/triliumnext-mcp)
*   [tan-yong-sheng/triliumnext-mcp](https://github.com/tan-yong-sheng/triliumnext-mcp)
*   [eliassoares/trilium-fastmcp](https://github.com/eliassoares/trilium-fastmcp)

> [!IMPORTANT]
> These solutions are third-party and thus not endorsed or supported directly by the Trilium Notes team. Please address questions and issues on their corresponding repository instead.