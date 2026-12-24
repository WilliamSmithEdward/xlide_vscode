# Power Query in XLIDE

XLIDE supports inspecting, editing, analyzing, and previewing Excel Power Query (M) queries stored inside `.xlsx`, `.xlsm`, `.xlsb`, and `.xlam` workbooks.

## Opening Power Queries

- Expand any Excel workbook in the **XLIDE Explorer** tree to browse its **Power Queries** node and nested query groups.
- Click a query to open its M code directly in the VS Code editor (`xlide-pq://`), or click the inline editor glyph on hover (or run **XLIDE: Open Power Query Editor**) to open the interactive **Power Query Editor**.

## Power Query Editor Features

- **Queries & Nested Groups:** Browse, search, create, duplicate, rename, move across nested subgroups, and delete queries or parameters.
- **Formula Bar & Applied Steps:** Click any Applied Step to inspect its formula and preview intermediate rows; add, reorder, or remove common transformation steps directly from the ribbon.
- **Live Excel Preview (Windows):** Click **Query Excel** to evaluate the query (including unsaved draft M edits) against a temporary shadow copy in Excel COM without locking the live workbook. Offline literal `#table(...)` queries preview without Excel.
- **M Code & Static Analysis:** Full Power Query M syntax highlighting, completion, signature help, hover docs, and static diagnostics covering the Excel Power Query M standard library.
- **AI Agent Integration:** AI agents can list, read, write, rename, delete, and preview Power Queries through XLIDE's registered Language Model / MCP tools, with tree review highlights for keeping or reverting agent edits.
