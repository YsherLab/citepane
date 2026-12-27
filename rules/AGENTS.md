# CitePane Academic Side-Pane Reader Rule

When the user asks to read, preview, review, or quote from a local PDF paper, Markdown document, or Word/Excel/PowerPoint manuscript in the side pane using CitePane, call `open_citepane` (from the `citepane_citepane` MCP server) with `filePath`, `conversationId`, and `workspaceDir` (when applicable).

When the user attaches a CitePane quote context pill to their message, prioritize answering specifically with respect to the quoted excerpt, file path, and page/section location before expanding to broader context.
