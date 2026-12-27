---
name: citepane
description: Open PDF papers, Markdown notes, Word manuscripts (with OMML equations), Excel tables, and PowerPoint decks in the CitePane side pane so the user can read side-by-side and quote exact passages directly into the chat input box.
---

# CitePane

Use `open_citepane` (from the `citepane_citepane` MCP server) whenever the user wants to read, review, or ask targeted questions about local academic papers (`.pdf`), manuscripts (`.docx`/`.doc`), notes (`.md`/`.txt`), tables (`.xlsx`/`.csv`), or slides (`.pptx`/`.ppt`) in the side pane.

## Usage

1. Pass `filePath` as the absolute path to the primary document to open in the side pane.
2. Include `conversationId` (your active conversation ID) and `workspaceDir` (if working inside a project workspace) so CitePane scopes its document list and folder browser automatically.
3. Pass `relatedFiles` if multiple companion documents (e.g., paper PDF + draft Word manuscript + notes Markdown) are relevant for quick tab switching.
4. Use `read_document_text` when you need to extract plain text from Word, Excel, PowerPoint, or Markdown files without relying solely on visual rendering.
