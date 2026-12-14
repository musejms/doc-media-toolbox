# Doc & Media Toolbox — MCP Server

Turn structured data into finished files, straight from your AI agent.
One MCP server with four production tools for agents and creators who need
real deliverables — decks, spreadsheets, clips and images — not just text.

## Tools

### `outline_to_pptx`
Structured outline JSON → polished 16:9 PowerPoint deck.
Generates a cover, agenda, section slides with bullets (multi-level),
metric cards, data-table slides, speaker notes and a closing slide.

```json
{
  "outline": {
    "title": "Quarterly Business Review",
    "subtitle": "Q4 results and next-quarter plan",
    "sections": [
      {"title": "Highlights",
       "bullets": ["Revenue grew 18% QoQ", {"text": "Enterprise led growth", "level": 1}],
       "metrics": [{"label": "Revenue", "value": "$1.24M"},
                   {"label": "Churn", "value": "1.8%"}],
       "notes": "Open with the headline numbers."},
      {"title": "Regions",
       "table": {"headers": ["Region", "Revenue"],
                 "rows": [["North", 520000], ["South", 410000]]}}
    ]
  },
  "output_path": "/tmp/qbr.pptx"
}
```
Returns `{output_path, size_bytes, slides, title, sections, aspect_ratio}`.

### `table_to_excel`
JSON table → formatted `.xlsx`: styled header, banded rows, auto column
widths, frozen panes, filters, number formats, print setup.
Accepts `{headers, rows}`, a list of objects, or a list of rows.
Optional `sheet_name` and `title` row.

### `video_probe_and_trim`
Probe metadata (duration, resolution, codecs, bitrate) and trim a clip
between `start_seconds` and `end_seconds` with FFmpeg. Tries lossless
stream copy first and keeps it only when the cut lands accurately;
otherwise re-encodes (H.264/AAC, faststart). Returns source and output
metadata plus the method used.

### `image_resize_batch`
Batch resize / convert images (JPEG, PNG, WEBP, BMP) with EXIF orientation
handling and aspect-ratio preservation. Per-file errors are reported
without failing the batch — built for agent pipelines.

## Quick start

Requirements: Python 3.10+, `python-pptx`, `openpyxl`, `Pillow`,
FFmpeg + ffprobe on `PATH`.

```bash
pip install python-pptx openpyxl Pillow
python3 server.py   # MCP JSON-RPC 2.0 over stdio
```

MCP client config:

```json
{
  "mcpServers": {
    "doc-media-toolbox": {
      "command": "python3",
      "args": ["/path/to/mcp-product/server.py"]
    }
  }
}
```

Example session:

```bash
printf '%s\n%s\n' \
 '{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2024-11-05"}}' \
 '{"jsonrpc":"2.0","id":2,"method":"tools/list"}' | python3 server.py
```

## Pricing suggestion

| Plan | Price | Included |
|---|---|---|
| Pay-per-call | $0.02 / call | All 4 tools, no commitment |
| Creator | $9 / month | 1,000 calls, priority queue |
| Agent Pro | $29 / month | 10,000 calls, batch priority, email support |

Rationale: a finished deck or spreadsheet is worth far more than a text
completion; per-call pricing stays trivial next to the value of the file,
while subscriptions capture repeat agent workflows. Adjust after the first
month of usage data — track calls per tool and price the deck tool highest.

## Limitations

- File paths are local to the machine/container running the server; in
  hosted marketplaces, map them to the platform's storage or return URLs.
- PPTX uses one built-in theme (deep teal/gold); custom brand themes are a
  roadmap item. Bullets are capped at 10 per slide, metrics at 4, table
  rows at 8 per slide for readability.
- Lossless trim cuts on keyframes; when accuracy matters the tool
  re-encodes automatically and reports `method: "reencode"`.
- Very large videos are bounded by the host's FFmpeg timeout (600 s).
- No OCR, transcription, or AI generation inside the tools — they format
  and process what your agent provides, deterministically.

## Development

```bash
python3 -m unittest -v      # 7 tests, all tools + JSON-RPC layer
python3 generate_examples.py  # regenerate examples/
```
