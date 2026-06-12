# Pinterest Image Metadata Generator

A Rust CLI that uses OpenAI's vision models to auto-generate Pinterest-ready
titles, descriptions, and alt text for a folder of images, and optionally
attaches a Pinterest board ID for bulk-pin workflows.

## What it does

- Takes a folder of images and, for every image, sends it to OpenAI (vision
  model) to generate:
  - a **title**
  - a **description**
  - **alt text**
- Processes images concurrently (configurable concurrency, default 100) using
  a buffered stream.
- Results are sorted in natural filename order (so `image2` comes before
  `image10`).
- If a Pinterest board name is supplied, looks up that board's ID via the
  Pinterest API (handles pagination) and includes it as a column in the
  output.
- Writes everything to `image_metadata.xlsx` with columns: `file_name`,
  `title` (title-cased), `description`, `alt_text`, and `board_id` (if
  resolved).

## Setup

Create a `.env` file in the project root:

```env
OPENAI_API_KEY=...

# Optional
OPENAI_CONCURRENCY=100          # concurrent OpenAI requests (default 100)
PINTEREST_ACCESS_TOKEN=...      # required only if you pass a board name
KEYWORDS_FILE=keywords.txt      # optional extra context fed into the prompt
```

`.env` is git-ignored.

## Usage

```bash
# Generate metadata only
cargo run --release -- ./images

# Generate metadata and look up a Pinterest board ID by name
cargo run --release -- ./images "My Board Name"
```

Output is written to `image_metadata.xlsx` in the working directory.

## Tech stack

Rust, Tokio, `reqwest`, `rust_xlsxwriter`, `mime_guess`, `natord`,
`titlecase`, `csv`.
