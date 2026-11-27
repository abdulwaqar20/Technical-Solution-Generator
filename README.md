# RFP Technical Proposal Generator

Takes an RFP (PDF), reads it, extracts its requirements, and writes a technical proposal as a Word file.
Approved company text (SCS) is copied into the proposal word for word. The model writes only what the
approved text does not cover, and puts `[VENDOR TO CONFIRM: ...]` wherever a company fact is unknown.

## How it works

Each RFP is a **job**. A job runs six steps in order. Finished steps are skipped on the next run.

| # | Step | What it does |
|---|------|--------------|
| 1 | ingest | Reads the PDF into paragraphs and tables |
| 2 | chunk | Splits the text into sections |
| 3 | index | Builds the search index (BGE-M3 dense search + BM25, combined with RRF) |
| 4 | requirements | The model extracts the requirements (the slowest step) |
| 5 | generate | Places each requirement under a proposal heading and writes the text |
| 6 | assemble | Builds the Word file with approved text, generated text, contents page and checks |

The proposal has a fixed structure: 1 Understanding of Requirements (1.1-1.5), 2 Proposed Design Samples
(placeholder), 3 Project Management (3.1-3.6), 4 Software Development (4.1-4.15), 5 Security (5.1-5.5).

## Folder layout

```
rfp_sys/                      project root (run every command from here)
  main.py, cli.py             start the dashboard (uvicorn main:app) / command line
  .env                        your settings (never commit this)
  data/
    jobs/<job id>/            one folder per RFP: input, parsed, chunks, index, requirements,
                              proposal, output, validation, logs, manifest.json
    knowledge_base/           approved SCS Word files + kb_rules.yaml
    logo.png                  logo shown in the dashboard header
  resources/proposal_structure.json   headings, prompts, routing rules
  rfp_sys/                    the code (core, pipeline, proposal, api)
  tools/scan_project.py       read-only scan of the project
```

## One-time setup (Windows PowerShell)

```powershell
cd D:\SCS-Internship\rfp_automation\rfp_sys
python -m venv venv
.\venv\Scripts\Activate.ps1
pip install -r requirements.txt
pip install fastapi uvicorn pydantic python-multipart numpy pyyaml python-docx pymupdf rank_bm25 lxml
```

`requirements.txt` is short and does not list the web packages, so the second `pip install` line adds them.
The first run downloads the embedding model (BAAI/bge-m3), which takes a few minutes.
For the Word table-of-contents page numbers, LibreOffice (`soffice`) must be installed; without it the
numbers are filled in by Word when you open the file and answer Yes to "update fields".

## Settings (`.env`)

| Setting | Meaning |
|---------|---------|
| `LLM_BACKEND` | `vllm` for the Colab server (`ollama` is the default) |
| `OLLAMA_BASE_URL` | The model server address. For Colab, the trycloudflare URL (it changes every time the tunnel restarts) |
| `LLM_MODEL` | The model name the server serves, for example Qwen3-14B |
| `LLM_API_KEY` | Only if you started the server with a key |
| `LLM_WORKERS` | Parallel model calls. More than 1 works with vLLM only |
| `LLM_NUM_CTX`, `LLM_TIMEOUT_S`, `LLM_TEMPERATURE`, `LLM_THINK` | Model behaviour |
| `EMBED_MODEL`, `EMBED_DEVICE` | Embedding model and `cpu` or `cuda` |
| `QDRANT_URL` | Leave empty to keep the search index on disk inside each job |
| `SEM_MIN`, `SEM_GAP`, `SEM_TOP_N`, ... | Fallback placement of requirements that no keyword rule routes |

## Every time you work: steps

1. **Start the model.** Open the Colab notebook, start the vLLM server and the tunnel, and copy the new URL.
2. **Update `.env`.** Put the new URL in `OLLAMA_BASE_URL`. Check `LLM_BACKEND=vllm` and `LLM_MODEL`.
3. **Check the setup.**
   ```powershell
   .\venv\Scripts\Activate.ps1
   python cli.py check
   ```
   Fix anything it reports before going on.
4. **Check the approved text** (needed after changing any file in `data/knowledge_base/`):
   ```powershell
   python cli.py kb --preview
   ```
   It must end with `0 problems`. Open `data\knowledge_base\kb_preview.docx` to look at it.
5. **Start the dashboard.**
   ```powershell
   uvicorn main:app --reload --port 8000
   ```
   Open http://127.0.0.1:8000 and refresh with Ctrl+F5. Stop the server with Ctrl+C.
   `--reload` restarts the server by itself when a `.py` file changes, which is useful while you edit code.
   A restart stops a generation that is running, so do not save code files while a job is running.
   (`python main.py` also works and starts the same server without auto-restart.)
6. **Upload the RFP** (PDF) on the page and press **Generate**. The six steps run one after another. You can
   close the page and come back; open an old job with `?job=<job id>` or from the job list.
7. **Read the result.** Headings fill in as they are written. Anything in red is a value you must change.
8. **Download** the proposal and the review files when it finishes (see below).

## Redo one step or one heading

In the dashboard, with a job open:

- **Run one step again:** pick the step in the dropdown and press *Redo this step*. Only that step runs.
  Tick *Re-plan placements* when the wrong output came from requirements sitting under the wrong heading.
- **One heading:** press *Redo* next to the heading.
- *Continue this job* and *Retry* run whatever is unfinished; they do not redo finished steps.

After redoing **requirements**, run **Write the proposal** again, with *Re-plan placements* ticked.

Command line (replace `<job>` with the job id, for example `20261121-201039-cdns-rfp`):

```powershell
python cli.py jobs                                   # list jobs
python cli.py status <job>                           # step status
python cli.py run <job> requirements --force         # extract requirements again
python cli.py run <job> requirements --force --limit 12   # quick test on the first 12 chunks
python cli.py run <job> generate                     # write headings whose inputs changed
python cli.py run <job> generate --redo --section 4.1     # rewrite one heading
python cli.py run <job> generate --replan --redo     # new placement, rewrite everything
python cli.py run <job> assemble --force             # rebuild the Word file only
python cli.py run <job> generate --dry-run           # show the plan without calling the model
```

## What you get

Download links appear on the page when a job finishes. Files are in `data/jobs/<job id>/`.

| File | Use |
|------|-----|
| `output/proposal_draft.docx` | The proposal |
| `validation/vendor_confirm.csv` | Every `[VENDOR TO CONFIRM]` that SCS must fill in |
| `validation/validation_report.md` | Coverage and checks of the last assemble |
| `proposal/ledger.csv` | Which requirement was answered where |
| `requirements/requirements.csv` | All extracted requirements |

Before sending a proposal: fill every `[VENDOR TO CONFIRM]`, then read the review notes in the validation report
(for example `hosting_conflict`, `ungrounded_tech`).

## Changing the behaviour

- **Headings, prompts, routing rules:** `resources/proposal_structure.json`. Restart the server after changes to `proposal_structure.json` (`--reload` only watches `.py` files), and
  redo generate with `--replan` if routing changed (`mapping.json` is reused otherwise).
- **Approved text:** put Word files in `data/knowledge_base/`. A file named like `3.2_Name.docx` or
  `5.0_Name.docx` becomes that section, word for word. Other rules (conditions, held-back text, table rows)
  are in `kb_rules.yaml`. Then run `python cli.py kb --preview`.
- **Logo:** replace `data/logo.png`.

## Troubleshooting

| Problem | What to do |
|---------|------------|
| Model badge shows *offline*, or steps 4/5 fail | The Colab session or tunnel is down, or the URL in `.env` is old. Restart them, update `OLLAMA_BASE_URL`, restart the server (`uvicorn main:app --reload --port 8000`) |
| `requirements: 1 chunk(s) failed` | See `requirements/requirements_report.json`. Press Retry; finished chunks are kept. If one chunk keeps failing, send the report |
| `409 A run is already in progress` | Another step is running. Wait for it to finish |
| Port 8000 already in use | An old server is still running. Stop it with Ctrl+C, or close that window |
| Logo missing in the header | Check `data/logo.png` exists, then Ctrl+F5 |
| Page shows old layout | Ctrl+F5 |
| Word asks to update fields | Answer Yes: it fills in the table-of-contents page numbers |
| Job not listed | A job exists only if its `manifest.json` exists |

## Rules the system follows

- Approved SCS text is copied exactly. Its formatting, bullets, tables and images are kept.
- Facts not in the RFP are not invented. Unknown company facts become `[VENDOR TO CONFIRM: ...]`.
- Each requirement is placed under one heading and repeated text between headings is trimmed.
- Client RFPs and generated files stay in `data/jobs/` and are not committed to git (see `.gitignore`).
