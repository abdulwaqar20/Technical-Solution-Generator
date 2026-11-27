"""Phase 6b - Dynamic Technical Solution Requirements Extractor (Qwen3-14B via vLLM).

Reads chunks/chunks.jsonl (Phase 3) and writes, in <job>/summary/:
    raw/gNNNN.json         per-group LLM picks (resume: a finished group is skipped)
    keypoints.json         all unique technical requirements with pages, section and chunk
    keypoints.md           the same, grouped by technical category, for solution architects
    keypoints_report.json  counts, filtered chunks/picks and why, failures, timing

Key design:
  - No fixed pick quota per group and no hard top-N cutoff: the LLM extracts every real
    technical/functional/architectural requirement present in each group (from 0 to N).
  - Pre-LLM filters strip ITB, BDS, GCC, SCC, financial schedules, and bidder qualification forms.
  - Code deduplicates overlapping facts across Annexes and drops residual noise.
"""
from __future__ import annotations

import hashlib
import json
import re
import threading
import time
from collections import Counter
from concurrent.futures import ThreadPoolExecutor

from rfp_sys.core import llm
from rfp_sys.config import SETTINGS

from .chunk import SENT_SPLIT_RE
from .extract import CATEGORIES, TEMPLATE_RE, _compact, _tokens

VERSION = "v4-dynamic-tech"
GROUP_TOKENS = 2200
MAX_WORDS = 65  # preserve full technical requirement clauses without premature truncation
DEFAULT_FOCUS = (
    "functional module features, AI/ML/NLP/Computer Vision capabilities, system architecture, "
    "APIs and external integrations, security/RBAC/audit trails, data governance/sovereignty, "
    "hosting/disaster recovery (RTO/RPO), data migration, training, and technical SLAs/uptime"
)

TECH_CATEGORIES = [
    c for c in CATEGORIES
    if c in {
        "functional", "technical", "security", "integration",
        "performance_sla", "support_maintenance", "data_migration", "training"
    }
] or list(CATEGORIES)

# 1. Section-level waste filter: skips ITB, BDS, GCC, SCC, Legal Forms, Financial Schedules
NON_TECH_SECTION_RE = re.compile(
    r"\b(?:"
    r"procurement\s+notice|invitation\s+(?:to|for)\s+bids?|instructions?\s+to\s+bidders?|\bitb\b|"
    r"bids?\s+data\s+sheet|\bbds\b|eligibility\s+criteria|eligible\s+countries|"
    r"price\s+schedule|format\s+of\s+financial\s+proposal|financial\s+proposal|"
    r"general\s+conditions\s+of\s+contract|\bgcc\b|special\s+conditions\s+of\s+contract|\bscc\b|"
    r"bid\s+secur(?:ity|ing)|contract\s+form|integrity\s+pact|performance\s+(?:bank\s+)?guarantee|"
    r"general\s+terms\s+and\s+conditions|procurement\s+forms|past\s+experience|"
    r"litigation\s+history|current\s+contract|financial\s+situation|financial\s+capacity|"
    r"average\s+annual\s+turnover|fraudulent\s+&\s+corrupt|deviation|arbitration|blacklisting"
    r")\b",
    re.I,
)

TECH_OVERRIDE_RE = re.compile(
    r"\b(?:annex[- ]?[1-6]|scope\s+of\s+work|specifications?|required\s+services)\b",
    re.I,
)

# 2. Sentence-level waste filter: strips EPADS footers, bidder HR/financial rules, legal boilerplate
PLACEHOLDER_RE = re.compile(r"\[\s*(?:number|insert|indicate|name|date|amount|year)[^\]]*\]|\[\s*\]", re.I)
NOISE_SENTENCE_RE = re.compile(
    r"(?:"
    r"e-pak\s+acquisition\s+and\s+disposal\s+system|epads\s+v?2\.0|page\s+\d+\s+of\s+\d+|"
    r"public\s+procurement\s+rules|ppra|stamp\s+paper|active\s+taxpayer|\batl\b|"
    r"secp|fbr|ntn|gstn|sst|withholding\s+tax|earnest\s+money|bid\s+security|"
    r"performance\s+(?:bank\s+)?guarantee|bid\s+validity|tender\s+fee|blacklisted|"
    r"litigation\s+history|arbitration\s+act|joint\s+venture|consortium|"
    r"annual\s+turnover|bank\s+statement|audited\s+financial|letter\s+of\s+(?:acceptance|intent)|"
    r"for\s+detailed\s+(?:technical\s+)?(?:specification|scope\s+of\s+work)\s+(?:please\s+)?refer\s+to|"
    r"employing\s+a\s+minimum\s+of|full-time\s+staff\s+members|client\s+references|"
    r"satisfaction\s+ratings|liquidated\s+damages|number\s+of\s+gc\s+clause|financial\s+documents|"
    r"change\s+request\s+rates|qualitative\)\s*\(doc\s+required\)"
    r")",
    re.I,
)

# No maxItems cap: the LLM decides naturally how many requirements belong to each group
SCHEMA = {
    "type": "object",
    "properties": {
        "picks": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "id": {"type": "integer"},
                    "category": {"type": "string", "enum": TECH_CATEGORIES},
                },
                "required": ["id", "category"],
            },
        }
    },
    "required": ["picks"],
}
OVERVIEW_SCHEMA = {
    "type": "object",
    "properties": {"overview": {"type": "string"}},
    "required": ["overview"],
}

SYSTEM = (
    "You are a Principal Solutions Architect analyzing an RFP to extract ALL concrete technical, "
    "functional, AI/ML, integration, security, infrastructure, and SLA requirements needed to "
    "design and build the software solution. You never invent requirements, never pad lists with "
    "filler, and strictly exclude commercial, legal, bidding, and vendor-qualification rules. "
    "Respond with JSON only."
)

PROMPT = """Below are numbered sentences from consecutive excerpts of an RFP document. Lines \
starting with ## show the chunk ID, section path, and page numbers.

Extract EVERY sentence that defines a concrete requirement for the technical solution being built, \
specifically covering: {focus}.

SELECTION RULES:
1. Extract ALL valid requirements present in this excerpt—do not stop at an arbitrary number, and \
do not pad the output if only a few (or zero) sentences qualify.
2. Include specific capabilities, modules, AI/ML/NLP/Vision features, integrations, protocols, \
data formats, security/access controls, hosting/DR/RTO/RPO specs, migration, training, and SLAs.
3. Exclude section headings, table headers, blank form fields, cross-references ("refer to Annex 1"), \
marketing fluff, and any vendor-qualification, staffing, financial, or legal/contract clauses.
4. Assign each selected sentence the single best-fitting category from: {categories}.

Return {{"picks": [{{"id": <sentence number>, "category": "<category>"}}, ...]}}. \
If no technical solution requirements appear in this excerpt, return {{"picks": []}}.

Sentences:
{text}"""

# ------------------------------------------------------------ ranking & deduplication
TECH_KEYWORD_RE = re.compile(
    r"\b(?:"
    r"ai|agentic|llm|nlp|nlu|ocr|speech[- ]to[- ]text|text[- ]to[- ]speech|multimodal|"
    r"computer\s+vision|facial\s+recognition|explainable\s+ai|xai|urdu|roman\s+urdu|"
    r"api|middleware|ldap|active\s+directory|rbac|mfa|audit\s+(?:log|trail)|"
    r"encryption|sovereignty|on[- ]premise|data\s+center|saas|microservices|scalable|"
    r"failover|failback|disaster\s+recovery|rto|rpo|backup|uptime|sla|24[x/]7|"
    r"migration|csv|json|sql|dashboard|workflow|biometric|1link|upi|ivr|sms|e-office"
    r")\b",
    re.I,
)
PCT_RE = re.compile(r"\d+(?:\.\d+)?\s*%|\bpercent\b", re.I)
DUR_RE = re.compile(
    r"\b(?:\d+|one|two|three|four|five|six|seven|eight|nine|ten|twelve|thirty|forty|sixty|ninety|"
    r"twenty[- ]eight|forty[- ]five)\b[\s()\d]*(?:calendar\s+|working\s+|consecutive\s+)?"
    r"(?:days?|weeks?|months?|years?|hours?|minutes?|seconds?)\b",
    re.I,
)
LIMIT_RE = re.compile(r"\b(?:minimum|maximum|at least|up to|not exceed|not less than|no more than|must|shall)\b", re.I)
POINTER_RE = re.compile(
    r"\b(?:specified|stated|defined|mentioned|provided|given|refer)\s+(?:in|under|to)\s+"
    r"(?:the\s+)?(?:bds|scc|bid\s+data\s+sheet|special\s+conditions|itb|annex|following\s+annexures)\b",
    re.I,
)
CAT_BONUS = {
    "functional": 2,
    "technical": 2,
    "security": 2,
    "integration": 2,
    "performance_sla": 2,
    "data_migration": 1,
    "support_maintenance": 1,
    "training": 1,
}


def specificity(text: str, category: str) -> int:
    """Score technical concreteness; used for ordering and filtering out residual fluff."""
    s = CAT_BONUS.get(category, 0)
    tech_hits = len(set(m.group(0).lower() for m in TECH_KEYWORD_RE.finditer(text)))
    s += min(4, tech_hits)
    s += 2 * bool(PCT_RE.search(text))
    s += 2 * bool(DUR_RE.search(text))
    s += 1 * bool(re.search(r"\d", text)) + 1 * bool(LIMIT_RE.search(text))
    s -= 4 * bool(POINTER_RE.search(text))
    s -= 5 * bool(NOISE_SENTENCE_RE.search(text))
    s -= 1 * (len(text) < 35)
    return s


def _numbers(text: str) -> set[str]:
    return {f"{float(x):g}" for x in re.findall(r"\d+(?:\.\d+)?", text.replace(",", ""))}


def same_fact(a: dict, b: dict) -> bool:
    ta, tb = _tokens(a["full_text"]), _tokens(b["full_text"])
    if not ta or not tb:
        return False
    shared = len(ta & tb)
    na, nb = _numbers(a["full_text"]), _numbers(b["full_text"])
    if na and nb and (na <= nb or nb <= na):
        return shared >= 3 and shared / min(len(ta), len(tb)) >= 0.55
    return not na and not nb and shared / min(len(ta), len(tb)) >= 0.65


def deduplicate_and_order(cands: list[dict], max_items: int | None = None) -> list[dict]:
    """Keep all valid unique requirements ordered by section/page flow (and optionally cap if requested)."""
    valid = [c for c in cands if c["score"] > 0]
    unique: list[dict] = []
    # Deduplicate preferring higher-scored version first, merging page citations
    for c in sorted(valid, key=lambda c: (-c["score"], c["pages"][0])):
        dup = next((u for u in unique if same_fact(u, c)), None)
        if dup:
            dup["pages"] = sorted(set(dup["pages"]) | set(c["pages"]))
        else:
            unique.append(c)
    if max_items is not None and max_items > 0:
        unique = unique[:max_items]
    # Order by document appearance (page, then score) so technical specs read coherently
    return sorted(unique, key=lambda c: (c["pages"][0], -c["score"]))


# ------------------------------------------------------------------ helpers
def _load_jsonl(path) -> list[dict]:
    return [json.loads(l) for l in path.read_text(encoding="utf-8").splitlines() if l.strip()]


def is_technical_chunk(c: dict) -> bool:
    """Drop ITB, BDS, GCC, SCC, Financial Schedules, and Legal Forms before hitting the LLM."""
    if c.get("est_tokens", 0) < 8:
        return False
    if len(TEMPLATE_RE.findall(c.get("text", ""))) >= 2:
        return False
    sec = " > ".join(c.get("section_path") or [])
    if NON_TECH_SECTION_RE.search(sec) and not TECH_OVERRIDE_RE.search(sec):
        # Allow Evaluation Criteria chunks ONLY when they contain technical POC/MVP demo specs
        if "evaluation criteria" in sec.lower() and re.search(
            r"\b(?:POC|MVP|Natural Language|Multimodal|Computer Vision)\b", c.get("text", ""), re.I
        ):
            return True
        return False
    return True


def pick_chunks(chunks: list[dict]) -> list[dict]:
    return [c for c in chunks if is_technical_chunk(c)]


def make_groups(chunks: list[dict]) -> list[list[dict]]:
    groups, cur, t = [], [], 0
    for c in chunks:
        if cur and t + c["est_tokens"] > GROUP_TOKENS:
            groups.append(cur)
            cur, t = [], 0
        cur.append(c)
        t += c["est_tokens"]
    if cur:
        groups.append(cur)
    return groups


HEADING_ONLY_RE = re.compile(r"^(?:lot\s+title\s*:|annex[- ]?\d+\b)", re.I)


def split_units(group: list[dict]) -> list[dict]:
    """Sentences and table rows of a group, in order, with EPADS/legal noise stripped."""
    units = []
    for c in group:
        for line in c["text"].split("\n"):
            line = line.strip()
            if not line or re.fullmatch(r"\|[-| ]+\|", line):
                continue
            if line.startswith("|"):
                parts = [" - ".join(x.strip() for x in line.strip("|").split("|") if x.strip())]
            else:
                parts = [s.strip() for s in SENT_SPLIT_RE.split(re.sub(r"^[-•●▪]\s*", "", line))]
            for s in parts:
                if (
                    len(s) >= 18
                    and not s.endswith(":")
                    and not HEADING_ONLY_RE.search(s)
                    and not PLACEHOLDER_RE.search(s)
                    and not NOISE_SENTENCE_RE.search(s)
                ):
                    units.append({"text": s, "chunk": c})
    return units


def render(units: list[dict]) -> str:
    out, cur = [], None
    for n, u in enumerate(units, start=1):
        c = u["chunk"]
        if c["chunk_id"] != cur:
            cur = c["chunk_id"]
            pg = c["page_start"] if c["page_start"] == c["page_end"] else f"{c['page_start']}-{c['page_end']}"
            out.append(f"## {cur} | {' > '.join(c['section_path']) or '(no section)'} | p.{pg}")
        out.append(f"[{n}] {u['text']}")
    return "\n".join(out)


def _group_key(group: list[dict], focus: str) -> str:
    raw = VERSION + "|" + "|".join(c["chunk_id"] for c in group) + "#" + focus
    return hashlib.sha1(raw.encode()).hexdigest()[:16]


def _pages_of(text: str, chunk: dict, els: dict) -> list[int]:
    q = _compact(text)
    for eid in chunk["element_ids"]:
        e = els.get(eid)
        if e and q and q in _compact(e["text"]):
            return sorted({e["page"], e.get("page_end", e["page"])})
    return sorted({chunk["page_start"], chunk["page_end"]})


def shorten(text: str) -> str:
    words = text.split()
    return text if len(words) <= MAX_WORDS else " ".join(words[:MAX_WORDS]) + " ..."


def resolve(picks: list[dict], units: list[dict], els: dict, dropped: Counter) -> list[dict]:
    out, seen = [], set()
    for p in picks:
        i = p.get("id")
        if not isinstance(i, int) or not 1 <= i <= len(units):
            dropped["unknown sentence number"] += 1
            continue
        if i in seen:
            continue
        seen.add(i)
        text, chunk = units[i - 1]["text"], units[i - 1]["chunk"]
        if NOISE_SENTENCE_RE.search(text) or POINTER_RE.search(text):
            dropped["non-technical boilerplate/pointer"] += 1
            continue
        cat = p.get("category") if p.get("category") in TECH_CATEGORIES else "technical"
        score = specificity(text, cat)
        if score <= 0:
            dropped["low technical specificity"] += 1
            continue
        out.append({
            "score": score,
            "category": cat,
            "point": shorten(text),
            "full_text": text,
            "chunk_id": chunk["chunk_id"],
            "pages": _pages_of(text, chunk, els),
            "section_path": chunk["section_path"],
        })
    return out


def _page_offset(project) -> int | None:
    try:
        data = json.loads(project.path("parsed", "structure.json").read_text(encoding="utf-8"))
        return int(data["toc_reconciled"]["page_offset"])
    except Exception:
        return None


def _fmt_pages(pages: list[int], offset: int | None) -> str:
    s = "p." + ", ".join(map(str, pages))
    printed = [p - offset for p in pages if offset is not None and p - offset > 0]
    return s + (f" (printed {', '.join(map(str, printed))})" if printed else "")


# --------------------------------------------------------------------- stage
def keypoints(project, top: int | None = None, focus: str = DEFAULT_FOCUS) -> list[str]:
    t_start = time.time()
    all_chunks = _load_jsonl(project.path("chunks", "chunks.jsonl"))
    chunks = pick_chunks(all_chunks)
    if not chunks:
        raise RuntimeError("No technical chunks found - check section filters or run the chunk stage first")
    els_path = project.path("parsed", "elements.jsonl")
    els = {e["element_id"]: e for e in _load_jsonl(els_path)} if els_path.exists() else {}

    groups = make_groups(chunks)
    units_by_group = [split_units(g) for g in groups]
    out = project.path("summary")
    raw_dir = out / "raw"
    raw_dir.mkdir(parents=True, exist_ok=True)
    print(
        f"Filtered {len(all_chunks)} -> {len(chunks)} technical chunks, "
        f"{sum(map(len, units_by_group))} sentences -> {len(groups)} LLM calls",
        flush=True,
    )

    failed: list[dict] = []
    lock, stop = threading.Lock(), threading.Event()

    def one(i: int, g: list[dict], units: list[dict]) -> None:
        path, key = raw_dir / f"g{i:04d}.json", _group_key(g, focus)
        if stop.is_set() or not units:
            return
        if path.exists() and json.loads(path.read_text(encoding="utf-8")).get("key") == key:
            return
        t0 = time.time()
        try:
            prompt = PROMPT.format(
                focus=focus,
                categories=", ".join(TECH_CATEGORIES),
                text=render(units),
            )
            data = llm.chat_json(
                [{"role": "system", "content": SYSTEM}, {"role": "user", "content": prompt}],
                SCHEMA,
            )
        except Exception as e:
            with lock:
                failed.append({"group": i, "error": str(e)[:200]})
                print(f"[{i}/{len(groups)}] FAILED: {str(e)[:100]}", flush=True)
            if isinstance(e, llm.LLMError) and "unreachable" in str(e):
                stop.set()
            return
        path.write_text(
            json.dumps(
                {
                    "key": key,
                    "chunk_ids": [c["chunk_id"] for c in g],
                    "model": SETTINGS.llm.model,
                    "picks": data.get("picks", []),
                },
                ensure_ascii=False,
                indent=1,
            ),
            encoding="utf-8",
        )
        with lock:
            try:
                project.manifest.set_checkpoint("keypoints", "groups_done", len(list(raw_dir.glob("*.json"))))
            except Exception:
                pass
            print(f"[{i}/{len(groups)}] {len(data.get('picks', []))} picks ({time.time() - t0:.0f}s)", flush=True)

    jobs = [(i, g, u) for i, (g, u) in enumerate(zip(groups, units_by_group), start=1)]
    workers = SETTINGS.llm.workers
    if workers > 1:
        print(f"Running with {workers} parallel LLM workers", flush=True)
        with ThreadPoolExecutor(workers) as ex:
            list(ex.map(lambda j: one(*j), jobs))
    else:
        for j in jobs:
            one(*j)
            if stop.is_set():
                break

    # ---- assemble (resolve ids, locate pages, deduplicate, order by page flow)
    dropped: Counter = Counter()
    candidates, total_raw = [], 0
    for i, g, units in jobs:
        p = raw_dir / f"g{i:04d}.json"
        if p.exists():
            picks = json.loads(p.read_text(encoding="utf-8")).get("picks", [])
            total_raw += len(picks)
            candidates += resolve(picks, units, els, dropped)

    # Note: if cli.py passes default top=15, ignore it unless user explicitly passed a custom cap > 15
    effective_cap = top if (isinstance(top, int) and top != 15) else None
    chosen = deduplicate_and_order(candidates, max_items=effective_cap)

    offset = _page_offset(project)
    for n, k in enumerate(chosen, start=1):
        k["id"] = f"REQ-{n:03d}"
        k["printed_pages"] = [p - offset for p in k["pages"] if offset is not None and p - offset > 0]

    overview = ""
    if chosen:
        try:
            top_for_summary = sorted(chosen, key=lambda x: -x["score"])[:25]
            lines = "\n".join(f"- {k['point']}" for k in top_for_summary)
            overview = llm.chat_json(
                [
                    {
                        "role": "system",
                        "content": "You are a Solutions Architect writing concise technical summaries. Answer with JSON only.",
                    },
                    {
                        "role": "user",
                        "content": (
                            "In at most 3 sentences, summarize the core platform architecture, modules, "
                            "AI capabilities, and deployment requirements using only these extracted requirements:\n"
                            + lines
                        ),
                    },
                ],
                OVERVIEW_SCHEMA,
            ).get("overview", "").strip()
        except Exception as e:
            print(f"Overview skipped: {str(e)[:100]}", flush=True)

    _write(
        project, out, chosen, overview, offset, dropped, groups, len(all_chunks),
        chunks, units_by_group, total_raw, len(candidates), failed, time.time() - t_start,
    )
    if failed:
        raise RuntimeError(
            f"{len(failed)} group(s) failed (see keypoints_report.json). Fix the cause "
            "(e.g. restart the tunnel) and run the stage again - finished groups are skipped."
        )
    return ["summary/keypoints.json", "summary/keypoints.md", "summary/keypoints_report.json"]


def _write(
    project, out, chosen, overview, offset, dropped, groups, total_chunks,
    chunks, units_by_group, total_raw, n_cand, failed, secs,
):
    (out / "keypoints.json").write_text(
        json.dumps(
            {
                "job_id": project.job_id,
                "model": SETTINGS.llm.model,
                "overview": overview,
                "page_offset": offset,
                "count": len(chosen),
                "key_points": chosen,
            },
            ensure_ascii=False,
            indent=1,
        ),
        encoding="utf-8",
    )

    md = [f"# Technical Solution Requirements - {project.job_id}", ""]
    if overview:
        md += [overview, ""]
    for cat in TECH_CATEGORIES:
        rows = [k for k in chosen if k["category"] == cat]
        if rows:
            md += [f"## {cat.replace('_', ' ').capitalize()} ({len(rows)})", ""]
            md += [f"- **{k['id']}**: {k['point']} ({_fmt_pages(k['pages'], offset)})" for k in rows]
            md.append("")
    (out / "keypoints.md").write_text("\n".join(md), encoding="utf-8")

    (out / "keypoints_report.json").write_text(
        json.dumps(
            {
                "chunks_total": total_chunks,
                "chunks_filtered_out": total_chunks - len(chunks),
                "chunks_used": len(chunks),
                "sentences": sum(map(len, units_by_group)),
                "llm_calls": len(groups),
                "picks_from_llm": total_raw,
                "candidates": n_cand,
                "picks_dropped": dict(dropped),
                "key_points": len(chosen),
                "failed_groups": failed,
                "seconds_this_run": round(secs),
            },
            indent=2,
        ),
        encoding="utf-8",
    )
    print(f"{len(chosen)} technical requirements ({total_raw} raw picks, {n_cand} valid) in {secs:.0f}s", flush=True)