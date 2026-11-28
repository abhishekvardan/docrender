"""docrender demo — upload any document and see how docrender renders it.

Run:  streamlit run app.py   (from apps/streamlit; build the component first with `npm run build:streamlit`)

How it works: uploads and generated samples are written to ./static, which Streamlit serves at
/app/static/… (server.enableStaticServing). The docrender custom component (a Vite build of
frontend/) fetches that URL and renders it in the browser exactly as a host application would, then
reports back what it detected and how (format, adapter, fidelity, fallbacks, warnings, timing).
"""
from __future__ import annotations

import hashlib
import json
import re
import time
import urllib.request
from pathlib import Path

import streamlit as st
import streamlit.components.v1 as components

import samples as gen

HERE = Path(__file__).parent
STATIC = HERE / "static"
UPLOADS = STATIC / "uploads"
SAMPLES = STATIC / "samples"
BUILD = HERE / "docrender_component" / "build"

st.set_page_config(page_title="docrender demo", page_icon="📄", layout="wide")

if not (BUILD / "index.html").exists():
    st.error("The docrender component is not built. From the docrender folder run:  `npm run build:streamlit`")
    st.stop()

_viewer = components.declare_component("docrender_viewer", path=str(BUILD))


def viewer(url: str, name: str, height: int, theme: str, nonce: str):
    return _viewer(url=url, name=name, height=height, theme=theme, nonce=nonce, key=f"viewer-{nonce}", default=None)


def safe_name(name: str) -> str:
    stem = re.sub(r"[^A-Za-z0-9._-]+", "_", name).strip("._") or "file"
    return stem[-120:]


def store(data: bytes, name: str) -> Path:
    UPLOADS.mkdir(parents=True, exist_ok=True)
    digest = hashlib.sha256(data).hexdigest()[:10]
    p = UPLOADS / f"{digest}-{safe_name(name)}"
    if not p.exists():
        p.write_bytes(data)
    return p


def url_for(p: Path) -> str:
    return "/app/static/" + p.relative_to(STATIC).as_posix()


def human(n: int) -> str:
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return f"{n:,.0f} {unit}" if unit == "B" else f"{n:,.1f} {unit}"
        n /= 1024
    return str(n)


def load_index() -> list[dict]:
    idx = SAMPLES / "_index.json"
    return json.loads(idx.read_text()) if idx.exists() else []


# ------------------------------------------------------------------------------------------- state
ss = st.session_state
ss.setdefault("current", None)       # {"path": str, "name": str, "origin": str}
ss.setdefault("results", {})         # file path -> last diagnostics
ss.setdefault("nonce", 0)

def open_file(p: Path, name: str, origin: str):
    ss.current = {"path": str(p), "name": name, "origin": origin}
    ss.nonce += 1


# --------------------------------------------------------------------------------------------- UI
with st.sidebar:
    st.markdown("## 📄 docrender demo")
    st.caption("Native, in-browser rendering of Office, OpenDocument, PDF, RTF, EPUB and text/data formats.")
    theme = st.selectbox("Viewer theme", ["auto", "light", "dark"], index=0)
    height = st.slider("Viewer height", 500, 1400, 860, 20)

    st.divider()
    st.markdown("### Sample files")
    index = load_index()
    with st.expander("Generate samples", expanded=not index):
        rows = st.select_slider("Spreadsheet / CSV rows", [1000, 5000, 20000, 50000, 100000], value=5000)
        pages = st.select_slider("PDF chapters (≈ pages)", [5, 12, 50, 150, 300], value=12)
        if st.button("Generate sample set", type="primary", use_container_width=True):
            with st.spinner("Generating with python-docx, openpyxl, python-pptx, reportlab, odfpy…"):
                t0 = time.time()
                gen.RNG.seed(42)
                gen.generate_all(SAMPLES, scale=rows, pdf_pages=pages)
            st.success(f"Generated in {time.time() - t0:.1f}s")
            index = load_index()
    groups: dict[str, list[dict]] = {}
    for s in index:
        groups.setdefault(s["group"], []).append(s)
    for g, items in groups.items():
        st.markdown(f"**{g}**")
        for s in items:
            p = SAMPLES / s["file"]
            res = ss.results.get(str(p))
            badge = "" if not res else (" ✅" if res.get("ok") and not res.get("warnings") else " ⚠️" if res.get("ok") else " ❌")
            if st.button(f"{s['title']}{badge}", key=f"s-{s['file']}", use_container_width=True, disabled=not s["size"]):
                open_file(p, s["file"], f"sample · {s['producer']}")

tab_view, tab_samples, tab_about = st.tabs(["🔍 Render", "🧪 Sample catalogue", "ℹ️ How it works"])

with tab_view:
    c1, c2 = st.columns([3, 2])
    with c1:
        ups = st.file_uploader("Upload documents (drag and drop several)", accept_multiple_files=True,
                               help="Any format: DOCX, DOC, XLSX, XLS, PPTX, PPT, ODT, ODP, ODS, PDF, RTF, EPUB, TXT, MD, JSON, XML, CSV, YAML, HTML, images…")
    with c2:
        with st.form("url", clear_on_submit=False, border=False):
            u = st.text_input("…or fetch from a URL", placeholder="https://…/report.pptx")
            go = st.form_submit_button("Fetch & render")
        if go and u:
            try:
                req = urllib.request.Request(u, headers={"User-Agent": "docrender-demo/0.1"})
                with urllib.request.urlopen(req, timeout=60) as r:
                    data = r.read(200 * 1024 * 1024 + 1)
                if len(data) > 200 * 1024 * 1024:
                    st.error("File is larger than 200 MB.")
                else:
                    name = Path(urllib.request.urlparse(u).path).name or "download"
                    open_file(store(data, name), name, f"url · {u}")
            except Exception as e:
                st.error(f"Could not fetch: {e}")

    if ups:
        stored = [(store(f.getvalue(), f.name), f.name, f.size) for f in ups]
        names = [f"{n}  ({human(sz)})" for _, n, sz in stored]
        cur_paths = [str(p) for p, _, _ in stored]
        default = cur_paths.index(ss.current["path"]) if ss.current and ss.current["path"] in cur_paths else 0
        pick = st.radio("Uploaded files", range(len(stored)), format_func=lambda i: names[i], index=default, horizontal=True)
        p, n, _ = stored[pick]
        if not ss.current or ss.current["path"] != str(p):
            open_file(p, n, "upload")

    cur = ss.current
    if not cur:
        st.info("Upload a file, fetch a URL, or pick a sample in the sidebar (generate the set first if it is empty).")
    else:
        path = Path(cur["path"])
        st.markdown(f"#### {cur['name']}  \n<small>{cur['origin']} · {human(path.stat().st_size)}</small>", unsafe_allow_html=True)
        left, right = st.columns([5, 2], gap="medium")
        with left:
            result = viewer(url_for(path), cur["name"], height, theme, f"{ss.nonce}")
        if result:
            ss.results[str(path)] = result
        with right:
            res = ss.results.get(str(path))
            if not res:
                st.caption("Rendering… diagnostics appear here when the document has loaded.")
            elif not res.get("ok"):
                st.error(f"Render failed after {res['ms']} ms")
                st.code(res.get("error") or "unknown error")
                for c in res.get("causes", []):
                    st.caption(f"• {c}")
            else:
                fid = res["fidelity"]
                colour = {"native": "green", "high": "blue", "structural": "orange", "text": "red"}.get(fid, "gray")
                st.markdown(f"**Format** `{res['format']}` &nbsp; **Fidelity** :{colour}[{fid}]")
                m1, m2 = st.columns(2)
                m1.metric("Render time", f"{res['ms']:,} ms")
                m2.metric(f"{(res.get('pageUnit') or 'page').title()}s", res.get("pageCount", 1))
                st.markdown(
                    f"- Adapter: **{res['adapter']}** (`{res['adapterId']}`)\n"
                    f"- Detected via **{res['via']}**{' · ' + res['container'] + ' container' if res.get('container') else ''} · confidence {res['confidence']:.2f}\n"
                    f"- MIME: `{res['mime']}`\n"
                    f"- Outline entries: {res['outline']} · extracted text: {res['textChars']:,} chars"
                    + (f"\n- Actions: {', '.join(res['actions'])}" if res.get("actions") else ""))
                if res.get("fallbacks"):
                    with st.expander(f"Fallback chain ({len(res['fallbacks'])} skipped)"):
                        for f in res["fallbacks"]:
                            st.markdown(f"- `{f['adapter']}`: {f['reason']}")
                warns = res.get("warnings") or []
                if warns:
                    with st.expander(f"⚠️ {len(warns)} fidelity note(s)", expanded=True):
                        for w in warns:
                            st.markdown(f"- {w}")
                else:
                    st.success("No fidelity warnings reported")
                if res.get("metadata"):
                    with st.expander("Metadata"):
                        st.json(res["metadata"])
                if res.get("textSample"):
                    with st.expander("Extracted text (first 600 chars)"):
                        st.text(res["textSample"])
            with open(path, "rb") as fh:
                st.download_button("Download original", fh, file_name=cur["name"], use_container_width=True)

with tab_samples:
    index = load_index()
    if not index:
        st.info("No samples yet — use **Generate samples** in the sidebar.")
    else:
        st.caption("Generated with different producers than the library's own test fixtures, so they exercise markup the unit tests never saw. "
                   "Status reflects the last render in this session.")
        for s in index:
            p = SAMPLES / s["file"]
            res = ss.results.get(str(p))
            status = "not rendered yet" if not res else (f"✅ {res['adapter']} · {res['fidelity']} · {res['ms']} ms" + (f" · ⚠️ {len(res['warnings'])} note(s)" if res.get("warnings") else "")) if res.get("ok") else f"❌ {res.get('error')}"
            with st.container(border=True):
                a, b, c = st.columns([4, 2, 1])
                a.markdown(f"**{s['title']}** · `{s['file']}` · {human(s['size'])}  \n<small>{s['producer']}{' — ' + s['exercises'] if s['exercises'] else ''}</small>", unsafe_allow_html=True)
                b.caption(status)
                if c.button("Render", key=f"cat-{s['file']}", disabled=not s["size"]):
                    open_file(p, s["file"], f"sample · {s['producer']}")
                    st.rerun()
                if s["size"]:
                    c.download_button("⬇", p.read_bytes(), file_name=s["file"], key=f"dl-{s['file']}")

with tab_about:
    st.markdown("""
**What you are looking at.** The viewer is the real docrender library (the same bundle a host app would ship), embedded as a
Streamlit component. Nothing is converted on the server: the file's bytes are fetched by the browser and parsed there.

| Format | Engine | Origin |
|---|---|---|
| PDF | PDF.js | Mozilla library |
| DOCX | docx-preview + docrender charts | library + docrender |
| XLSX | docrender SpreadsheetML engine | written for docrender |
| PPTX | docrender PresentationML engine | written for docrender |
| ODT / ODP | docrender ODF engine | written for docrender |
| RTF, EPUB | docrender | written for docrender |
| DOC / PPT | docrender legacy recovery (text only without a conversion server) | written for docrender |
| XLS / ODS | SheetJS CE (values, little styling) | library |
| MD / YAML / CSV / JSON / XML / text | markdown-it, yaml, papaparse + docrender viewers | libraries + docrender |

**Reading the diagnostics.** *Fidelity* is the adapter's own claim (`native` > `high` > `structural` > `text`). *Fidelity notes* are
features the adapter saw but could not reproduce. *Fallback chain* lists adapters that declined or failed before the one that rendered.
A green check means "rendered with no reported loss" — not "pixel-identical to Office"; compare against the original application to judge that.
""")
