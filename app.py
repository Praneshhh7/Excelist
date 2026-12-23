"""Excelist desktop interface. Run with streamlit run app.py."""

from __future__ import annotations

import hashlib
import json
import logging
import time

import streamlit as st

import engine

st.set_page_config(page_title="Excelist", layout="wide", initial_sidebar_state="expanded")
st.markdown(
    """
<style>
.stApp, [data-testid="stHeader"] {background:#fafcfb;color:#172e26}
[data-testid="stSidebar"] {background:#eff5f1;color:#172e26}
.block-container {padding-top:3.6rem;max-width:1500px}
h1,h2,h3 {letter-spacing:-.025em;color:#143f30}
[data-testid="stMetric"] {border:1px solid #dbe7df;border-radius:12px;
 background:white;padding:14px 18px}
[data-testid="stMetricValue"] {color:#147353}
button[kind="primary"] {background:#146c50;border-color:#146c50;color:white}
button[role="tab"][aria-selected="true"] {color:#146c50}
[data-baseweb="tab-highlight"] {background:#146c50}
[data-testid="stCaptionContainer"] {color:#51685e}
</style>""",
    unsafe_allow_html=True,
)
state = st.session_state
state.setdefault("generation", 0)
state.setdefault("revision", 0)


def failure(message: str, exc: Exception, elapsed: float | None = None) -> None:
    logging.getLogger("excelist").warning("Operation failed (%s)", type(exc).__name__)
    duration = "" if elapsed is None else f" ({elapsed:.2f} s)"
    st.error(message + duration)
    if isinstance(exc, (ValueError, TimeoutError)):
        st.text(str(exc))
    with st.expander("Technical error details"):
        st.code(f"{type(exc).__name__}: {exc}")


def clear_results() -> None:
    for key in (
        "report",
        "views",
        "upload_id",
        "inspection_error",
        "ai_result",
        "confirmed",
        "deferred",
        "business_context",
        "ai_failure",
        "filter_resets",
        "answer_error",
    ):
        state.pop(key, None)
    state.revision += 1


def reset_workbook() -> None:
    clear_results()
    state.generation += 1


def sidebar():
    with st.sidebar:
        st.subheader("Workbook")
        upload = st.file_uploader(
            "Upload Excel workbook or CSV", type=["xlsx", "csv"], key=f"upload_{state.generation}"
        )
        if upload is not None:
            st.text(upload.name)
            st.caption(f"{upload.size / 1048576:,.2f} MB · {upload.size:,} bytes")
        st.button(
            "Reset Workbook", on_click=reset_workbook, disabled=upload is None, use_container_width=True
        )
        if upload is None or upload.name.lower().endswith(".csv"):
            st.caption(
                "CSV files are read as text. Excel diagnostics run when you select an .xlsx workbook."
            )
            if upload is not None:
                return upload, True
            if "checks" not in state and not st.button("Check Excel environment"):
                return upload, True
        if "checks" not in state:
            state.checks = engine.diagnostics()
        ready = all(ok for ok, _ in state.checks.values())
        with st.expander("Environment diagnostics", expanded=not ready):
            if st.button("Check again"):
                state.checks = engine.diagnostics()
                st.rerun()
            for name, (ok, detail) in state.checks.items():
                (st.success if ok else st.error)(f"{name} · {detail}")
            if not ready:
                st.write(
                    "Use Windows with Python 3.11 or newer and desktop Excel. "
                    "Open Excel once to finish setup, then close its setup dialogs. "
                    "Install dependencies in the environment running Streamlit "
                    "and check that your TEMP folder is writable."
                )
                st.code("python -m pip install -r requirements.txt")
        st.caption(
            "Use trusted .xlsx files only. Excel opens a temporary copy. "
            "Changes are discarded when the operation ends."
        )
        return upload, ready


def grid(rows: list) -> None:
    if rows:
        st.dataframe(
            {
                str(i + 1): ["" if row[i] is None else str(row[i]) for row in rows]
                for i in range(len(rows[0]))
            },
            hide_index=True,
            use_container_width=True,
        )
    else:
        st.info("No preview available.")


def show_view(view: dict) -> None:
    grid(view["display"])
    h, w = view["shape"]
    st.caption(
        f"{h:,} rows × {w:,} columns"
        + (" · Preview truncated to the top left" if view["truncated"] else "")
    )
    if view["unmatched_numeric_cells"]:
        st.caption("Some values lack complete Excel label metadata.")
    with st.expander("Cell values, formats and label paths"):
        st.json(view["cells"], expanded=False)


def overview(report: dict, prefix: str) -> None:
    rows = [
        {
            "Worksheet": s["name"],
            "Visibility": s.get("visibility", engine.UNKNOWN),
            "Used range": s.get("used_range", engine.UNKNOWN),
            "Rows ≈": s.get("rows"),
            "Columns ≈": s.get("columns"),
            "Pivots": s.get("pivots"),
            "Tables": ", ".join(s.get("tables", [])),
            "Classification": s["classification"],
        }
        for s in report["sheets"]
    ]
    st.subheader("Worksheets")
    st.dataframe(rows, hide_index=True, use_container_width=True)
    st.caption(
        "Used ranges can include formatted blanks. Dimensions are approximate and do not count records."
    )
    if rows:
        i = st.selectbox(
            "Preview worksheet",
            range(len(rows)),
            key=prefix + "sample",
            format_func=lambda n: rows[n]["Worksheet"],
        )
        s = report["sheets"][i]
        st.caption(s.get("reason", "Classification unavailable"))
        grid(s.get("preview", []))
        if s.get("truncated"):
            st.caption("Sample limited to the first 8 rows and 10 columns of the used range.")


def title(key: str) -> str:
    return " / ".join(json.loads(key))


def filter_name(code: str, info: dict) -> str:
    return (
        f"Slicer · {info['caption']} ({code[2:]})"
        if code.startswith("s:")
        else f"Report filter · {code[2:]}"
    )


def selections(report: dict, key: str, active: dict | None = None) -> None:
    rows = []
    for code, info in engine.controls(report, key).items():
        values = active.get(code) if active is not None else info["selected"]
        if active is None and info.get("cleared") is True:
            description = "All"
        elif active is None and not info["selection_complete"]:
            description = "Partial or unknown · " + ", ".join(values[:10])
        elif isinstance(values, list):
            description = "All" if len(values) == info["count"] else ", ".join(values)
        else:
            description = engine.UNKNOWN
        rows.append({"Filter": filter_name(code, info), "Selection": description})
    if rows:
        st.dataframe(rows, hide_index=True, use_container_width=True)


def explorer(report: dict, data: memoryview, prefix: str) -> None:
    pivots = report["pivots"]
    left, right = st.columns(2)
    sheet = left.selectbox(
        "Worksheet", list(dict.fromkeys(p["sheet"] for p in pivots.values())), key=prefix + "sheet"
    )
    key = right.selectbox(
        "PivotTable",
        [k for k, p in pivots.items() if p["sheet"] == sheet],
        format_func=lambda k: pivots[k]["name"],
        key=prefix + "pivot" + sheet,
    )
    info = pivots[key]
    for col, role in zip(st.columns(3), ("rows", "columns", "measures")):
        col.caption(role.title())
        col.text(
            ", ".join(f["Caption"] for f in info[role])
            or ("None" if info[role + "_count"] == 0 else engine.UNKNOWN)
        )
    if (
        key not in state.views
        and info.get("preview")
        and (not info["preview"]["truncated"] or info["preview"].get("limit") == list(engine.PREVIEW))
    ):
        sample = info["preview"]
        state.views[key] = {"verified": {}, "before": sample, "after": sample}
    if key not in state.views:
        try:
            with st.spinner("Reading native PivotTable cells…"):
                state.views[key] = engine.experiment(data, report, key, {})
        except Exception as exc:
            failure(
                "Could not load the larger preview. Showing the inspection sample if available.", exc
            )
            state.views[key] = None
    result = state.views[key]
    if result:
        st.caption("Filtered view" if result["verified"] else "Original view")
        selections(report, key, result["active"] if result["verified"] else None)
        show_view(result["after"])
    else:
        selections(report, key)
        if "preview" in info:
            show_view(info["preview"])
        if st.button("Retry preview", key=prefix + "retry" + key):
            state.views.pop(key)
            st.rerun()
    with st.expander("PivotTable metadata and connected slicers"):
        st.json(info, expanded=False)
        st.json({n: report["slicers"][n] for n in info["slicers"]}, expanded=False)


def playground(report: dict, data: memoryview, prefix: str) -> None:
    key = st.selectbox(
        "PivotTable to test", list(report["pivots"]), format_func=title, key=prefix + "test"
    )
    filters = engine.controls(report, key)
    if not filters:
        st.info("No connected slicers or report filters were found.")
        return
    st.caption(
        "Each test starts from the original workbook. Linked slicers apply to every connected PivotTable."
    )
    changes = {}
    invalid = False
    for code, info in filters.items():
        widget = prefix + json.dumps([key, code, state.filter_resets.get(key, 0)])
        name = filter_name(code, info)
        if not info["editable"]:
            st.text(name)
            st.caption(
                "Inspection only · Unsupported type, incomplete connection or item list, "
                f"or more than {engine.ITEM_LIMIT} items."
            )
            continue
        labels = {i["name"]: i["caption"] for i in info["items"]}
        mode = st.selectbox(
            name, ["Keep original", "Choose items", "Select all / clear filter"], key=widget + "mode"
        )
        if mode == "Choose items":
            chosen = st.multiselect(
                "Items",
                list(labels),
                key=widget + "items",
                format_func=lambda n, labels=labels: n if labels[n] == n else f"{labels[n]} ({n})",
            )
            invalid |= not chosen
            changes[code] = chosen
        elif mode != "Keep original":
            changes[code] = list(labels)
    if invalid:
        st.caption("Choose at least one item for each edited filter.")
    left, right = st.columns(2)
    apply = left.button(
        "Apply Filters", type="primary", disabled=invalid or not changes, use_container_width=True
    )
    if right.button("Reset Filters", use_container_width=True):
        state.views.pop(key, None)
        state.filter_resets[key] = state.filter_resets.get(key, 0) + 1
        st.rerun()
    if apply:
        start = time.monotonic()
        try:
            with st.spinner("Applying filters and verifying Excel selections…"):
                state.views[key] = engine.experiment(data, report, key, changes)
            st.rerun()
        except Exception as exc:
            failure(
                "Test failed. The last successful view is unchanged. "
                "Check protection, linked filters and item compatibility.",
                exc,
                time.monotonic() - start,
            )
    result = state.views.get(key)
    if not result or not result["verified"]:
        st.write("Original selections")
        selections(report, key)
        sample = result["before"] if result else report["pivots"][key].get("preview")
        if sample:
            show_view(sample)
        return
    st.success(
        f"Last successful test · Excel verified {len(result['verified'])} filters "
        f"in {result['seconds']:.2f} seconds"
    )
    selections(report, key, result["active"])
    with st.expander("Verified filter changes"):
        st.json(result["verified"])
    st.text("Affected PivotTables · " + ", ".join(map(title, result["affected"])))
    if result.get("linked"):
        with st.expander("Other connected PivotTables after filtering"):
            st.caption(
                "Up to eight linked previews from this test. Tests on other PivotTables remain independent."
            )
            for other, linked in result["linked"].items():
                st.text(title(other))
                grid(linked["display"] if linked else [])
                if linked and linked["truncated"]:
                    st.caption("Showing the top-left sample only.")
    for col, view, heading in zip(st.columns(2), ("before", "after"), ("Original", "Filtered")):
        with col:
            st.subheader(heading)
            show_view(result[view])
    st.subheader("Matched values")
    changeset = engine.differences(result["before"], result["after"])
    if changeset:
        st.dataframe(changeset, hide_index=True, use_container_width=True)
        st.caption(
            "Before and after use raw Excel values. Percentage formats use percentage-point changes."
        )
    else:
        st.info("No unique matching measures and label paths in these previews.")


def csv_overview(report: dict) -> None:
    labels = {",": "Comma", ";": "Semicolon", "\t": "Tab", "|": "Pipe"}
    for col, (label, value) in zip(
        st.columns(4),
        [
            ("Data records", f"{report['records']:,}"),
            ("Columns", report["columns"]),
            ("Delimiter", labels[report["delimiter"]]),
            ("Encoding", report["encoding"].upper()),
        ],
    ):
        col.metric(label, value)
    for warning in report["warnings"]:
        st.warning(warning)
    overview_tab, ai, details = st.tabs(["Overview", "AI Understanding", "Technical Details"])
    with ai:
        ai_panel(report)
    with overview_tab:
        st.subheader("CSV preview")
        st.caption(
            "Blank lines are skipped. Set the delimiter, encoding and header row in CSV settings."
        )
        rows = report["preview"]
        headers = report["header"] or []
        width = max([len(headers), *(len(row) for row in rows)])
        columns = {}
        for i in range(width):
            title = headers[i] if i < len(headers) and headers[i] else f"Column {i + 1}"
            unique = title
            while unique in columns:
                unique += f" ({i + 1})"
            columns[unique] = [row[i] if i < len(row) else "" for row in rows]
        st.dataframe(columns, hide_index=True, use_container_width=True)
        st.caption(
            "Preview limited to 50 records, 40 columns and 256 characters per cell. Values are shown as text."
        )
        st.info(
            "CSV files contain flat data. Upload the original .xlsx workbook to use PivotTables and slicers."
        )
    with details:
        with st.expander("Workbook context for AI"):
            st.json(engine.context_json(report), expanded=False)


def main() -> None:
    if not all(
        hasattr(engine, name)
        for name in ("diagnostics", "inspect_csv", "experiment", "build_ai_context")
    ):
        st.error(
            "Incomplete or outdated engine.py. Save the complete matching file beside app.py and restart Streamlit."
        )
        return
    upload, ready = sidebar()
    ai_sidebar()
    st.title("Excelist")
    st.write("Explore your workbook. Discover meaningful insights.")
    if upload is None:
        if "upload_id" in state:
            clear_results()
        st.info(
            "Upload an .xlsx workbook to explore PivotTables and filters, or a .csv file to preview its records."
        )
        return
    if not ready:
        clear_results()
        st.warning("Resolve the environment checks in the sidebar to inspect this workbook.")
        return
    with upload.getbuffer() as data:
        render_workbook(upload.name, data)


def render_workbook(filename: str, data: memoryview) -> None:
    is_csv = filename.lower().endswith(".csv")
    digest = hashlib.sha256(data).hexdigest()
    options = {}
    if is_csv:
        with st.sidebar.expander("CSV settings"):
            key = f"csv-{state.generation}-{digest}"
            separators = {"Automatic": None, "Comma": ",", "Semicolon": ";", "Tab": "\t", "Pipe": "|"}
            encodings = {
                "Automatic": None,
                "UTF-8": "utf-8-sig",
                "Windows-1252": "cp1252",
                "UTF-16 with BOM": "utf-16",
            }
            options["delimiter"] = separators[
                st.selectbox("Delimiter", list(separators), key=key + "sep")
            ]
            options["encoding"] = encodings[st.selectbox("Encoding", list(encodings), key=key + "enc")]
            options["header"] = st.checkbox("First row contains column names", True, key=key + "header")
    identity = (filename, digest, tuple(options.items()))
    if identity != state.get("upload_id"):
        clear_results()
        state.views = {}
        state.filter_resets = {}
        bar = st.progress(
            0, text="Reading CSV records…" if is_csv else "Checking workbook and starting Excel…"
        )
        try:
            inspect_file = engine.inspect_csv if is_csv else engine.inspect
            state.report = inspect_file(
                data, filename, lambda f, msg: bar.progress(f, text=msg), **options
            )
        except Exception as exc:
            state.inspection_error = f"{type(exc).__name__}: {exc}"
            logging.getLogger("excelist").warning("Inspection failed (%s)", type(exc).__name__)
        finally:
            bar.empty()
        state.upload_id = identity
    if "inspection_error" in state:
        st.error(
            "CSV inspection failed. Check CSV settings or export the file as CSV UTF-8."
            if is_csv
            else "Inspection failed. Use a valid, unencrypted .xlsx file with automatic refresh disabled."
        )
        with st.expander("Technical error details"):
            st.code(state.inspection_error)
        if st.button("Retry inspection"):
            clear_results()
            st.rerun()
        return
    report = state.report
    if is_csv:
        csv_overview(report)
        return
    prefix = str(state.revision) + "/"
    for col, (label, value) in zip(
        st.columns(4),
        [
            ("Worksheets", report["worksheets"]),
            ("PivotTables found", len(report["pivots"])),
            ("Slicer caches", report["cache_count"]),
            ("Slicer controls", report["controls"]),
        ],
    ):
        col.metric(label, value)
    if report["warnings"]:
        st.warning("Some metadata is incomplete. See Technical Details.")
    summary, ai, explore, test, technical = st.tabs(
        ["Overview", "AI Understanding", "Pivot Explorer", "Filter Playground", "Technical Details"]
    )
    with summary:
        overview(report, prefix)
    with ai:
        ai_panel(report)
    for tab, render in ((explore, explorer), (test, playground)):
        with tab:
            if report["pivots"]:
                render(report, data, prefix)
            else:
                st.info("No native PivotTables available.")
    with technical:
        with st.expander("Workbook context for AI"):
            st.caption("Local snapshot. Review the separate Vertex payload in AI Understanding.")
            st.json(engine.context_json(report), expanded=False)
        for caption, key in (("PivotTable metadata", "pivots"), ("Slicer metadata", "slicers")):
            with st.expander(caption):
                st.json(report[key], expanded=False)
        with st.expander("Diagnostics, warnings and unsupported features"):
            st.json(
                {
                    "environment": state.checks,
                    "warnings": report["warnings"],
                    "unsupported": report["unsupported"],
                    "limits": report["limits"],
                }
            )


# Vertex controls are session-only. No calls during ordinary Streamlit reruns.
def ai_sidebar() -> None:
    state.setdefault("usage", [])
    try:
        settings = engine.ai_settings()
    except (OSError, UnicodeError):
        st.sidebar.error("Cannot read .env. Check file permissions and UTF-8 encoding.")
        settings = engine.ai_settings(read_file=False)
    with st.sidebar:
        st.subheader("AI Settings")
        with st.expander("Vertex AI"):
            for key, label in (
                ("project", "Project ID"),
                ("location", "Location"),
                ("model", "Gemini model"),
            ):
                settings[key] = st.text_input(label, settings[key], key="vertex_" + key).strip()
            st.caption("Session overrides only. Uses ADC or the configured credential file.")
        with st.expander("Advanced settings"):
            for key, label in (
                ("temperature", "Temperature"),
                ("tokens", "Maximum output tokens"),
                ("limit", "Context limit in bytes"),
            ):
                settings[key] = st.text_input(label, settings[key], key="vertex_" + key).strip()
        state.ai_settings = settings
        try:
            engine.validate_settings(settings)
            state.ai_issue = ""
        except engine.AIError as exc:
            state.ai_issue = str(exc)
        if st.button("Test Connection", disabled=bool(state.ai_issue)):
            with st.spinner("Contacting Vertex AI…"):
                run_ai(None)
            st.rerun()
        check = state.get("connection", {})
        if state.ai_issue:
            state.status = state.ai_issue
        elif check.get("settings") != settings:
            state.status = "Connection not tested"
        else:
            state.status = check["message"]
        st.caption(state.status)
        with st.expander("AI Usage"):
            summary = engine.get_ai_usage_summary(state.usage)
            st.write(f"{summary['calls']} calls · {summary['failed']} failed · {summary['seconds']} s")
            st.caption("Totals include only calls with reported counts. Null means unavailable.")
            st.json(summary)


def run_ai(ctx: dict | None) -> dict | None:
    start = time.monotonic()
    settings = state.ai_settings
    answer = None
    try:
        if ctx is None:
            engine.test_vertex_connection(settings, state.usage)
        else:
            answer = engine.understand_workbook(ctx, settings, state.usage)
        message = "Connection successful" if ctx is None else "Workbook understanding complete"
    except engine.AIError as exc:
        message = "Request failed · " + str(exc)
    except Exception as exc:
        message = "Request failed · " + engine.request_error(exc)[0]
    state.connection = {
        "settings": settings.copy(),
        "message": f"{message} · {settings['model']} · {time.monotonic() - start:.2f} s",
    }
    return answer


def write_dictionary(entries: list, version: str) -> bool:
    try:
        engine.save_business_memory(entries, version)
        return True
    except engine.AIError as exc:
        st.error(str(exc))
    except (OSError, ValueError):
        st.error("Dictionary write failed. Check permissions and definition format.")
    return False


def dictionary(entries: list, version: str) -> None:
    with st.expander(f"Local business dictionary · {len(entries)} saved"):
        st.caption("Stored in business_memory.json on this computer. Keep it private and out of Git.")
        if not entries:
            return
        query = st.text_input("Search definitions", key="memory_search").casefold()
        matching = [i for i, d in enumerate(entries) if query in engine.packed(d).casefold()]
        if matching:
            st.dataframe(
                [
                    {k: v for k, v in entries[i].items() if k not in ("scope", "mappings")}
                    for i in matching
                ],
                hide_index=True,
                use_container_width=True,
            )
            idx = st.selectbox(
                "Saved definition",
                matching,
                format_func=lambda i: f"{i + 1} · {entries[i]['field_name']} · {entries[i]['context']}",
            )
            key = f"dictionary/{version}/{idx}"
            entry = entries[idx]
            meaning = st.text_input("Confirmed meaning", entry["meaning"], key=key + "meaning")
            domain = st.text_input("Business context", entry["context"], key=key + "context")
            codes = st.text_area(
                "Confirmed code mappings (JSON object)",
                json.dumps(entry["mappings"], ensure_ascii=False),
                key=key + "codes",
            )
            if st.button("Save edits"):
                try:
                    mappings = json.loads(codes)
                    if (
                        not isinstance(mappings, dict)
                        or not all(isinstance(v, str) and v.strip() for v in mappings.values())
                        or not (meaning.strip() or mappings)
                    ):
                        raise ValueError
                    updated = entries.copy()
                    updated[idx] = dict(
                        entry,
                        meaning=meaning,
                        context=domain,
                        mappings=mappings,
                        updated_at=engine.now(),
                    )
                    if write_dictionary(updated, version):
                        st.rerun()
                except ValueError:
                    st.error("Enter a meaning or valid JSON mappings with text values.")
            if st.button(
                "Delete selected definition",
                disabled=not st.checkbox("Confirm deletion", key=key + "delete"),
            ):
                if write_dictionary(entries[:idx] + entries[idx + 1 :], version):
                    st.rerun()
        if st.button(
            "Clear dictionary",
            disabled=not st.checkbox("Confirm clearing all saved definitions", key="clear" + version),
        ):
            if write_dictionary([], version):
                st.rerun()


def interpretation(item: dict) -> None:
    confidence = item["confidence"]
    color = {"high": "green", "medium": "orange", "low": "red", "unknown": "gray"}[confidence]
    st.markdown(f":{color}-badge[{confidence.title()} confidence] · {item['basis'].title()}")
    st.text(item["explanation"])
    if item["evidence"]:
        st.text("Evidence · " + " · ".join(item["evidence"]))


def question_cards(answer: dict) -> list:
    cards = {}
    for q in answer["questions"]:
        cards[(q["worksheet"], q["field_name"])] = dict(q, category_mappings=[])
    for f in answer["fields"]:
        key = (f["worksheet"], f["field_name"])
        card = cards.setdefault(
            key,
            dict(
                worksheet=key[0],
                field_name=key[1],
                question="Review this definition",
                suggested_meaning=f["explanation"] if f["confidence"] != "unknown" else "",
                alternatives=[],
                reason=" · ".join(f["evidence"]),
                analysis_impact=f["data_role"],
                priority="high" if f["requires_confirmation"] else "low",
            ),
        )
        card["category_mappings"] = list(f["category_mappings"])
        card["confidence"] = f["confidence"]
    return sorted(cards.values(), key=lambda q: ["high", "medium", "low"].index(q["priority"]))


def identity(d: dict) -> tuple:
    return d["worksheet"], d["field_name"]


def edit_card(q: dict, old: dict, prefix: str, remembered: list) -> dict:
    sheet, field = identity(q)
    key = prefix + engine.fingerprint([sheet, field])
    st.text(f"{sheet} / {field or 'Worksheet'} · {q['priority']} priority")
    st.text(q["question"])
    st.text(q["reason"] + " · " + q["analysis_impact"])
    suggestion = q["suggested_meaning"]
    if suggestion:
        st.text("Gemini suggestion · " + suggestion)
    options = ["Leave unchanged"]
    if suggestion:
        options.append("Yes, correct")
    options.append("Edit meaning")
    alternatives = list(q["alternatives"])
    for d in remembered:
        if identity(d) == (sheet, field):
            st.text("Local dictionary suggestion · " + d["meaning"] + " · " + d["context"])
            if d["meaning"]:
                alternatives.append(d["meaning"])
    if alternatives:
        options.append("Choose alternative")
    options += ["I don't know", "Skip for now"]
    action = st.selectbox("Your answer", options, key=key + "action")
    meaning = old.get("meaning", "")
    if action == "Yes, correct":
        meaning = suggestion
    elif action == "Edit meaning":
        meaning = st.text_area(
            "Your definition or calculation denominator", meaning, key=key + "meaning"
        )
    elif action == "Choose alternative":
        meaning = st.selectbox("Alternative meaning", alternatives, key=key + "alt")
    mappings = old.get("mappings", {}).copy()
    for i, m in enumerate(q["category_mappings"]):
        code = m["value"]
        st.text(f"{code} → {m['meaning']} · {m['confidence']} confidence · {m['evidence']}")
        if st.checkbox("Confirm this code", code in mappings, key=key + f"m{i}"):
            mappings[code] = st.text_input(
                "Meaning of code", mappings.get(code, m["meaning"]), key=key + f"v{i}"
            )
        else:
            mappings.pop(code, None)
    remember = st.checkbox("Remember this definition for future workbooks", key=key + "remember")
    domain = old.get("context", "")
    if remember:
        domain = st.text_input(
            "Business context for this definition", domain, key=key + "domain", max_chars=200
        )
        st.caption("Use a general business description. Exclude personal identifiers and credentials.")
    if action == "Edit meaning":
        new_code = st.text_input("Additional category code (optional)", key=key + "newcode").strip()
        if new_code:
            new_meaning = st.text_input("Your meaning for this code", key=key + "newmeaning").strip()
            if new_meaning:
                mappings[new_code] = new_meaning
    return dict(
        worksheet=sheet,
        field_name=field,
        meaning=meaning,
        mappings=mappings,
        action=action,
        remember=remember,
        context=domain,
    )


def clarifications(ctx: dict, answer: dict, entries: list, version: str | None) -> None:
    st.subheader("Help me understand your data")
    cards = question_cards(answer)
    confirmed = {identity(d): d for d in state.confirmed}
    # Keep answers editable even when a refinement no longer asks about them.
    for ref, old in confirmed.items():
        if ref not in {identity(q) for q in cards}:
            cards.append(
                dict(
                    worksheet=ref[0],
                    field_name=ref[1],
                    question="Review your definition",
                    suggested_meaning="",
                    alternatives=[],
                    priority="low",
                    reason="Previously confirmed",
                    analysis_impact=old["meaning"],
                    category_mappings=[],
                )
            )
    for card in cards:
        seen = {m["value"] for m in card["category_mappings"]}
        for code, meaning in confirmed.get(identity(card), {}).get("mappings", {}).items():
            if code not in seen:
                card["category_mappings"].append(
                    dict(value=code, meaning=meaning, evidence="Confirmed by you", confidence="unknown")
                )
    deferred = state.deferred.copy()
    pending = [q for q in cards if identity(q) not in confirmed and identity(q) not in deferred]
    primary = [q for q in pending if q["priority"] == "high"][:5]
    others = [q for q in pending if q not in primary]
    changes = []
    prefix = f"answers/{state.revision}/{state.ai_result['revision']}/"

    def render(q):
        changes.append(
            edit_card(q, confirmed.get(identity(q), {}), prefix, ctx["remembered_suggestions"])
        )

    if confirmed:
        st.caption("Confirmed by you · takes precedence over Gemini suggestions")
        st.dataframe(
            [
                {
                    "Sheet": d["worksheet"],
                    "Field": d["field_name"],
                    "Meaning": d["meaning"],
                    "Codes": engine.packed(d["mappings"]),
                }
                for d in confirmed.values()
            ],
            hide_index=True,
        )
    for q in primary:
        with st.container(border=True):
            render(q)
    if others:
        with st.expander(f"Other questions and suggested definitions · {len(others)}"):
            for q in others:
                render(q)
                st.divider()
    for q in cards:
        ref = identity(q)
        if ref in confirmed or ref in deferred:
            label = "Edit confirmed answer" if ref in confirmed else deferred[ref]
            with st.expander(f"{label} · {ref[0]} / {ref[1]}"):
                render(q)
    st.button(
        "Confirm and Continue",
        type="primary",
        on_click=commit_answers,
        args=(ctx, answer, entries, version, cards, changes),
    )
    if "answer_error" in state:
        st.error(state.pop("answer_error"))
    if "business_context" in state:
        st.success("Business context prepared for this session. No additional Gemini call was made.")
        with st.expander("Business context with your corrections"):
            st.json(state.business_context, expanded=False)


def commit_answers(ctx, answer, entries, version, cards, changes):
    confirmed = {identity(d): d for d in state.confirmed}
    deferred = state.deferred.copy()
    edits = []
    for change in changes:
        ref = identity(change)
        old = confirmed.get(ref, {})
        if (
            change["action"] == "Leave unchanged"
            and change["mappings"] == old.get("mappings", {})
            and not (old and change["remember"])
        ):
            continue
        if change["action"] in ("Skip for now", "I don't know"):
            deferred[ref] = change["action"]
        else:
            deferred.pop(ref, None)
        edits.append(change)
    try:
        final = engine.apply_user_clarifications(ctx, state.confirmed, edits)
    except ValueError as exc:
        state.answer_error = str(exc) if isinstance(exc, engine.AIError) else "Check definition values."
        return
    save = {identity(c) for c in edits if c["remember"] and identity(c) not in deferred}
    if save:
        if version is None:
            state.answer_error = "Repair the dictionary or uncheck Remember to continue."
            return
        updated = entries.copy()
        for d in final:
            if identity(d) in save:
                permanent = dict(d, worksheet="CSV" if ctx["format"] == "CSV" else d["worksheet"])
                updated = [
                    x
                    for x in updated
                    if (x["scope"], x["field_name"], x["context"])
                    != (d["scope"], d["field_name"], d["context"])
                ]
                updated.append(permanent)
        if not write_dictionary(updated, version):
            state.answer_error = "Dictionary save failed. Check permissions and remove sensitive values."
            return
    state.confirmed = final
    state.deferred = deferred
    unresolved = [
        dict(q, status=deferred.get(identity(q), "Unconfirmed"))
        for q in cards
        if identity(q) not in {identity(d) for d in final if d["meaning"]}
    ]
    for card in cards:
        definition = next((d for d in final if identity(d) == identity(card) and d["meaning"]), None)
        if definition:
            for m in card["category_mappings"]:
                if m["value"] not in definition["mappings"]:
                    unresolved.append(
                        dict(
                            worksheet=card["worksheet"],
                            field_name=card["field_name"],
                            code=m["value"],
                            status="Unconfirmed category meaning",
                        )
                    )
    state.business_context = engine.build_confirmed_business_context(ctx, answer, final, unresolved)
    state.ai_result["revision"] += 1


def show_analysis(answer: dict, ctx: dict) -> None:
    with st.expander("Worksheets, terminology and relationships"):
        for sheet in answer["worksheets"]:
            st.text(sheet["worksheet"])
            interpretation(sheet)
        for item in answer["terminology_and_periods"] + answer["relationships"]:
            interpretation(item)
    with st.expander("Field definitions and metrics proposed by Gemini"):
        for f in answer["fields"]:
            st.text(f"{f['worksheet']} / {f['field_name']} · {f['data_role']}")
            interpretation(f)
            if f["category_mappings"]:
                st.dataframe(f["category_mappings"], hide_index=True)
    for p in answer["pivots"]:
        source = next(
            v for v in ctx["pivots"] if (v["sheet"], v["name"]) == (p["worksheet"], p["pivot"])
        )
        with st.expander(f"PivotTable · {p['worksheet']} / {p['pivot']}"):
            interpretation(p)
            unknown_percentage = any(
                "%" in str(m.get("NumberFormat"))
                and (m.get("calculation") == "Normal" or str(m.get("calculation")).startswith("Unknown"))
                for m in source["measures"]
            )
            if unknown_percentage:
                st.warning(
                    "At least one percentage denominator could not be verified from Excel. Confirm it before analysis."
                )
            st.text("Suggested denominator · " + p["denominator"])
            st.text(p["limitations"])
            st.caption("Excel metadata · percentage formatting alone cannot verify a denominator.")
            for m in source["measures"]:
                st.text(f"{m['Name']} · {m['aggregation']} · {m['calculation']} · {m['NumberFormat']}")
            st.text("Slicers · " + (", ".join(source["slicers"]) or "None detected"))
            st.json(source, expanded=False)
    st.subheader("Suggested investigations")
    st.caption("Proposals only. No filter experiments have been run by Gemini.")
    for i, item in enumerate(answer["investigations"], 1):
        with st.expander(f"Investigation {i} · {item['worksheet']}"):
            st.text(item["question"])
            st.text(item["relevance"])
            st.text(
                "Related · "
                + ", ".join(filter(None, [item["pivot"], *item["fields"], *item["slicers"]]))
            )
            st.text("Clarification · " + (item["clarification"] or "None proposed"))
            st.caption("Appears feasible" if item["feasible"] else "Needs further information")
    with st.expander("Quality concerns, assumptions and limitations"):
        for note in answer["quality_concerns"] + answer["limitations"] + ctx["omissions"]:
            st.text(note)
    with st.expander("Validated Gemini output"):
        st.json(answer, expanded=False)


def ai_panel(report: dict) -> None:
    state.setdefault("confirmed", [])
    state.setdefault("deferred", {})
    settings = state.ai_settings
    st.subheader("AI Understanding")
    st.caption(state.status)
    try:
        version = engine.memory_version()
        entries = engine.load_business_memory()
    except (OSError, engine.AIError):
        st.warning(
            "Local memory unavailable. Back up and repair business_memory.json. Session answers still work."
        )
        entries, version = [], None
    dictionary(entries, version)
    background = st.text_area(
        "Tell me about this workbook",
        key=f"background/{state.revision}",
        max_chars=4000,
        placeholder="This workbook contains monthly business performance reports. We want to understand why performance has changed recently.",
    )
    samples = st.checkbox(
        "Include sample values, notes and PivotTable previews", True, key=f"samples/{state.revision}"
    )
    try:
        limit = int(settings["limit"])
        if not 8000 <= limit <= 500000:
            raise ValueError("Set context bytes between 8000 and 500000.")
        ctx = engine.build_ai_context(
            report, background, confirmed=state.confirmed, limit=limit, samples=samples
        )
        relevant = engine.get_relevant_business_definitions(ctx, entries)
        if relevant:
            st.caption("Matching local definitions are suggestions only. Check their business context.")
            with st.expander("Review remembered suggestions"):
                st.json(relevant)
            if st.checkbox("Include remembered suggestions", True, key=f"memory/{state.revision}"):
                ctx = engine.build_ai_context(
                    report, background, relevant, state.confirmed, limit, samples
                )
    except ValueError as exc:
        st.warning(str(exc))
        return
    with st.expander("Exact context for the next Gemini request"):
        st.caption(
            "Original upload, independent of Filter Playground. A validation retry may add error descriptions."
        )
        st.json(ctx, expanded=False)
        st.code(engine.packed(ctx), language="json", wrap_lines=True)
    st.caption(
        "Only send approved data. Review the context for sensitive values. Automatic masking is incomplete."
    )
    cache_key = engine.fingerprint([state.upload_id, ctx, settings])
    result = state.get("ai_result")
    same = bool(result and result["key"] == cache_key)
    run = st.button("Understand Workbook", type="primary", disabled=bool(state.ai_issue) or same)
    force = bool(result) and st.button("Re-analyse Workbook", disabled=bool(state.ai_issue))
    if run or force:
        with st.spinner("Gemini is reviewing workbook metadata and terminology…"):
            answer = run_ai(ctx)
        if answer:
            state.ai_result = {
                "key": cache_key,
                "answer": answer,
                "context": ctx,
                "revision": result["revision"] + 1 if result else 1,
            }
            state.pop("business_context", None)
            state.pop("ai_failure", None)
        else:
            state.ai_failure = state.connection["message"]
        st.rerun()
    if state.get("ai_failure"):
        st.error(state.ai_failure)
    if not result:
        return
    if not same:
        st.info(
            "Showing the last successful analysis. Re-analyse to include changes to context, definitions or settings."
        )
    answer = result["answer"]
    st.subheader("Workbook summary")
    st.caption(
        "Confidence is qualitative. Gemini interpretations remain unconfirmed unless you approve them."
    )
    interpretation(answer["summary"])
    st.text("Likely domain · " + answer["likely_domain"])
    st.text("Likely objective · " + answer["likely_objective"])
    clarifications(result["context"], answer, entries, version)
    show_analysis(answer, result["context"])


if __name__ == "__main__":
    main()
