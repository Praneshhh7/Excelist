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
    for key in ("report", "views", "upload_id", "inspection_error"):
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
    overview_tab, details = st.tabs(["Overview", "Technical Details"])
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
    if not all(hasattr(engine, name) for name in ("diagnostics", "inspect_csv", "experiment")):
        st.error(
            "Incomplete or outdated engine.py. Save the complete matching file beside app.py and restart Streamlit."
        )
        return
    upload, ready = sidebar()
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
    summary, explore, test, technical = st.tabs(
        ["Overview", "Pivot Explorer", "Filter Playground", "Technical Details"]
    )
    with summary:
        overview(report, prefix)
    for tab, render in ((explore, explorer), (test, playground)):
        with tab:
            if report["pivots"]:
                render(report, data, prefix)
            else:
                st.info("No native PivotTables available.")
    with technical:
        with st.expander("Workbook context for AI"):
            st.caption("Original workbook snapshot. No data is sent to an AI service.")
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


if __name__ == "__main__":
    main()
