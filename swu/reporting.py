"""Dialog-free report directory and full/meta report orchestration."""

from pathlib import Path


def generate_reports(
    data,
    output_root,
    filename_stem,
    plotter,
    selected_leaders=None,
    highlighted_full=None,
    include_full=True,
):
    """Run the supplied plotter for full and, when selected, meta data."""
    report_root = Path(output_root) / filename_stem
    full_dir = report_root / "full_report"
    meta_dir = report_root / "meta_report"
    if include_full:
        plotter(data, str(full_dir), prefix="Full Dataset: ", filename_stem=filename_stem,
                highlighted=highlighted_full)
    if selected_leaders:
        selected = set(selected_leaders)
        if hasattr(data, "columns"):
            meta_data = data[data["LeaderNorm"].isin(selected)]
        else:
            meta_data = [row for row in data if row.get("LeaderNorm") in selected]
        plotter(meta_data, str(meta_dir), prefix="Meta: ", filename_stem=filename_stem,
                highlighted=selected_leaders)
    return {"full": str(full_dir), "meta": str(meta_dir)}