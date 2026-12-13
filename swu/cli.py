"""Command-line workflows for offline personal deck analysis."""

import argparse
from dataclasses import asdict
import json
from pathlib import Path
import sqlite3
import sys

from .analysis.statistics import summarize_snapshot
from .analysis.meta import compare_snapshot_to_hri, import_hri_csv, list_hri_benchmarks, list_hri_metas
from .analysis.storage import import_karabast, list_snapshots
from .reporting import export_analysis_csv, export_hri_comparison_csv


def _add_database_arguments(parser):
    parser.add_argument("--database", type=Path, help="Analysis database path (default: per-user analysis.sqlite3)")


def _add_filter_arguments(parser):
    parser.add_argument("--leader", action="append", help="Filter by exact leader name; repeat for alternatives")
    parser.add_argument("--base", action="append", help="Filter by exact base identity; repeat for alternatives")
    parser.add_argument("--aspect", action="append", help="Filter by a resolved leader/base aspect; repeat for alternatives")
    parser.add_argument("--card-database", type=Path, help="Optional card catalog path for revalidating corrections")


def _filters_from_args(args):
    filters = {}
    for field in ("leader", "base", "aspect"):
        values = getattr(args, field)
        if values:
            filters[field] = values
    return filters


def _parser():
    parser = argparse.ArgumentParser(description="Import and analyze personal SWU deck snapshots offline.")
    commands = parser.add_subparsers(dest="command", required=True)

    import_parser = commands.add_parser("import-karabast", help="Validate and save one Karabast opponent-stat CSV")
    _add_database_arguments(import_parser)
    import_parser.add_argument("--file", type=Path, required=True, help="User-selected opponent-stat CSV")
    import_parser.add_argument("--deck", required=True, help="User-supplied deck identity")
    import_parser.add_argument("--observed-at", help="Optional user-supplied ISO date or datetime")
    import_parser.add_argument("--encoding", default="utf-8-sig", help="CSV encoding (default: utf-8-sig)")
    import_parser.add_argument("--card-database", type=Path, help="Optional local card_catalog.sqlite3 path")
    import_parser.add_argument(
        "--confirm-disjoint", action="store_true",
        help="Record that this snapshot is asserted disjoint from other snapshots for this deck",
    )

    list_parser = commands.add_parser("list-snapshots", help="List saved snapshots and their provenance")
    _add_database_arguments(list_parser)
    list_parser.add_argument("--deck", help="Limit the list to one user-supplied deck identity")

    hri_parser = commands.add_parser("import-hri", help="Import an HRI weekly matchup CSV and optional lookup files")
    _add_database_arguments(hri_parser)
    hri_parser.add_argument("--file", type=Path, required=True, help="archetype_matchup_pair_stats.csv")
    hri_parser.add_argument("--cards-file", type=Path, help="Optional archetype_cards.csv for exact ID mapping")
    hri_parser.add_argument("--metas-file", type=Path, help="Optional metas.csv for period and format metadata")
    hri_parser.add_argument("--manifest-file", type=Path, help="Optional HRI manifest.json for generation/count checks")
    hri_parser.add_argument("--population", help="Optional clarification of the HRI population represented")

    list_hri_parser = commands.add_parser("list-hri", help="List imported HRI benchmark datasets")
    _add_database_arguments(list_hri_parser)

    list_hri_metas_parser = commands.add_parser(
        "list-hri-metas", help="List available HRI meta IDs, formats, and periods"
    )
    _add_database_arguments(list_hri_metas_parser)
    list_hri_metas_parser.add_argument("--benchmark-id", type=int, required=True)

    compare_parser = commands.add_parser("compare-hri", help="Compare one personal snapshot with one HRI meta period")
    _add_database_arguments(compare_parser)
    compare_parser.add_argument("--snapshot-id", type=int, required=True)
    compare_parser.add_argument("--benchmark-id", type=int, required=True)
    compare_parser.add_argument("--meta-id", required=True, help="HRI meta ID from metas.csv")
    compare_parser.add_argument("--personal-leader", help="Exact leader identity of your deck")
    compare_parser.add_argument("--personal-base", help="Exact base identity of your deck")
    compare_parser.add_argument("--personal-format", help="Explicit personal deck format, e.g. premier")
    compare_parser.add_argument("--output", type=Path, help="Optional side-by-side CSV report path")

    analyze_parser = commands.add_parser("analyze-snapshot", help="Summarize exactly one saved snapshot")
    _add_database_arguments(analyze_parser)
    _add_filter_arguments(analyze_parser)
    analyze_parser.add_argument("--snapshot-id", type=int, required=True)

    export_parser = commands.add_parser("export-snapshot", help="Export one snapshot summary table to CSV")
    _add_database_arguments(export_parser)
    _add_filter_arguments(export_parser)
    export_parser.add_argument("--snapshot-id", type=int, required=True)
    export_parser.add_argument(
        "--table",
        choices=("totals", "by-leader", "by-base", "by-aspect", "opponent-frequency"),
        default="opponent-frequency",
    )
    export_parser.add_argument("--output", type=Path, required=True, help="Destination CSV path")
    return parser


def main(argv=None):
    args = _parser().parse_args(argv)
    try:
        if args.command == "import-karabast":
            result = import_karabast(
                args.file,
                args.deck,
                observed_at=args.observed_at,
                database_path=args.database,
                card_database_path=args.card_database,
                encoding=args.encoding,
                confirm_disjoint=args.confirm_disjoint,
            )
            print(json.dumps(asdict(result), ensure_ascii=False, indent=2))
        elif args.command == "list-snapshots":
            snapshots = list_snapshots(args.database, deck_id=args.deck)
            print(json.dumps(snapshots, ensure_ascii=False, indent=2))
        elif args.command == "import-hri":
            result = import_hri_csv(
                args.file,
                cards_path=args.cards_file,
                metas_path=args.metas_file,
                manifest_path=args.manifest_file,
                database_path=args.database,
                population=args.population or None,
            )
            print(json.dumps(result.as_dict(), ensure_ascii=False, indent=2))
        elif args.command == "list-hri":
            print(json.dumps(list_hri_benchmarks(args.database), ensure_ascii=False, indent=2))
        elif args.command == "list-hri-metas":
            print(json.dumps(list_hri_metas(args.benchmark_id, args.database), ensure_ascii=False, indent=2))
        elif args.command == "compare-hri":
            result = compare_snapshot_to_hri(
                args.snapshot_id,
                args.benchmark_id,
                args.meta_id,
                personal_leader=args.personal_leader,
                personal_base=args.personal_base,
                personal_format=args.personal_format,
                database_path=args.database,
            )
            print(json.dumps(result.as_dict(), ensure_ascii=False, indent=2))
            if args.output:
                output_path = export_hri_comparison_csv(result, args.output)
                print(f"Exported HRI side-by-side report to {output_path}", file=sys.stderr)
        else:
            result = summarize_snapshot(
                args.snapshot_id,
                filters=_filters_from_args(args),
                database_path=args.database,
                card_database_path=args.card_database,
            )
            if args.command == "analyze-snapshot":
                print(json.dumps(result.as_dict(), ensure_ascii=False, indent=2))
            elif args.command == "export-snapshot":
                output_path = export_analysis_csv(result, args.output, table=args.table)
                print(f"Exported {args.table} for snapshot {args.snapshot_id} to {output_path}")
            else:
                raise ValueError(f"Unsupported command: {args.command}")
        return 0
    except (ValueError, KeyError, OSError, sqlite3.Error) as error:
        print(f"Error: {error}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())