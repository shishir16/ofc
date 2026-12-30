#!/usr/bin/env python3
"""Export all metadata of a BigQuery dataset to an Excel workbook."""

import argparse
import pandas as pd
from google.cloud import bigquery
from openpyxl.utils import get_column_letter

EXCEL_CELL_LIMIT = 32_000  # Excel's hard limit is 32,767 chars per cell


def build_queries(project: str, dataset: str, region: str) -> dict:
    ds = f"`{project}.{dataset}.INFORMATION_SCHEMA`"
    rg = f"`{project}.region-{region}.INFORMATION_SCHEMA`"
    return {
        "Tables": f"""
            SELECT t.table_name, t.table_type, t.creation_time,
                   o.description, o.labels, o.expiration_timestamp,
                   o.partition_expiration_days, o.require_partition_filter,
                   t.is_insertable_into, t.ddl
            FROM {ds}.TABLES t
            LEFT JOIN (
              SELECT table_name,
                MAX(IF(option_name='description', option_value, NULL)) AS description,
                MAX(IF(option_name='labels', option_value, NULL)) AS labels,
                MAX(IF(option_name='expiration_timestamp', option_value, NULL)) AS expiration_timestamp,
                MAX(IF(option_name='partition_expiration_days', option_value, NULL)) AS partition_expiration_days,
                MAX(IF(option_name='require_partition_filter', option_value, NULL)) AS require_partition_filter
              FROM {ds}.TABLE_OPTIONS GROUP BY table_name
            ) o USING (table_name)
            ORDER BY t.table_type, t.table_name""",
        "Table Storage": f"""
            SELECT table_name, total_rows, total_partitions,
                   ROUND(total_logical_bytes/POW(1024,3), 3)  AS logical_gb,
                   ROUND(active_logical_bytes/POW(1024,3), 3) AS active_logical_gb,
                   ROUND(long_term_logical_bytes/POW(1024,3), 3) AS long_term_logical_gb,
                   ROUND(total_physical_bytes/POW(1024,3), 3) AS physical_gb,
                   storage_last_modified_time
            FROM {rg}.TABLE_STORAGE
            WHERE table_schema = '{dataset}' AND NOT deleted
            ORDER BY total_logical_bytes DESC""",
        "Columns": f"""
            SELECT c.table_name, c.ordinal_position, c.column_name,
                   c.data_type, c.is_nullable, f.description,
                   c.is_partitioning_column, c.clustering_ordinal_position,
                   c.column_default, c.collation_name, c.rounding_mode,
                   c.is_hidden, c.is_system_defined
            FROM {ds}.COLUMNS c
            LEFT JOIN {ds}.COLUMN_FIELD_PATHS f
              ON f.table_name = c.table_name AND f.field_path = c.column_name
            ORDER BY c.table_name, c.ordinal_position""",
        "Nested Fields": f"""
            SELECT table_name, column_name, field_path, data_type, description,
                   collation_name, rounding_mode
            FROM {ds}.COLUMN_FIELD_PATHS
            WHERE field_path != column_name
            ORDER BY table_name, field_path""",
        "Views": f"""
            SELECT table_name AS view_name, view_definition,
                   use_standard_sql
            FROM {ds}.VIEWS ORDER BY table_name""",
        "Materialized Views": f"""
            SELECT table_name, last_refresh_time, refresh_watermark,
                   last_refresh_status
            FROM {ds}.MATERIALIZED_VIEWS ORDER BY table_name""",
        "Partitions": f"""
            SELECT table_name, partition_id, total_rows,
                   ROUND(total_logical_bytes/POW(1024,2), 2) AS logical_mb,
                   last_modified_time, storage_tier
            FROM {ds}.PARTITIONS ORDER BY table_name, partition_id""",
        "Search Indexes": f"""
            SELECT index_name, table_name, index_status, creation_time,
                   last_modification_time, coverage_percentage,
                   unindexed_row_count, total_logical_bytes,
                   analyzer, ddl
            FROM {ds}.SEARCH_INDEXES ORDER BY table_name, index_name""",
        "Search Index Columns": f"""
            SELECT index_name, table_name, index_column_name, index_field_path
            FROM {ds}.SEARCH_INDEX_COLUMNS ORDER BY table_name, index_name""",
        "Vector Indexes": f"""
            SELECT index_name, table_name, index_status, creation_time,
                   last_modification_time, coverage_percentage, ddl
            FROM {ds}.VECTOR_INDEXES ORDER BY table_name, index_name""",
        "Constraints": f"""
            SELECT tc.table_name, tc.constraint_name, tc.constraint_type,
                   tc.enforced, k.column_name, k.ordinal_position,
                   k.position_in_unique_constraint
            FROM {ds}.TABLE_CONSTRAINTS tc
            LEFT JOIN {ds}.KEY_COLUMN_USAGE k
              USING (constraint_catalog, constraint_schema, constraint_name)
            ORDER BY tc.table_name, tc.constraint_name, k.ordinal_position""",
        "Routines": f"""
            SELECT routine_name, routine_type, data_type AS return_type,
                   routine_language, creation_time, last_altered,
                   routine_definition, ddl
            FROM {ds}.ROUTINES ORDER BY routine_type, routine_name""",
        "Routine Parameters": f"""
            SELECT specific_name AS routine_name, ordinal_position,
                   parameter_name, parameter_mode, data_type
            FROM {ds}.PARAMETERS ORDER BY specific_name, ordinal_position""",
    }


def clean_for_excel(df: pd.DataFrame) -> pd.DataFrame:
    for col in df.columns:
        if pd.api.types.is_datetime64tz_dtype(df[col]):
            df[col] = df[col].dt.tz_localize(None)  # Excel rejects tz-aware dates
        elif df[col].dtype == object:
            df[col] = df[col].apply(
                lambda v: v if not isinstance(v, str) or len(v) <= EXCEL_CELL_LIMIT
                else v[:EXCEL_CELL_LIMIT] + " ...[truncated]"
            ).apply(lambda v: str(v) if isinstance(v, (list, dict)) else v)
    return df


def style_sheet(ws, df: pd.DataFrame) -> None:
    ws.freeze_panes = "A2"
    if len(df.columns):
        ws.auto_filter.ref = ws.dimensions
    for i, col in enumerate(df.columns, start=1):
        sample = df[col].astype(str).head(200).map(len).max() if len(df) else 0
        ws.column_dimensions[get_column_letter(i)].width = min(max(len(col), sample or 0) + 2, 60)


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--project", required=True)
    ap.add_argument("--dataset", required=True)
    ap.add_argument("--output", default=None)
    ap.add_argument("--skip-partitions", action="store_true",
                    help="Skip the per-partition sheet (can be very large)")
    args = ap.parse_args()

    client = bigquery.Client(project=args.project)
    ds_obj = client.get_dataset(f"{args.project}.{args.dataset}")
    region = ds_obj.location.lower()
    output = args.output or f"{args.project}_{args.dataset}_metadata.xlsx"

    summary = pd.DataFrame([
        ("Project", args.project), ("Dataset", args.dataset),
        ("Location", ds_obj.location), ("Description", ds_obj.description),
        ("Labels", str(ds_obj.labels)), ("Created", ds_obj.created),
        ("Last modified", ds_obj.modified),
        ("Default table expiration (ms)", ds_obj.default_table_expiration_ms),
        ("Default partition expiration (ms)", ds_obj.default_partition_expiration_ms),
        ("Default collation", ds_obj.default_rounding_mode and ds_obj.default_collation),
        ("Storage billing model", getattr(ds_obj, "storage_billing_model", None)),
        ("Access entries", "; ".join(
            f"{e.role}:{e.entity_type}:{e.entity_id}" for e in ds_obj.access_entries)),
    ], columns=["Property", "Value"])

    sheets = {"Dataset Summary": summary}
    for name, sql in build_queries(args.project, args.dataset, region).items():
        if name == "Partitions" and args.skip_partitions:
            continue
        try:
            sheets[name] = client.query(sql).to_dataframe()
            print(f"  {name}: {len(sheets[name])} rows")
        except Exception as exc:  # view unavailable, no permission, etc.
            print(f"  {name}: skipped ({str(exc).splitlines()[0][:120]})")
            sheets[name] = pd.DataFrame({"note": [f"Not available: {exc}"[:500]]})

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for name, df in sheets.items():
            df = clean_for_excel(df.copy())
            df.to_excel(writer, sheet_name=name[:31], index=False)
            style_sheet(writer.sheets[name[:31]], df)

    print(f"\nWrote {output}")


if __name__ == "__main__":
    main()