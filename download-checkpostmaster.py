"""Export public.checkpostmaster from the nhit database to a CSV file."""

from pathlib import Path

import psycopg2

from db_config import get_db_connection_kwargs


DATABASE_NAME = "nhit"
OUTPUT_FILE = Path(__file__).resolve().with_name("checkpostmaster.csv")
TEMP_OUTPUT_FILE = OUTPUT_FILE.with_suffix(".csv.tmp")
QUERY = '''
    SELECT "Unique Vehicle Number", weight, "vehicle class"
    FROM public.checkpostmaster
'''
COPY_QUERY = f"COPY ({QUERY}) TO STDOUT WITH (FORMAT CSV, HEADER TRUE, ENCODING 'UTF8')"


def export_checkpostmaster_to_csv() -> Path:
    """Export all rows while reusing the .env connection details."""
    connection_options = get_db_connection_kwargs()
    connection_options["database"] = DATABASE_NAME
    connection_options["connect_timeout"] = 15
    connection_options["options"] = "-c lock_timeout=30000"
    connection = psycopg2.connect(**connection_options)

    try:
        with connection.cursor() as cursor:
            with TEMP_OUTPUT_FILE.open("w", encoding="utf-8-sig", newline="") as csv_file:
                cursor.copy_expert(COPY_QUERY, csv_file)

        TEMP_OUTPUT_FILE.replace(OUTPUT_FILE)
    except BaseException:
        TEMP_OUTPUT_FILE.unlink(missing_ok=True)
        raise
    finally:
        connection.close()

    print(f"Exported table data to: {OUTPUT_FILE}")
    return OUTPUT_FILE


if __name__ == "__main__":
    try:
        export_checkpostmaster_to_csv()
    except (RuntimeError, psycopg2.Error, OSError) as exc:
        print(f"Checkpostmaster export failed: {exc}")
        raise SystemExit(1) from exc
