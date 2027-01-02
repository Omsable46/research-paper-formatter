
import sqlite3
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[3]
STORAGE_DIR = PROJECT_ROOT / "storage"
DATABASE_PATH = STORAGE_DIR / "research_paper_formatter.db"


def get_connection():
    STORAGE_DIR.mkdir(parents=True, exist_ok=True)

    connection = sqlite3.connect(DATABASE_PATH)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    return connection


def init_db():
    """Create tables and safely migrate existing databases."""

    with get_connection() as connection:
        connection.execute("""
            CREATE TABLE IF NOT EXISTS jobs (
                job_id TEXT PRIMARY KEY,
                original_sample_filename TEXT NOT NULL,
                original_manuscript_filename TEXT NOT NULL,
                sample_path TEXT NOT NULL,
                manuscript_path TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'uploaded',
                template_profile TEXT,
                manuscript_analysis TEXT,
                formatting_report TEXT,
                output_path TEXT,
                preview_path TEXT,
                error_message TEXT,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
        """)

        connection.execute("""
            CREATE TABLE IF NOT EXISTS publisher_templates (
                template_id TEXT PRIMARY KEY,
                publisher_name TEXT NOT NULL,
                template_name TEXT NOT NULL,
                description TEXT,
                original_filename TEXT NOT NULL,
                template_path TEXT NOT NULL,
                file_sha256 TEXT NOT NULL UNIQUE,
                profile_json TEXT,
                analysis_status TEXT NOT NULL DEFAULT 'completed',
                support_status TEXT NOT NULL DEFAULT 'untested',
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
        """)

        # Safe migration for existing jobs databases.
        job_columns = {
            row["name"]
            for row in connection.execute(
                "PRAGMA table_info(jobs)"
            ).fetchall()
        }

        if "template_id" not in job_columns:
            connection.execute(
                "ALTER TABLE jobs ADD COLUMN template_id TEXT"
            )

        connection.execute("""
            CREATE INDEX IF NOT EXISTS
            idx_publisher_templates_name
            ON publisher_templates(template_name)
        """)

        connection.execute("""
            CREATE INDEX IF NOT EXISTS
            idx_publisher_templates_publisher
            ON publisher_templates(publisher_name)
        """)

        connection.commit()


if __name__ == "__main__":
    init_db()
    print("Database initialized successfully.")
    print(f"Database location: {DATABASE_PATH}")
