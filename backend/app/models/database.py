
import sqlite3
from pathlib import Path

# Project root: research-paper-formatter/
PROJECT_ROOT = Path(__file__).resolve().parents[3]

STORAGE_DIR = PROJECT_ROOT / "storage"
DATABASE_PATH = STORAGE_DIR / "research_paper_formatter.db"


def get_connection():
    """Create and return a SQLite database connection."""

    STORAGE_DIR.mkdir(parents=True, exist_ok=True)

    connection = sqlite3.connect(DATABASE_PATH)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")

    return connection


def init_db():
    """Create the jobs table if it does not already exist."""

    with get_connection() as connection:
        connection.execute(
            """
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
            """
        )

        connection.commit()


if __name__ == "__main__":
    init_db()
    print("Database initialized successfully.")
    print(f"Database location: {DATABASE_PATH}")
