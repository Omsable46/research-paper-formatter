
import json
import uuid
import hashlib

from datetime import datetime, timezone
from pathlib import Path

from app.models.database import get_connection


PROJECT_ROOT = Path(__file__).resolve().parents[3]
TEMPLATE_DIR = PROJECT_ROOT / "storage" / "templates"


def timestamp():
    return datetime.now(timezone.utc).isoformat()


def register_template(
    publisher_name,
    template_name,
    description,
    original_filename,
    file_bytes,
    profile,
):
    TEMPLATE_DIR.mkdir(parents=True, exist_ok=True)

    digest = hashlib.sha256(file_bytes).hexdigest()

    with get_connection() as connection:
        existing = connection.execute(
            "SELECT template_id FROM publisher_templates "
            "WHERE file_sha256 = ?",
            (digest,),
        ).fetchone()

        if existing:
            raise ValueError(
                "This exact template file is already registered."
            )

        template_id = uuid.uuid4().hex
        filename = f"{template_id}.docx"
        destination = TEMPLATE_DIR / filename

        destination.write_bytes(file_bytes)

        now = timestamp()

        try:
            connection.execute(
                """
                INSERT INTO publisher_templates (
                    template_id,
                    publisher_name,
                    template_name,
                    description,
                    original_filename,
                    template_path,
                    file_sha256,
                    profile_json,
                    analysis_status,
                    support_status,
                    created_at,
                    updated_at
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    template_id,
                    publisher_name.strip(),
                    template_name.strip(),
                    description.strip() if description else None,
                    original_filename,
                    str(destination.resolve()),
                    digest,
                    json.dumps(profile, ensure_ascii=False),
                    "completed",
                    "untested",
                    now,
                    now,
                ),
            )
            connection.commit()

        except Exception:
            destination.unlink(missing_ok=True)
            raise

    return get_template(template_id)


def list_templates(search=None):
    query = """
        SELECT template_id, publisher_name, template_name,
               description, original_filename, analysis_status,
               support_status, created_at, updated_at
        FROM publisher_templates
    """

    parameters = []

    if search and search.strip():
        query += """
            WHERE publisher_name LIKE ?
               OR template_name LIKE ?
               OR description LIKE ?
        """
        term = f"%{search.strip()}%"
        parameters = [term, term, term]

    query += " ORDER BY publisher_name, template_name"

    with get_connection() as connection:
        rows = connection.execute(query, parameters).fetchall()

    return [dict(row) for row in rows]


def get_template(template_id):
    with get_connection() as connection:
        row = connection.execute(
            "SELECT * FROM publisher_templates WHERE template_id = ?",
            (template_id,),
        ).fetchone()

    if not row:
        return None

    result = dict(row)

    try:
        result["profile"] = json.loads(result.pop("profile_json") or "{}")
    except json.JSONDecodeError:
        result["profile"] = {}

    return result

