
import json
import uuid

from datetime import datetime, timezone

from app.models.database import get_connection


def current_timestamp():
    return datetime.now(timezone.utc).isoformat()



def create_job(
    original_sample_filename,
    original_manuscript_filename,
    sample_path,
    manuscript_path,
    template_id=None,
    template_profile=None,
):
    """Create a formatting job using a new or saved publisher template."""

    job_id = uuid.uuid4().hex
    timestamp = current_timestamp()

    serialized_profile = (
        json.dumps(template_profile, ensure_ascii=False)
        if template_profile is not None
        else None
    )

    with get_connection() as connection:
        connection.execute(
            """
            INSERT INTO jobs (
                job_id,
                original_sample_filename,
                original_manuscript_filename,
                sample_path,
                manuscript_path,
                template_id,
                template_profile,
                status,
                created_at,
                updated_at
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                job_id,
                original_sample_filename,
                original_manuscript_filename,
                sample_path,
                manuscript_path,
                template_id,
                serialized_profile,
                "uploaded",
                timestamp,
                timestamp,
            ),
        )

    return get_job(job_id)



def get_job(job_id):
    """Retrieve a job by its ID."""

    with get_connection() as connection:
        row = connection.execute(
            "SELECT * FROM jobs WHERE job_id = ?",
            (job_id,),
        ).fetchone()

    return dict(row) if row else None


def update_job(job_id, **updates):
    """Update permitted job fields."""

    allowed_fields = {
        "status",
        "template_profile",
        "manuscript_analysis",
        "formatting_report",
        "output_path",
        "preview_path",
        "error_message",
    }

    invalid_fields = set(updates) - allowed_fields

    if invalid_fields:
        raise ValueError(
            f"Unsupported job fields: {sorted(invalid_fields)}"
        )

    if not updates:
        return get_job(job_id)

    serialized_updates = {}

    for field, value in updates.items():
        if field in {
            "template_profile",
            "manuscript_analysis",
            "formatting_report",
        } and value is not None:
            value = json.dumps(value, ensure_ascii=False)

        serialized_updates[field] = value

    serialized_updates["updated_at"] = current_timestamp()

    assignments = ", ".join(
        f"{field} = ?" for field in serialized_updates
    )

    values = list(serialized_updates.values())
    values.append(job_id)

    with get_connection() as connection:
        cursor = connection.execute(
            f"""
            UPDATE jobs
            SET {assignments}
            WHERE job_id = ?
            """,
            values,
        )

        if cursor.rowcount == 0:
            return None

    return get_job(job_id)


def delete_job_record(job_id):
    """Delete a job record. Does not delete uploaded or output files."""

    with get_connection() as connection:
        cursor = connection.execute(
            "DELETE FROM jobs WHERE job_id = ?",
            (job_id,),
        )

    return cursor.rowcount > 0
