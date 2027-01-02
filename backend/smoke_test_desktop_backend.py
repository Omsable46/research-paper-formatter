"""Windows-runner smoke test for the packaged FastAPI sidecar."""

from __future__ import annotations

import json
import io
import os
import socket
import subprocess
import tempfile
import time
import urllib.error
import urllib.request
from contextlib import contextmanager
from pathlib import Path
from typing import Iterator


def request_graceful_shutdown(port: int, token: str, timeout: float = 5) -> bool:
    """Ask the authenticated desktop-only route to stop Uvicorn cleanly."""
    request = urllib.request.Request(
        f"http://127.0.0.1:{port}/__desktop/shutdown",
        data=b"",
        headers={"X-RPF-Session": token},
        method="POST",
    )
    try:
        with urllib.request.urlopen(request, timeout=timeout) as response:
            return 200 <= response.status < 300
    except urllib.error.HTTPError as error:
        error.close()
        return False
    except (OSError, urllib.error.URLError, TimeoutError):
        return False


def _terminate_process_tree(process: subprocess.Popen, force: bool = False) -> None:
    if os.name == "nt":
        command = ["taskkill", "/PID", str(process.pid), "/T"]
        if force:
            command.append("/F")
        subprocess.run(
            command,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            check=False,
            timeout=10,
        )
    elif process.poll() is None:
        process.terminate()


def _force_stop_process_tree(process: subprocess.Popen) -> None:
    """Kill a PyInstaller bootloader and its child if graceful exit failed."""
    if os.name == "nt" and process.poll() is None:
        try:
            _terminate_process_tree(process, force=True)
        except (OSError, subprocess.TimeoutExpired):
            pass

    if process.poll() is None:
        process.kill()


def _close_parent_streams(process: subprocess.Popen) -> None:
    for stream_name in ("stdin", "stdout", "stderr"):
        stream = getattr(process, stream_name, None)
        if stream is not None:
            try:
                stream.close()
            except OSError:
                pass


def stop_backend(
    process: subprocess.Popen,
    port: int,
    token: str,
    graceful_timeout: float = 20,
    terminate_timeout: float = 5,
    kill_timeout: float = 10,
) -> None:
    """Stop the sidecar, confirm its exit, and escalate without leaving children."""
    if process.poll() is None and request_graceful_shutdown(port, token):
        try:
            process.wait(timeout=graceful_timeout)
        except subprocess.TimeoutExpired:
            pass

    if process.poll() is None:
        try:
            _terminate_process_tree(process)
        except OSError:
            if process.poll() is None:
                raise

        try:
            process.wait(timeout=terminate_timeout)
        except subprocess.TimeoutExpired:
            _force_stop_process_tree(process)
            process.wait(timeout=kill_timeout)

    if process.poll() is None:
        raise RuntimeError("Packaged backend is still running after shutdown escalation.")

    # wait() is intentional even when poll() already observed exit: it reaps the
    # direct child and confirms the process handle is no longer active.
    process.wait(timeout=kill_timeout)
    _close_parent_streams(process)


@contextmanager
def backend_cleanup(process: subprocess.Popen, port: int, token: str) -> Iterator[None]:
    """Always stop the sidecar; retain the smoke-test exception if cleanup fails."""
    smoke_error = None
    try:
        yield
    except BaseException as error:
        smoke_error = error
        raise
    finally:
        try:
            stop_backend(process, port, token)
        except BaseException as cleanup_error:
            if smoke_error is None:
                raise
            smoke_error.add_note(f"Backend cleanup also failed: {cleanup_error!r}")


def main() -> None:
    if os.name != "nt":
        raise SystemExit("This packaged-sidecar smoke test runs on Windows.")
    executable = (
        Path(__file__).resolve().parent
        / ".desktop-build"
        / "dist"
        / "rpf-backend.exe"
    )
    if not executable.is_file():
        raise SystemExit(f"Packaged backend was not found: {executable}")

    with socket.socket() as port_socket:
        port_socket.bind(("127.0.0.1", 0))
        port = port_socket.getsockname()[1]

    token = "desktop-smoke-test-token"
    with tempfile.TemporaryDirectory(prefix="rpf-sidecar-smoke-") as data_dir:
        environment = os.environ.copy()
        environment["RPF_SESSION_TOKEN"] = token
        environment["RPF_LOG_DIR"] = str(Path(data_dir) / "logs")
        process = subprocess.Popen(
            [
                str(executable),
                "--host", "127.0.0.1",
                "--port", str(port),
                "--data-dir", data_dir,
                "--mode", "installed",
            ],
            env=environment,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        with backend_cleanup(process, port, token):
            from docx import Document

            health_url = f"http://127.0.0.1:{port}/health"
            for _ in range(60):
                if process.poll() is not None:
                    raise RuntimeError(f"Backend exited with code {process.returncode}.")
                try:
                    with urllib.request.urlopen(health_url, timeout=1) as response:
                        if response.status == 200:
                            break
                except (urllib.error.URLError, TimeoutError):
                    time.sleep(0.5)
            else:
                raise RuntimeError("Backend health check timed out.")

            protected_url = f"http://127.0.0.1:{port}/api/templates"
            try:
                urllib.request.urlopen(protected_url, timeout=2)
            except urllib.error.HTTPError as error:
                try:
                    if error.code != 401:
                        raise
                finally:
                    error.close()
            else:
                raise RuntimeError("Protected API accepted a request without its token.")

            request = urllib.request.Request(
                protected_url,
                headers={"X-RPF-Session": token},
            )
            with urllib.request.urlopen(request, timeout=2) as response:
                payload = json.loads(response.read())
                if response.status != 200 or payload.get("status") != "success":
                    raise RuntimeError("Token-authenticated API check failed.")

            def make_docx(path: Path, title: str, unique_text: str) -> None:
                document = Document()
                document.add_heading(title, 0)
                document.add_heading("Abstract", level=1)
                document.add_paragraph(unique_text)
                document.add_heading("Introduction", level=1)
                document.add_paragraph("Generated local smoke-test content.")
                table = document.add_table(rows=1, cols=2)
                table.cell(0, 0).text = "Measure"
                table.cell(0, 1).text = "Value"
                document.add_heading("References", level=1)
                document.add_paragraph("Generated fixture; no external citation.")
                document.save(path)

            sample_path = Path(data_dir) / "generated-template.docx"
            manuscript_path = Path(data_dir) / "generated-manuscript.docx"
            preserved_text = "Synthetic manuscript content preservation check 8742."
            make_docx(sample_path, "Generated Publisher Sample", "Sample abstract.")
            make_docx(manuscript_path, "Generated Manuscript", preserved_text)
            boundary = "----RPF" + str(time.time_ns())
            multipart = bytearray()
            for field, filename, file_path in (
                ("journal_sample", "sample.docx", sample_path),
                ("manuscript", "manuscript.docx", manuscript_path),
            ):
                multipart.extend(
                    f"--{boundary}\r\nContent-Disposition: form-data; name=\"{field}\"; filename=\"{filename}\"\r\n".encode()
                )
                multipart.extend(
                    b"Content-Type: application/vnd.openxmlformats-officedocument.wordprocessingml.document\r\n\r\n"
                )
                multipart.extend(file_path.read_bytes())
                multipart.extend(b"\r\n")
            multipart.extend(f"--{boundary}--\r\n".encode())
            upload_request = urllib.request.Request(
                f"http://127.0.0.1:{port}/api/upload",
                data=bytes(multipart),
                headers={
                    "Content-Type": f"multipart/form-data; boundary={boundary}",
                    "X-RPF-Session": token,
                },
                method="POST",
            )
            with urllib.request.urlopen(upload_request, timeout=30) as response:
                job_id = json.loads(response.read())["job_id"]

            def post_json(path: str, timeout: int = 240) -> dict:
                request = urllib.request.Request(
                    f"http://127.0.0.1:{port}{path}",
                    data=b"",
                    headers={"X-RPF-Session": token},
                    method="POST",
                )
                with urllib.request.urlopen(request, timeout=timeout) as response:
                    return json.loads(response.read())

            analysed = post_json(f"/api/jobs/{job_id}/analyse")
            if analysed.get("job_status") != "analysed":
                raise RuntimeError("Generated-document analysis did not complete.")
            formatted = post_json(f"/api/jobs/{job_id}/format")
            if formatted.get("job_status") != "formatted":
                raise RuntimeError("Generated-document formatting did not complete.")

            download_request = urllib.request.Request(
                f"http://127.0.0.1:{port}/api/jobs/{job_id}/download",
                headers={"X-RPF-Session": token},
            )
            with urllib.request.urlopen(download_request, timeout=30) as response:
                generated = Document(io.BytesIO(response.read()))
            generated_text = "\n".join(paragraph.text for paragraph in generated.paragraphs)
            if preserved_text not in generated_text:
                raise RuntimeError("Formatted DOCX did not preserve the generated manuscript text.")

            report_request = urllib.request.Request(
                f"http://127.0.0.1:{port}/api/jobs/{job_id}/report",
                headers={"X-RPF-Session": token},
            )
            with urllib.request.urlopen(report_request, timeout=30) as response:
                if json.loads(response.read()).get("job_status") != "formatted":
                    raise RuntimeError("Formatted job report was not available.")

            preview_request = urllib.request.Request(
                f"http://127.0.0.1:{port}/api/jobs/{job_id}/preview",
                headers={"X-RPF-Session": token},
            )
            with urllib.request.urlopen(preview_request, timeout=90) as response:
                if response.headers.get_content_type() != "application/pdf":
                    raise RuntimeError("Preview endpoint did not return a PDF.")
                if not response.read(5).startswith(b"%PDF-"):
                    raise RuntimeError("Preview endpoint returned an invalid PDF header.")

            expected_db = Path(data_dir) / "research_paper_formatter.db"
            if not expected_db.is_file():
                raise RuntimeError("SQLite was not initialized in the isolated data directory.")
    print(
        "Packaged sidecar workflow passed: health, session auth, isolated SQLite, "
        "upload, analysis, format, DOCX download/content, report, and PDF preview."
    )


if __name__ == "__main__":
    main()
