import io
import subprocess
import unittest
from unittest import mock

import smoke_test_desktop_backend as smoke


class FakeProcess:
    pid = 48127

    def __init__(self, exit_on_terminate=False):
        self.returncode = None
        self.exit_on_terminate = exit_on_terminate
        self.terminate_calls = 0
        self.kill_calls = 0
        self.wait_calls = []
        self.stdin = None
        self.stdout = None
        self.stderr = None

    def poll(self):
        return self.returncode

    def terminate(self):
        self.terminate_calls += 1
        if self.exit_on_terminate:
            self.returncode = 0

    def kill(self):
        self.kill_calls += 1
        self.returncode = -9

    def wait(self, timeout=None):
        self.wait_calls.append(timeout)
        if self.returncode is None:
            raise subprocess.TimeoutExpired("fake-backend", timeout)
        return self.returncode


class SmokeBackendCleanupTests(unittest.TestCase):
    def test_graceful_shutdown_waits_for_backend_exit(self):
        process = FakeProcess()
        process.stdout = io.BytesIO()
        process.stderr = io.BytesIO()

        def graceful_shutdown(_port, _token):
            process.returncode = 0
            return True

        with mock.patch.object(smoke, "request_graceful_shutdown", graceful_shutdown):
            smoke.stop_backend(process, 54321, "test-token")

        self.assertEqual(process.returncode, 0)
        self.assertEqual(process.terminate_calls, 0)
        self.assertEqual(process.wait_calls, [20, 10])
        self.assertTrue(process.stdout.closed)
        self.assertTrue(process.stderr.closed)

    def test_failure_path_terminates_and_waits(self):
        process = FakeProcess(exit_on_terminate=True)
        with mock.patch.object(smoke, "request_graceful_shutdown", return_value=False):
            smoke.stop_backend(process, 54321, "test-token")

        self.assertEqual(process.terminate_calls, 1)
        self.assertEqual(process.kill_calls, 0)
        self.assertEqual(process.wait_calls, [5, 10])

    def test_kill_is_final_fallback_after_terminate_timeout(self):
        process = FakeProcess()
        with mock.patch.object(smoke, "request_graceful_shutdown", return_value=False):
            smoke.stop_backend(
                process,
                54321,
                "test-token",
                terminate_timeout=0,
                kill_timeout=1,
            )

        self.assertEqual(process.terminate_calls, 1)
        self.assertEqual(process.kill_calls, 1)
        self.assertIsNotNone(process.poll())
        self.assertEqual(process.wait_calls, [0, 1, 1])

    def test_windows_fallback_targets_the_entire_process_tree(self):
        process = FakeProcess()
        calls = []

        def taskkill(command, **_kwargs):
            calls.append(command)
            process.returncode = 0

        with (
            mock.patch.object(smoke.os, "name", "nt"),
            mock.patch.object(smoke, "request_graceful_shutdown", return_value=False),
            mock.patch.object(smoke.subprocess, "run", side_effect=taskkill),
        ):
            smoke.stop_backend(process, 54321, "test-token")

        self.assertEqual(calls, [["taskkill", "/PID", str(process.pid), "/T"]])
        self.assertEqual(process.wait_calls, [5, 10])

    def test_cleanup_failure_does_not_replace_smoke_failure(self):
        process = FakeProcess()
        with mock.patch.object(
            smoke,
            "stop_backend",
            side_effect=RuntimeError("cleanup issue"),
        ):
            with self.assertRaisesRegex(ValueError, "original smoke failure") as caught:
                with smoke.backend_cleanup(process, 54321, "test-token"):
                    raise ValueError("original smoke failure")

        self.assertTrue(
            any("cleanup issue" in note for note in getattr(caught.exception, "__notes__", []))
        )


if __name__ == "__main__":
    unittest.main()
