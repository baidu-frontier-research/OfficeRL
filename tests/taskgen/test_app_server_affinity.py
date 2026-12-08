from __future__ import annotations

import os
import threading
import unittest
from types import SimpleNamespace

from taskgen.core.agents.codex import CodexBackend, _app_server_cpu_set


class AppServerCpuSetTests(unittest.TestCase):
    """The app-server runs on a slice of the mask this process already holds."""

    def setUp(self) -> None:
        self.inherited = sorted(os.sched_getaffinity(0))
        if len(self.inherited) < 2:
            self.skipTest("CPU pinning needs at least two available CPUs")

    def test_a_request_narrower_than_the_host_takes_the_leading_cpus(self) -> None:
        self.assertEqual(sorted(_app_server_cpu_set(1)), self.inherited[:1])

    def test_an_unrequested_pin_leaves_the_mask_alone(self) -> None:
        self.assertEqual(_app_server_cpu_set(None), frozenset())

    def test_a_host_no_wider_than_the_request_is_left_alone(self) -> None:
        # On a small machine the knob must be a no-op rather than a restriction.
        self.assertEqual(_app_server_cpu_set(len(self.inherited)), frozenset())
        self.assertEqual(_app_server_cpu_set(len(self.inherited) + 1), frozenset())


class SpawnAffinityTests(unittest.TestCase):
    """The mask is narrowed around the spawn only, and only for that thread."""

    def setUp(self) -> None:
        self.inherited = sorted(os.sched_getaffinity(0))
        if len(self.inherited) < 2:
            self.skipTest("CPU pinning needs at least two available CPUs")
        self.pinned = frozenset(self.inherited[:1])

    def _spawn(self, cpus: frozenset[int], factory: object) -> object:
        backend = SimpleNamespace(_app_server_cpus=cpus)
        sdk = SimpleNamespace(Codex=factory)
        return CodexBackend._spawn_app_server(backend, sdk, object())

    def test_the_subprocess_is_spawned_under_the_narrowed_mask(self) -> None:
        observed: dict[str, object] = {}
        main_thread = threading.main_thread().native_id
        assert main_thread is not None

        def factory(config: object) -> str:
            # A child inherits the spawning thread's mask, so this is the mask
            # the app-server would start with.
            observed["spawning_thread"] = os.sched_getaffinity(0)
            observed["main_thread"] = os.sched_getaffinity(main_thread)
            return "app-server"

        # Spawn off the main thread so the per-thread scope is observable.
        result: dict[str, object] = {}
        worker = threading.Thread(
            target=lambda: result.update(
                value=self._spawn(self.pinned, factory),
                after=os.sched_getaffinity(0),
            )
        )
        worker.start()
        worker.join()

        self.assertEqual(result["value"], "app-server")
        self.assertEqual(observed["spawning_thread"], self.pinned)
        # Sibling batch workers keep every CPU they were given.
        self.assertEqual(sorted(observed["main_thread"]), self.inherited)
        self.assertEqual(sorted(result["after"]), self.inherited)

    def test_an_unpinned_backend_never_touches_the_mask(self) -> None:
        observed: dict[str, object] = {}

        def factory(config: object) -> str:
            observed["mask"] = os.sched_getaffinity(0)
            return "app-server"

        self._spawn(frozenset(), factory)
        self.assertEqual(sorted(observed["mask"]), self.inherited)

    def test_a_failed_spawn_still_restores_the_mask(self) -> None:
        def factory(config: object) -> str:
            raise RuntimeError("app-server refused to start")

        with self.assertRaises(RuntimeError):
            self._spawn(self.pinned, factory)
        self.assertEqual(sorted(os.sched_getaffinity(0)), self.inherited)


if __name__ == "__main__":
    unittest.main()
