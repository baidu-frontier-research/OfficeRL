"""The Codex backend against a real app-server: what the sandbox of a turn holds, checked without a model.

Needs openai-codex (and bubblewrap); skipped without it. No account or key either: the model endpoint
is a local stub that records the request and refuses it, so a turn gets as far as asking the model.
Run it where generation runs, after an openai-codex upgrade.
"""

from __future__ import annotations

import http.server
import json
import logging
import shutil
import threading
import uuid

import pytest

codex_client = pytest.importorskip("openai_codex.client")
if not hasattr(codex_client.CodexClient, "_start_turn"):
    pytest.skip(
        "taskgen.core starts turns through CodexClient._start_turn, which openai-codex 0.144 lacks",
        allow_module_level=True,
    )

from taskgen.core.agents.base import TurnAccess, TurnSpec, _TurnRuntime
from taskgen.core.agents.codex import CodexBackend
from taskgen.core.agents.codex_policy import PERMISSION_PROFILES
from taskgen.core.workflow.plan import PlanWriteResponse
from taskgen.synth_doc.pool_generate import RUNS_ROOT


def test_a_turn_reads_no_config_file_and_gets_no_apps_or_image_generation(monkeypatch):
    requests = []

    class StubModel(http.server.BaseHTTPRequestHandler):
        def do_POST(self):
            requests.append(json.loads(self.rfile.read(int(self.headers["Content-Length"]))))
            self.send_response(400)
            self.end_headers()
            self.wfile.write(b'{"error":{"message":"stub model","type":"invalid_request_error"}}')

        def log_message(self, *args):
            pass

    server = http.server.ThreadingHTTPServer(("127.0.0.1", 0), StubModel)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    for name in ("http_proxy", "https_proxy", "HTTP_PROXY", "HTTPS_PROXY"):
        monkeypatch.delenv(name, raising=False)
    monkeypatch.setenv("NO_PROXY", "127.0.0.1,localhost")
    root = RUNS_ROOT / f".test_codex_{uuid.uuid4().hex[:8]}"  # Codex refuses a home under the system temp dir
    try:
        secret = root / "config.json"
        workspace = root / "task" / "initial"
        workspace.mkdir(parents=True)
        secret.write_text('{"api_key": "NOT-FOR-AGENTS"}', encoding="utf-8")
        (workspace / "notes.txt").write_text("WORKSPACE", encoding="utf-8")
        (root / "broker").mkdir()
        (root / "runtime").mkdir()
        backend = CodexBackend(
            api_key="unused",
            base_url=f"http://127.0.0.1:{server.server_address[1]}/v1",
            model="gpt-5",
            reasoning_effort="medium",
            stream_idle_timeout_ms=10000,
            max_retries=0,
            debug_llm_io=False,
            runtime_root=root / "runtime",
            app_server_cpus=None,
            secret_files=(secret,),
        )
        try:
            spec = TurnSpec(
                role="generator",
                phase="PLAN",
                prompt="Say hi.",
                response_model=PlanWriteResponse,
                access=TurnAccess(workspace=workspace, read_roots=(workspace,)),
            )
            with pytest.raises(RuntimeError, match="stub model"):
                backend._turn(
                    spec,
                    _TurnRuntime(
                        conversation_id=None,
                        broker_directory=(root / "broker").resolve(),
                        logger=logging.getLogger("test"),
                    ),
                )
            assert '"image_gen"' not in json.dumps(requests[0])
            client = backend._codex._client
            thread_id = client._request_raw("thread/loaded/list", {})["data"][0]
            features = {
                row["name"]: row["enabled"]
                for row in client._request_raw("experimentalFeature/list", {"threadId": thread_id, "limit": 1000})[
                    "data"
                ]
            }
            assert features["apps"] is features["image_generation"] is False
            for profile in PERMISSION_PROFILES:
                run = lambda path, p=profile: client._request_raw(
                    "command/exec",
                    {"command": ["cat", str(path)], "cwd": str(workspace), "permissionProfile": p, "timeoutMs": 20000},
                )
                denied, allowed = run(secret), run(workspace / "notes.txt")
                assert denied["exitCode"] != 0 and "NOT-FOR-AGENTS" not in denied["stdout"], profile
                assert allowed["exitCode"] == 0 and allowed["stdout"] == "WORKSPACE", profile
        finally:
            backend.close()
    finally:
        server.shutdown()
        shutil.rmtree(root, ignore_errors=True)
