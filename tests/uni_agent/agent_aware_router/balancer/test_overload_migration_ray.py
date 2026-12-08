# Copyright 2026 Bytedance Ltd. and/or its affiliates
#
# Licensed under the Apache License, Version 2.0 (the "License");
# you may not use this file except in compliance with the License.
# You may obtain a copy of the License at
#
#     http://www.apache.org/licenses/LICENSE-2.0
#
# Unless required by applicable law or agreed to in writing, software
# distributed under the License is distributed on an "AS IS" BASIS,
# WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
# See the License for the specific language governing permissions and
# limitations under the License.
"""A sticky session leaves its replica once that replica's vLLM /metrics reports KV overload.

Runs the whole chain the trainer uses: verl's ``get_router_handle`` builds the kvcaware actor
from a router YAML, the actor's HTTP collector polls each replica's ``/metrics``, and the
strategy reads the polled ``kv_cache_usage_perc``. The replicas are fake: each one is an HTTP
server in this process serving a Prometheus page whose KV usage the test sets.
"""

from __future__ import annotations

import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

import pytest
import ray
import yaml

from verl.workers.rollout.router import get_router_handle

pytestmark = [pytest.mark.level0, pytest.mark.cpu]

POLL_INTERVAL = 0.2


class _FakeReplica:
    """One replica's HTTP surface: ``/metrics`` with a settable KV usage, no KV-event sources."""

    def __init__(self):
        self.kv_usage = 0.1
        replica = self

        class Handler(BaseHTTPRequestHandler):
            def do_GET(self):
                if self.path != "/metrics":
                    self.send_error(404)
                    return
                body = (
                    f'vllm:kv_cache_usage_perc{{engine="0"}} {replica.kv_usage}\n'
                    'vllm:num_requests_running{engine="0"} 1\n'
                    'vllm:num_requests_waiting{engine="0"} 0\n'
                    'vllm:cache_config_info{block_size="16",num_gpu_blocks="10000"} 1.0\n'
                ).encode()
                self.send_response(200)
                self.send_header("Content-Type", "text/plain")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)

            def log_message(self, *args):
                pass

        self.httpd = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
        self.port = self.httpd.server_address[1]
        threading.Thread(target=self.httpd.serve_forever, daemon=True).start()


@ray.remote
class _ServerHandle:
    def __init__(self, port: int):
        self._port = port

    def get_server_address(self):
        return ("127.0.0.1", self._port)

    def get_rollout_config(self):
        return {"max_num_seqs": 256, "max_num_batched_tokens": 2048}


@pytest.fixture(scope="module")
def ray_runtime():
    ray.init(ignore_reinit_error=True)
    yield
    ray.shutdown()


@pytest.fixture
def cluster(ray_runtime, tmp_path):
    replicas = {f"r{i}": _FakeReplica() for i in range(3)}
    servers = {sid: _ServerHandle.remote(rep.port) for sid, rep in replicas.items()}
    config_path = tmp_path / "router.yaml"
    config_path.write_text(
        yaml.safe_dump(
            {
                "router_class": "uni_agent.agent_aware_router.balancer.KVCAwareBalancer",
                "strategy": {
                    "_target_": "uni_agent.agent_aware_router.config.strategy.KVCAwareStrategyConfig",
                    "load_threshold": 0.9,
                },
                "collector": {"http_interval": POLL_INTERVAL},
            }
        )
    )
    router = get_router_handle(servers, router_config_path=str(config_path))
    yield router, replicas
    for rep in replicas.values():
        rep.httpd.shutdown()


def _turn(router, session: str, prompt_len: int = 100) -> str:
    server_id, _ = ray.get(router.acquire_server.remote(session, [1] * prompt_len))
    ray.get(router.release_server.remote(server_id, session))
    return server_id


def _wait_for_poll():
    time.sleep(POLL_INTERVAL * 5)


def test_session_stays_until_its_replica_overloads_then_moves(cluster):
    router, replicas = cluster
    _wait_for_poll()

    home = _turn(router, "session")
    for _ in range(5):
        assert _turn(router, "session") == home

    replicas[home].kv_usage = 0.97
    _wait_for_poll()

    moved = _turn(router, "session")
    assert moved != home

    # The session is now bound where it moved, and stays there while that replica is healthy.
    replicas[home].kv_usage = 0.1
    _wait_for_poll()
    for _ in range(3):
        assert _turn(router, "session") == moved


def test_overloaded_session_prefers_the_replica_with_most_free_kv(cluster):
    router, replicas = cluster
    _wait_for_poll()

    home = _turn(router, "session")
    others = [sid for sid in replicas if sid != home]
    replicas[home].kv_usage = 0.97
    replicas[others[0]].kv_usage = 0.6
    replicas[others[1]].kv_usage = 0.2
    _wait_for_poll()

    assert _turn(router, "session") == others[1]
