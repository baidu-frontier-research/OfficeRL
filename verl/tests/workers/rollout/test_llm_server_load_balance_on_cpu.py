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
"""Least-loaded tie-breaking in ``GlobalRequestLoadBalancer`` (upstream verl #7613)."""

from verl.workers.rollout.router import GlobalRequestLoadBalancer

# A plain class; used in-process here, without a Ray cluster.
Balancer = GlobalRequestLoadBalancer

SERVERS = {f"s{i}": object() for i in range(4)}


def test_idle_pool_fans_new_sessions_out():
    lb = Balancer(servers=SERVERS)
    picked = set()
    for i in range(200):
        server_id, _ = lb.acquire_server(request_id=f"req-{i}")
        lb.release_server(server_id)
        picked.add(server_id)
    assert picked == set(SERVERS)


def test_sticky_session_keeps_its_replica():
    lb = Balancer(servers=SERVERS)
    first, _ = lb.acquire_server(request_id="session")
    lb.release_server(first)
    for _ in range(20):
        again, _ = lb.acquire_server(request_id="session")
        lb.release_server(again)
        assert again == first


def test_less_loaded_replica_still_wins():
    lb = Balancer(servers=SERVERS)
    for sid in ("s0", "s1", "s2"):
        lb._inflight_requests[sid] = 1
    for i in range(20):
        server_id, _ = lb.acquire_server(request_id=f"req-{i}")
        lb.release_server(server_id)
        assert server_id == "s3"


def test_full_determinism_is_reproducible():
    a = Balancer(servers=SERVERS, full_determinism=True)
    b = Balancer(servers=SERVERS, full_determinism=True)
    for i in range(20):
        assert a.acquire_server(request_id=f"req-{i}")[0] == b.acquire_server(request_id=f"req-{i}")[0]
