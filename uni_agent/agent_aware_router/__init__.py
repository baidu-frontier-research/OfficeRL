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

"""KV-cache-aware LLM Router."""

import logging
import os

from uni_agent.logging.session import _ensure_process_logging

from .balancer import KVCAwareBalancer

# The router logs every routing decision at INFO, once per request, and its actor's output is
# forwarded to the job driver log; WARNING keeps that quiet unless asked for.
logging.getLogger(__name__).setLevel(os.getenv("UNI_AGENT_ROUTER_LOG_LEVEL", "WARNING").upper())

# Configure process logging only when nothing has configured it yet (a fresh router actor).
if not logging.getLogger().handlers:
    _ensure_process_logging()

__all__ = ["KVCAwareBalancer"]
