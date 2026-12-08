"""Every LibreOffice taskgen.core starts on the host runs without OpenCL.

Calc probes OpenCL when it starts, which on a GPU node loads the GPU vendor's OpenCL driver;
concurrent processes then queue on that driver's lock until their caller's timeout kills them.
"""

from __future__ import annotations

from types import SimpleNamespace

from taskgen.core.office import renderer
from taskgen.core.preview import broker as libreoffice_broker


def test_the_resave_and_render_environment_disables_opencl(monkeypatch, tmp_path):
    monkeypatch.setenv("LD_LIBRARY_PATH", "/conda/lib")
    office = tmp_path / "deck.pptx"
    office.write_bytes(b"not rendered")
    seen = {}

    def fake_popen(command, **kwargs):
        seen["env"] = kwargs["env"]
        return SimpleNamespace(communicate=lambda timeout=None: ("", ""), returncode=0)

    monkeypatch.setattr(renderer.shutil, "which", lambda name: "/usr/bin/soffice")
    monkeypatch.setattr(renderer.subprocess, "Popen", fake_popen)
    renderer._convert_with_libreoffice(office, tmp_path, convert_to="pdf", action="rendering", timeout_seconds=5)
    assert seen["env"]["SAL_DISABLE_OPENCL"] == "1"
    assert "LD_LIBRARY_PATH" not in seen["env"]


def test_the_generator_preview_broker_disables_opencl(monkeypatch, tmp_path):
    # Stand-ins for the executables the broker resolves, so this needs neither on the host.
    tools = {}
    for name in ("libreoffice", "pdftoppm"):
        tools[name] = tmp_path / name
        tools[name].write_text("#!/bin/sh\n")
        tools[name].chmod(0o755)
    monkeypatch.setattr(libreoffice_broker.shutil, "which", lambda name, path=None: str(tools.get(name, "")) or None)
    task_root = tmp_path / "task"
    workspace = task_root / "workspace"
    review = workspace / "review" / "staging"
    review.mkdir(parents=True)
    office = workspace / "book.xlsx"
    office.write_bytes(b"not rendered")
    seen = {}

    def fake_popen(command, **kwargs):
        seen["env"] = kwargs["env"]
        return SimpleNamespace(communicate=lambda: (b"", b""), returncode=1)

    monkeypatch.setattr(libreoffice_broker.subprocess, "Popen", fake_popen)
    broker = libreoffice_broker.LibreOfficeRenderBroker(task_root=task_root, timeout_seconds=5)
    broker._render(office, workspace / "review")
    assert seen["env"]["SAL_DISABLE_OPENCL"] == "1"
