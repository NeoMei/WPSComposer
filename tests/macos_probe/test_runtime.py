import hashlib
import json
import os
import signal
import shutil
import stat
import xml.etree.ElementTree as ET
from pathlib import Path
from urllib.parse import urlsplit

import pytest

from skills.WPSComposer.scripts.macos_probe import runtime
from skills.WPSComposer.scripts.macos_probe.runtime import (
    COMPONENT_CONFIG,
    ProcessIdentity,
    RegistrationSnapshot,
    build_profile,
    find_node,
    read_configured_node,
)

# ponytail: these tests exercise POSIX-only probe behaviour (fcntl, ps, POSIX perms)
posix_only = pytest.mark.skipif(
    os.name != "posix", reason="macOS probe uses POSIX-only runtime facilities"
)
NATIVE_WRITER_BLANK = (
    Path(__file__).parents[2]
    / "macos/wps-jsapi-probe/resources/writer-blank.docx"
)


def _install_writer_activation_seed(probe_root: Path) -> None:
    target = probe_root / "resources/writer-blank.docx"
    target.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(NATIVE_WRITER_BLANK, target)


def test_component_config_uses_distinct_ports_and_wps_types():
    assert COMPONENT_CONFIG == {
        "writer": {
            "addon_type": "wps",
            "port": 3889,
            "script": "writer.js",
        },
        "presentation": {
            "addon_type": "wpp",
            "port": 3890,
            "script": "presentation.js",
        },
        "spreadsheet": {
            "addon_type": "et",
            "port": 3891,
            "script": "spreadsheet.js",
        },
    }


def test_build_profile_writes_runtime_config(tmp_path: Path):
    assets = tmp_path / "assets"
    assets.mkdir()
    for name in (
        "index.html",
        "manifest.xml",
        "ribbon.xml",
        "bridge-client.js",
        "writer-longform-m0.js",
        "writer-longform-v2.js",
        "writer.js",
    ):
        (assets / name).write_text(name, encoding="utf-8")
    (assets / "index.html").write_text(
        '<script src="./writer-longform-v2.js"></script>', encoding="utf-8"
    )
    from skills.WPSComposer.scripts.macos_probe.templates import (
        write_addin_asset_manifest,
    )
    write_addin_asset_manifest(assets)

    profile = build_profile(
        assets,
        tmp_path / "profiles",
        "writer",
        "http://127.0.0.1:45678",
        "client-a",
        "capability-a",
    )

    package = json.loads((profile / "package.json").read_text())
    session = json.loads((profile / "session.json").read_text())
    assert package["addonType"] == "wps"
    assert session == {
        "bridgeUrl": "http://127.0.0.1:45678",
        "component": "writer",
        "clientId": "client-a",
        "capability": "capability-a",
    }
    assert "nonce" not in (profile / "session.json").read_text().lower()
    assert (profile / "component.js").read_text() == "writer.js"
    assert (profile / "writer-longform-m0.js").read_text() == (
        "writer-longform-m0.js"
    )
    assert (profile / "writer-longform-v2.js").read_text() == (
        "writer-longform-v2.js"
    )
    index = (profile / "index.html").read_text(encoding="utf-8")
    digest = hashlib.sha256(b"writer-longform-v2.js").hexdigest()[:16]
    assert f"writer-longform-v2.js?v={digest}" in index


def test_registration_snapshot_restores_existing_bytes(tmp_path: Path):
    publish = tmp_path / "publish.xml"
    original = b"<jsplugins><original/></jsplugins>\n"
    publish.write_bytes(original)
    snapshot = RegistrationSnapshot.capture(publish, tmp_path / "recovery")
    runtime.install_registration_entries(
        snapshot,
        {"writer": {"addon_type": "wps", "port": 3889}},
        session_nonce="nonce-a",
        client_credentials=runtime.derive_client_credentials("private-a"),
    )
    snapshot.restore()
    assert publish.read_bytes() == original
    assert not (tmp_path / "recovery").exists()


@posix_only
def test_registration_uses_stable_authorized_origin_without_secret(tmp_path: Path):
    publish = tmp_path / "publish.xml"
    publish.write_bytes(b"<jsplugins/>")
    snapshot = RegistrationSnapshot.capture(publish, tmp_path / "recovery")
    credentials = runtime.derive_client_credentials("private-root")

    runtime.install_registration_entries(
        snapshot,
        {"writer": {"addon_type": "wps", "port": 3889}},
        session_nonce="session-id",
        client_credentials=credentials,
    )

    entry = next(iter(ET.parse(publish).getroot()))
    url = urlsplit(entry.attrib["url"])
    assert entry.attrib["name"] == "wpscomposer-phase0-writer"
    assert url.query == ""
    assert url.fragment == ""
    assert url.geturl() == "http://127.0.0.1:3889/"
    assert credentials["writer"]["capability"] not in publish.read_text()
    assert stat.S_IMODE(publish.stat().st_mode) == 0o600
    snapshot.restore()


def test_registration_reuses_authorized_profile_name_without_duplicates(tmp_path: Path):
    publish = tmp_path / "publish.xml"
    publish.write_text(
        '<jsplugins><jspluginonline name="wpscomposer-phase0-writer" '
        'type="wps" url="http://stale/"/></jsplugins>',
        encoding="utf-8",
    )
    snapshot = RegistrationSnapshot.capture(publish, tmp_path / "recovery")
    credentials = runtime.derive_client_credentials("private-root")

    runtime.install_registration_entries(
        snapshot,
        {"writer": {"addon_type": "wps", "port": 3889}},
        session_nonce="session-id",
        client_credentials=credentials,
    )

    entries = list(ET.parse(publish).getroot())
    assert [entry.attrib["name"] for entry in entries] == [
        "wpscomposer-phase0-writer"
    ]
    assert entries[0].attrib["url"] == "http://127.0.0.1:3889/"
    snapshot.restore()


def test_registration_can_cache_bust_public_addin_assets(tmp_path: Path):
    publish = tmp_path / "publish.xml"
    snapshot = RegistrationSnapshot.capture(publish, tmp_path / "recovery")
    credentials = runtime.derive_client_credentials("private-root")
    runtime.install_registration_entries(
        snapshot,
        {"writer": {"addon_type": "wps", "port": 3889}},
        session_nonce="session-id",
        client_credentials=credentials,
        cache_version="0123456789abcdef",
    )
    entry = next(iter(ET.parse(publish).getroot()))
    assert entry.attrib["url"] == "http://127.0.0.1:3889/?v=0123456789abcdef"


def test_registration_replaces_namespaced_authorized_profile_entry(tmp_path: Path):
    publish = tmp_path / "publish.xml"
    publish.write_text(
        '<jsplugins xmlns="urn:wps"><jspluginonline '
        'name="wpscomposer-phase0-writer" type="wps" '
        'url="http://stale/"/></jsplugins>',
        encoding="utf-8",
    )
    snapshot = RegistrationSnapshot.capture(publish, tmp_path / "recovery")

    runtime.install_registration_entries(
        snapshot,
        {"writer": {"addon_type": "wps", "port": 3889}},
        session_nonce="session-id",
        client_credentials=runtime.derive_client_credentials("private-root"),
    )

    entries = list(ET.parse(publish).getroot())
    assert [entry.attrib["name"] for entry in entries] == [
        "wpscomposer-phase0-writer"
    ]
    snapshot.restore()


def test_capture_recovers_stale_recovery_directory(tmp_path: Path):
    publish = tmp_path / "publish.xml"
    original = b"<jsplugins><original/></jsplugins>\n"
    publish.write_bytes(original)
    first = RegistrationSnapshot.capture(publish, tmp_path / "recovery")
    runtime.install_registration_entries(
        first,
        {"writer": {"addon_type": "wps", "port": 3889}},
        session_nonce="nonce-a",
        client_credentials=runtime.derive_client_credentials("private-a"),
    )
    # next run: stale recovery dir is restored instead of failing
    snapshot = RegistrationSnapshot.capture(publish, tmp_path / "recovery")
    assert publish.read_bytes() == original
    runtime.install_registration_entries(
        snapshot,
        {"writer": {"addon_type": "wps", "port": 3889}},
        session_nonce="nonce-b",
        client_credentials=runtime.derive_client_credentials("private-b"),
    )
    snapshot.restore()
    assert publish.read_bytes() == original
    assert not (tmp_path / "recovery").exists()


def test_stale_prewrite_recovery_preserves_current_external_registration(tmp_path):
    publish = tmp_path / "publish.xml"
    original = b"<jsplugins><original/></jsplugins>"
    external = b'<jsplugins><original/><jspluginonline name="external"/></jsplugins>'
    publish.write_bytes(original)
    recovery = tmp_path / "recovery"
    snapshot = RegistrationSnapshot.capture(publish, recovery)
    publish.write_bytes(external)

    snapshot.record_prewrite(("wpscomposer-nonce-a-writer",), external)
    RegistrationSnapshot._recover_stale(recovery)

    assert publish.read_bytes() == external
    assert not recovery.exists()


def test_registration_snapshot_removes_probe_created_file(tmp_path: Path):
    publish = tmp_path / "publish.xml"
    snapshot = RegistrationSnapshot.capture(publish, tmp_path / "recovery")
    runtime.install_registration_entries(
        snapshot,
        {"writer": {"addon_type": "wps", "port": 3889}},
        session_nonce="nonce-a",
        client_credentials=runtime.derive_client_credentials("private-a"),
    )
    snapshot.restore()
    assert not publish.exists()
    assert not (tmp_path / "recovery").exists()



@posix_only
def test_find_node_honors_explicit_override(tmp_path: Path):
    node = tmp_path / "node"
    node.write_text("#!/bin/sh\nprintf 'v24.0.0\\n'\n")
    node.chmod(0o755)
    assert find_node(str(node)) == node.resolve()


def test_probe_toolchain_is_pinned_and_audit_override_is_reviewed():
    package = json.loads(
        Path("macos/wps-jsapi-probe/package.json").read_text(encoding="utf-8")
    )
    assert package["dependencies"] == {"wpsjs": "2.2.3"}
    assert package["devDependencies"] == {"wps-jsapi-declare": "2.2.0"}
    assert package["overrides"] == {"tmp": "0.2.7"}


def test_read_configured_node_uses_installer_runtime_file(tmp_path: Path):
    node = tmp_path / "runtime" / "node"
    node.parent.mkdir()
    node.write_text("node", encoding="utf-8")
    (tmp_path / "runtime.json").write_text(
        json.dumps({"node": str(node)}), encoding="utf-8"
    )

    assert read_configured_node(tmp_path) == str(node.resolve())



@posix_only
def test_component_activation_uses_a_fresh_wps_instance(tmp_path: Path):
    fixture = tmp_path / "fixture.pptx"
    command = runtime.activation_command(
        Path("/Applications/wpsoffice.app"), fixture, reuse_running=False
    )
    assert command == [
        "open",
        "-n",
        "-a",
        "/Applications/wpsoffice.app",
        str(fixture),
    ]


def test_owned_wps_pids_only_returns_processes_started_after_snapshot():
    assert runtime.owned_wps_pids({101, 102}, {102, 201, 202}) == {201, 202}



@posix_only
def test_default_staging_root_is_inside_wps_container():
    assert str(runtime.WPS_STAGING_ROOT).endswith(
        "Library/Containers/com.kingsoft.wpsoffice.mac/Data/tmp/WPSComposer"
    )



@posix_only
def test_create_staging_session_is_private(tmp_path: Path):
    session = runtime.create_staging_session(tmp_path / "WPSComposer")
    try:
        assert session.parent == (tmp_path / "WPSComposer").resolve()
        assert stat.S_IMODE(session.stat().st_mode) == 0o700
        assert session.name.startswith("session-")
    finally:
        session.rmdir()



@posix_only
def test_runtime_removes_staging_session_after_success(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
):
    monkeypatch.setattr(runtime.ProbeRuntime, "_preflight", lambda self: None)
    monkeypatch.setattr(runtime, "list_wps_processes", lambda app, **kwargs: {})
    probe = runtime.ProbeRuntime(
        tmp_path,
        tmp_path / "runtime",
        "http://127.0.0.1:45678",
        "token",
        wps_app=tmp_path / "wpsoffice.app",
        staging_root=tmp_path / "container" / "WPSComposer",
    )

    with probe:
        session = probe.staging_dir
        assert session is not None
        (session / "artifact.pdf").write_bytes(b"data")

    assert not session.exists()



@posix_only
def test_runtime_removes_staging_session_after_failure(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
):
    monkeypatch.setattr(runtime.ProbeRuntime, "_preflight", lambda self: None)
    monkeypatch.setattr(runtime, "list_wps_processes", lambda app, **kwargs: {})
    probe = runtime.ProbeRuntime(
        tmp_path,
        tmp_path / "runtime",
        "http://127.0.0.1:45678",
        "token",
        wps_app=tmp_path / "wpsoffice.app",
        staging_root=tmp_path / "container" / "WPSComposer",
    )

    with pytest.raises(RuntimeError, match="forced failure"):
        with probe:
            session = probe.staging_dir
            assert session is not None
            (session / "artifact.pdf").write_bytes(b"data")
            raise RuntimeError("forced failure")

    assert not session.exists()



@posix_only
def test_runtime_surfaces_staging_cleanup_failure(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
):
    monkeypatch.setattr(runtime.ProbeRuntime, "_preflight", lambda self: None)
    monkeypatch.setattr(runtime, "list_wps_processes", lambda app, **kwargs: {})
    probe = runtime.ProbeRuntime(
        tmp_path,
        tmp_path / "runtime",
        "http://127.0.0.1:45678",
        "token",
        wps_app=tmp_path / "wpsoffice.app",
        staging_root=tmp_path / "container" / "WPSComposer",
    )
    original_rmtree = runtime.shutil.rmtree

    with pytest.raises(RuntimeError, match="remove WPS staging session"):
        with probe:
            session = probe.staging_dir
            assert session is not None
            monkeypatch.setattr(
                runtime.shutil,
                "rmtree",
                lambda path: (_ for _ in ()).throw(OSError("busy")),
            )

    monkeypatch.setattr(runtime.shutil, "rmtree", original_rmtree)
    original_rmtree(session)



@posix_only
def test_runtime_lock_serializes_overlapping_sessions(tmp_path: Path):
    lock_path = tmp_path / "wpscomposer.lock"

    with runtime.wps_runtime_lock(lock_path, timeout=1):
        with pytest.raises(TimeoutError, match="another WPSComposer session"):
            with runtime.wps_runtime_lock(lock_path, timeout=0.01):
                pass


@posix_only
@pytest.mark.parametrize("failure", [KeyboardInterrupt(), SystemExit(17)])
def test_interrupted_runtime_enter_releases_lock_and_rethrows_original(
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
    failure: BaseException,
):
    probe = runtime.ProbeRuntime(
        tmp_path,
        tmp_path / "runtime",
        "http://127.0.0.1:45678",
        "token",
        wps_app=tmp_path / "wpsoffice.app",
        staging_root=tmp_path / "container" / "WPSComposer",
    )

    def interrupt_preflight():
        raise failure

    monkeypatch.setattr(probe, "_preflight", interrupt_preflight)

    with pytest.raises(type(failure)) as caught:
        probe.__enter__()

    assert caught.value is failure
    assert probe._runtime_lock is None
    assert probe.staging_dir is None
    with runtime.wps_runtime_lock(probe.state_dir / "runtime.lock", timeout=0.1):
        pass



@posix_only
def test_list_wps_pids_only_matches_exact_main_executable(monkeypatch):
    class Result:
        stdout = """\
 101 Mon Aug 18 01:00:00 2026 /Applications/wpsoffice.app/Contents/MacOS/wpsoffice
 102 Mon Aug 18 01:00:01 2026 /Applications/wpsoffice.app/Contents/MacOS/wpsoffice --flag
 103 Mon Aug 18 01:00:02 2026 /Applications/wpsoffice.app/Contents/Frameworks/wpsoffice helper
"""

    monkeypatch.setattr(runtime.subprocess, "run", lambda *args, **kwargs: Result())

    assert runtime.list_wps_pids(Path("/Applications/wpsoffice.app")) == {101}


def test_runtime_close_terminates_only_wps_processes_created_by_probe(
    monkeypatch, tmp_path: Path
):
    probe = runtime.ProbeRuntime(
        tmp_path,
        tmp_path / "runtime",
        "http://127.0.0.1:45678",
        "token",
        wps_app=tmp_path / "wpsoffice.app",
    )
    first = _identity(201)
    second = _identity(202)
    probe._owned_wps_processes = {201: first, 202: second}
    alive = {201: first, 202: second}
    monkeypatch.setattr(
        runtime, "read_wps_process_identity", lambda pid, app, **kwargs: alive.get(pid)
    )
    signals = []
    monkeypatch.setattr(
        runtime.os,
        "kill",
        lambda pid, action: (signals.append((pid, action)), alive.pop(pid, None)),
    )

    probe.close()

    assert signals == [(201, signal.SIGTERM), (202, signal.SIGTERM)]


def test_runtime_close_attempts_every_resource_and_aggregates_errors(tmp_path):
    calls = []

    class Resource:
        def __init__(self, name, failure=None):
            self.name = name
            self.failure = failure

        def close(self, *args, **kwargs):
            calls.append(self.name)
            if self.failure is not None:
                raise self.failure

    probe = runtime.ProbeRuntime(
        tmp_path,
        tmp_path / "runtime",
        "http://127.0.0.1:45678",
        "token",
        wps_app=tmp_path / "wpsoffice.app",
    )
    probe._log_streams = [Resource("stream-bad", OSError("fd")), Resource("stream-good")]

    with pytest.raises(runtime.RuntimeCleanupError) as caught:
        probe.close()

    assert calls == ["stream-bad", "stream-good"]
    assert len(caught.value.errors) == 1
    assert probe._log_streams == []


def _identity(pid: int, started: str = "start-a") -> ProcessIdentity:
    return ProcessIdentity(
        pid=pid,
        start_time=started,
        executable="/Applications/wpsoffice.app/Contents/MacOS/wpsoffice",
    )


@pytest.mark.parametrize('failure', ['deadline', 'identity-query', 'still-running'])
def test_uncertain_wps_teardown_preserves_fixture_and_ownership(monkeypatch, tmp_path, failure):
    probe = _probe_with_writer_fixture(tmp_path)
    fixture = probe.staging_dir / 'wpscomposer-writer-blank.docx'
    fixture.write_bytes(b'open task fixture')
    owned = _identity(201)
    probe._owned_wps_processes = {201: owned}
    now = [0.0]
    monkeypatch.setattr(runtime.time, 'monotonic', lambda: now[0])
    monkeypatch.setattr(runtime.time, 'sleep', lambda seconds: now.__setitem__(0, now[0] + seconds))
    monkeypatch.setattr(runtime, 'CLEANUP_GRACE_SECONDS', 0 if failure == 'deadline' else 0.2)
    signals = []
    monkeypatch.setattr(runtime.os, 'kill', lambda pid, action: signals.append((pid, action)))
    if failure == 'identity-query':
        def unavailable(*args, **kwargs):
            raise OSError('identity query unavailable')
        monkeypatch.setattr(runtime, 'read_wps_process_identity', unavailable)
    else:
        monkeypatch.setattr(runtime, 'read_wps_process_identity', lambda *args, **kwargs: owned)
    with pytest.raises(runtime.RuntimeCleanupError):
        probe.close()
    assert fixture.read_bytes() == b'open task fixture'
    assert probe._owned_wps_processes == {201: owned}
    evidence = json.loads((fixture.parent / 'cleanup-quarantine.json').read_text())
    assert evidence['owned_processes'][0]['pid'] == 201
    if failure != 'still-running':
        assert signals == []


def test_failed_activation_without_verified_host_retains_stage(monkeypatch, tmp_path):
    probe = _probe_with_writer_fixture(tmp_path)
    fixture = probe.staging_dir / 'wpscomposer-writer-blank.docx'
    fixture.write_bytes(b'uncertain task fixture')
    probe._activation_attempted.add('writer')
    monkeypatch.setattr(runtime.os, 'kill', lambda *args: pytest.fail('unowned process signaled'))
    failure = TimeoutError('bootstrap unavailable')
    probe.__exit__(TimeoutError, failure, None)
    assert fixture.read_bytes() == b'uncertain task fixture'
    assert (fixture.parent / 'cleanup-quarantine.json').is_file()


@pytest.mark.parametrize('other_host_exited', [False, True])
def test_successful_shared_activation_retains_unverified_fixture_without_failing(monkeypatch, tmp_path, other_host_exited):
    probe = _probe_with_writer_fixture(tmp_path)
    stage = probe.staging_dir
    launches = []
    monkeypatch.setattr(runtime.subprocess, 'run', lambda command, **kwargs: launches.append(command))
    monkeypatch.setattr(runtime.os, 'kill', lambda *args: pytest.fail('unowned process signaled'))

    fixture = probe.activate_component('writer')
    contents = fixture.read_bytes()
    if other_host_exited:
        probe._owned_wps_processes = {201: _identity(201)}
        monkeypatch.setattr(runtime, 'read_wps_process_identity', lambda *args, **kwargs: None)
    probe.__exit__(None, None, None)

    assert launches == [['open', '-a', str(probe.wps_app), str(fixture)]]
    assert fixture.read_bytes() == contents
    assert probe.staging_dir == stage
    evidence = json.loads((stage / 'cleanup-quarantine.json').read_text())
    assert evidence['reason'] == 'Activation document closure was not verified'
    assert evidence['fixtures'] == {'writer': str(fixture)}
    assert evidence['owned_processes'] == []
    probe.close()


@pytest.mark.parametrize('other_host_exited', [False, True])
def test_unverified_isolated_launch_still_fails_cleanup(monkeypatch, tmp_path, other_host_exited):
    probe = _probe_with_writer_fixture(tmp_path)
    stage = probe.staging_dir
    failure = OSError('uncertain isolated launch')

    def fail_launch(*args, **kwargs):
        raise failure

    monkeypatch.setattr(runtime.subprocess, 'run', fail_launch)
    monkeypatch.setattr(runtime.os, 'kill', lambda *args: pytest.fail('unowned process signaled'))
    with pytest.raises(OSError) as caught:
        probe.activate_component('writer', isolated=True)
    assert caught.value is failure
    if other_host_exited:
        probe._owned_wps_processes = {201: _identity(201)}
        monkeypatch.setattr(runtime, 'read_wps_process_identity', lambda *args, **kwargs: None)
    with pytest.raises(runtime.RuntimeCleanupError):
        probe.close()
    assert (stage / 'fixtures/wpscomposer-writer-blank.docx').is_file()
    assert (stage / 'cleanup-quarantine.json').is_file()
    probe.__exit__(OSError, failure, None)


def test_verified_host_exit_removes_stage_and_close_is_idempotent(monkeypatch, tmp_path):
    probe = _probe_with_writer_fixture(tmp_path)
    fixture = probe.staging_dir / 'wpscomposer-writer-blank.docx'
    fixture.write_bytes(b'closed fixture')
    probe._activation_attempted.add('writer')
    alive = {201: _identity(201)}
    probe._owned_wps_processes = dict(alive)
    monkeypatch.setattr(runtime, 'read_wps_process_identity', lambda pid, app, **kwargs: alive.get(pid))
    monkeypatch.setattr(runtime.os, 'kill', lambda pid, action: alive.pop(pid))
    probe.close()
    assert not fixture.exists()
    assert not probe._owned_wps_processes
    probe.close()


def test_identified_isolated_activation_removes_stage_after_verified_exit(monkeypatch, tmp_path):
    probe = _probe_with_writer_fixture(tmp_path)
    launches = []
    monkeypatch.setattr(runtime.subprocess, 'run', lambda command, **kwargs: launches.append(command))
    monkeypatch.setattr(runtime, 'list_wps_processes', lambda *args, **kwargs: {201: _identity(201)})
    monkeypatch.setattr(runtime, 'read_wps_process_identity', lambda *args, **kwargs: None)
    monkeypatch.setattr(runtime.os, 'kill', lambda *args: pytest.fail('exited process signaled'))

    fixture = probe.activate_component('writer', isolated=True)
    probe.__exit__(None, None, None)

    assert launches[0][:3] == ['open', '-n', '-a']
    assert not fixture.exists()
    assert probe.staging_dir is None
    probe.close()


@pytest.mark.parametrize("failure", [
    runtime.subprocess.TimeoutExpired("ps", 1),
    OSError("ps unavailable"),
    runtime.subprocess.CalledProcessError(1, "ps", stderr="permission denied"),
    runtime.subprocess.CalledProcessError(2, "ps"),
])
def test_strict_process_lookup_does_not_treat_ps_failure_as_exit(monkeypatch, failure):
    def fail(*args, **kwargs):
        raise failure
    monkeypatch.setattr(runtime.subprocess, 'run', fail)
    with pytest.raises(RuntimeError, match='identity') as caught:
        runtime.read_wps_process_identity(201, Path('/Applications/wpsoffice.app'), strict=True)
    assert caught.value.__cause__ is failure


@posix_only
def test_owned_zombie_is_verified_exited_without_signaling(monkeypatch, tmp_path):
    process = runtime.subprocess.Popen(["/bin/sleep", "60"])
    try:
        process.terminate()
        # Observe exit without reaping: ps retains the PID as a zombie.
        deadline = runtime.time.monotonic() + 5
        while True:
            observed = runtime.subprocess.run(
                ["ps", "-p", str(process.pid), "-o", "stat="],
                check=True, capture_output=True, text=True,
            )
            if observed.stdout.strip().startswith("Z"):
                break
            assert runtime.time.monotonic() < deadline, "owned sleep did not exit"
            runtime.time.sleep(0.01)
        probe = runtime.ProbeRuntime(
            tmp_path, tmp_path / "runtime", "http://bridge", "token",
            wps_app=tmp_path / "wpsoffice.app",
        )
        probe._owned_wps_processes = {process.pid: _identity(process.pid)}
        monkeypatch.setattr(runtime.os, "kill", lambda *a: pytest.fail("zombie signaled"))

        probe._terminate_owned_wps()

        assert probe._owned_wps_processes == {}
    finally:
        process.wait()


@posix_only
def test_strict_process_lookup_rejects_real_live_other_executable(tmp_path):
    process = runtime.subprocess.Popen(["/bin/sleep", "60"])
    try:
        with pytest.raises(RuntimeError, match="identity"):
            runtime.read_wps_process_identity(
                process.pid, tmp_path / "wpsoffice.app", strict=True,
            )
    finally:
        process.terminate()
        process.wait()


@pytest.mark.parametrize("state", ["S", "R+"])
def test_strict_process_lookup_preserves_live_exact_identity(monkeypatch, state):
    app = Path("/Applications/wpsoffice.app")
    executable = str((app / "Contents/MacOS/wpsoffice").resolve())
    def observe(command, **kwargs):
        assert command[-1] == "pid=,lstart=,stat=,command="
        return runtime.subprocess.CompletedProcess(
            command, 0, f"201 Fri Oct 23 17:28:29 2026 {state} {executable}\n",
        )
    monkeypatch.setattr(runtime.subprocess, "run", observe)
    assert runtime.read_wps_process_identity(201, app, strict=True) == ProcessIdentity(
        201, "Fri Oct 23 17:28:29 2026", executable,
    )


@pytest.mark.parametrize("output", [
    "201 Fri Oct 23 17:28:29 2026 S <defunct>",
    "202 Fri Oct 23 17:28:29 2026 Z <defunct>",
    "201 malformed Z <defunct>",
])
def test_strict_process_lookup_requires_positive_matching_zombie(monkeypatch, output):
    monkeypatch.setattr(runtime.subprocess, "run", lambda *a, **k:
        runtime.subprocess.CompletedProcess(a[0], 0, output))
    with pytest.raises(RuntimeError, match="identity"):
        runtime.read_wps_process_identity(201, Path("/Applications/wpsoffice.app"), strict=True)


def test_runtime_never_signals_user_wps_launched_during_run(monkeypatch, tmp_path):
    probe = runtime.ProbeRuntime(
        tmp_path,
        tmp_path / "runtime",
        "http://127.0.0.1:45678",
        "token",
        wps_app=tmp_path / "wpsoffice.app",
    )
    owned = _identity(201)
    user = _identity(202)
    probe._owned_wps_processes = {owned.pid: owned}
    current = {owned.pid: owned, user.pid: user}
    monkeypatch.setattr(
        runtime, "read_wps_process_identity", lambda pid, app, **kwargs: current.get(pid)
    )
    signals = []

    def fake_kill(pid, action):
        signals.append((pid, action))
        if action == signal.SIGTERM:
            current.pop(pid, None)

    monkeypatch.setattr(runtime.os, "kill", fake_kill)

    probe.close()

    assert signals == [(201, signal.SIGTERM)]


@posix_only
def test_runtime_kill_set_cannot_grow_during_term_grace(monkeypatch, tmp_path):
    probe = runtime.ProbeRuntime(
        tmp_path,
        tmp_path / "runtime",
        "http://127.0.0.1:45678",
        "token",
        wps_app=tmp_path / "wpsoffice.app",
    )
    owned = _identity(201)
    late_user = _identity(303)
    probe._owned_wps_processes = {owned.pid: owned}
    now = [0.0]
    monkeypatch.setattr(runtime.time, "monotonic", lambda: now[0])
    monkeypatch.setattr(runtime.time, "sleep", lambda seconds: now.__setitem__(0, now[0] + seconds))
    monkeypatch.setattr(
        runtime,
        "read_wps_process_identity",
        lambda pid, app, **kwargs: {201: owned, 303: late_user}.get(pid),
    )
    signals = []
    monkeypatch.setattr(runtime.os, "kill", lambda pid, action: signals.append((pid, action)))

    # The owned process still appears alive even after SIGKILL; do not claim
    # successful cleanup merely because both signals were delivered.
    with pytest.raises(runtime.RuntimeCleanupError):
        probe.close()

    assert signals == [(201, signal.SIGTERM), (201, signal.SIGKILL)]


def test_runtime_does_not_signal_reused_pid(monkeypatch, tmp_path):
    probe = runtime.ProbeRuntime(
        tmp_path,
        tmp_path / "runtime",
        "http://127.0.0.1:45678",
        "token",
        wps_app=tmp_path / "wpsoffice.app",
    )
    probe._owned_wps_processes = {201: _identity(201, "original-start")}
    monkeypatch.setattr(
        runtime,
        "read_wps_process_identity",
        lambda pid, app, **kwargs: _identity(pid, "reused-start"),
    )
    signals = []
    monkeypatch.setattr(runtime.os, "kill", lambda pid, action: signals.append((pid, action)))

    probe.close()

    assert signals == []


def test_preexisting_young_wps_is_never_claimed_by_elapsed_age(monkeypatch, tmp_path):
    probe = runtime.ProbeRuntime(
        tmp_path,
        tmp_path / "runtime",
        "http://127.0.0.1:45678",
        "token",
        wps_app=tmp_path / "wpsoffice.app",
    )
    preexisting = _identity(101)
    probe._wps_processes_before = {101: preexisting}
    probe._owned_wps_processes = {}
    signals = []
    monkeypatch.setattr(runtime.os, "kill", lambda pid, action: signals.append((pid, action)))

    probe.close()

    assert signals == []


@posix_only
def test_start_servers_hosts_only_selected_profile_without_wpsjs_debug(
    monkeypatch, tmp_path: Path
):
    hosted = []

    class Server:
        def __init__(self, profile_root, port):
            hosted.append((Path(profile_root), port, "created"))

        def start(self):
            hosted.append((hosted[-1][0], hosted[-1][1], "started"))

        def close(self):
            hosted.append((hosted[0][0], hosted[0][1], "closed"))

    monkeypatch.setattr(runtime, "ProfileServer", Server)
    monkeypatch.setattr(
        runtime,
        "find_node",
        lambda *args, **kwargs: pytest.fail("profile hosting must not resolve Node"),
    )
    monkeypatch.setattr(
        runtime,
        "find_wpsjs_cli",
        lambda *args, **kwargs: pytest.fail("profile hosting must not invoke wpsjs"),
    )
    publish = tmp_path / "publish.xml"
    publish.write_text("<jsplugins/>", encoding="utf-8")
    probe = runtime.ProbeRuntime(
        tmp_path,
        tmp_path / "random-runtime-a",
        "http://127.0.0.1:45678",
        "token",
        publish_xml=publish,
        staging_root=tmp_path / "stable" / "WPSComposer",
        components={"writer"},
    )
    probe.runtime_dir.mkdir()
    profile = tmp_path / "profiles" / "writer"
    profile.mkdir(parents=True)
    (profile / "index.html").write_text("ready", encoding="utf-8")
    probe.profiles["writer"] = profile
    monkeypatch.setattr(probe, "_wait_for_server", lambda *args: None)

    try:
        probe.start_servers()
        entries = list(ET.parse(publish).getroot())
        assert [entry.attrib["name"] for entry in entries] == [
            "wpscomposer-phase0-writer"
        ]
        assert entries[0].attrib["url"] == "http://127.0.0.1:3889/"
    finally:
        probe.close()

    assert hosted == [
        (profile, 3889, "created"),
        (profile, 3889, "started"),
        (profile, 3889, "closed"),
    ]


@posix_only
def test_selected_runtime_removes_all_stale_managed_entries_and_restores_bytes(
    monkeypatch, tmp_path: Path
):
    original = (
        b'<jsplugins><jspluginonline name="user-plugin" url="http://user/"/>'
        b'<jspluginonline name="wpscomposer-phase0-writer" url="http://old-writer/"/>'
        b'<jspluginonline name="wpscomposer-phase0-presentation" '
        b'url="http://old-presentation/"/>'
        b'<jspluginonline name="wpscomposer-phase0-spreadsheet" '
        b'url="http://old-spreadsheet/"/></jsplugins>'
    )
    publish = tmp_path / "publish.xml"
    publish.write_bytes(original)

    class Server:
        def __init__(self, profile_root, port):
            pass

        def start(self):
            pass

        def close(self):
            pass

    monkeypatch.setattr(runtime, "ProfileServer", Server)
    probe = runtime.ProbeRuntime(
        tmp_path,
        tmp_path / "runtime",
        "http://127.0.0.1:45678",
        "token",
        publish_xml=publish,
        staging_root=tmp_path / "stable" / "WPSComposer",
        components={"writer"},
    )
    probe.runtime_dir.mkdir()
    writer_profile = tmp_path / "profiles" / "writer"
    writer_profile.mkdir(parents=True)
    probe.profiles["writer"] = writer_profile
    monkeypatch.setattr(probe, "_wait_for_server", lambda *args: None)

    probe.start_servers()
    during = list(ET.parse(publish).getroot())
    assert [entry.attrib["name"] for entry in during] == [
        "user-plugin",
        "wpscomposer-phase0-writer",
    ]
    assert during[0].attrib["url"] == "http://user/"
    assert during[1].attrib["url"] == "http://127.0.0.1:3889/"
    recovery = json.loads(
        (probe.recovery_dir / "registration.json").read_text(encoding="utf-8")
    )
    assert set(recovery["managedNames"]) == {
        "wpscomposer-phase0-writer",
        "wpscomposer-phase0-presentation",
        "wpscomposer-phase0-spreadsheet",
    }

    probe.close()

    assert publish.read_bytes() == original


def test_runtime_rejects_invalid_component_subset_before_side_effects(tmp_path: Path):
    runtime_dir = tmp_path / "runtime"
    staging_root = tmp_path / "stable" / "WPSComposer"

    with pytest.raises(ValueError, match="Unknown component"):
        runtime.ProbeRuntime(
            tmp_path,
            runtime_dir,
            "http://127.0.0.1:45678",
            "token",
            staging_root=staging_root,
            components={"writer", "rogue"},
        )

    assert not runtime_dir.exists()
    assert not staging_root.exists()


def test_runtime_requires_nonempty_component_subset(tmp_path: Path):
    with pytest.raises(ValueError, match="at least one component"):
        runtime.ProbeRuntime(
            tmp_path,
            tmp_path / "runtime",
            "http://127.0.0.1:45678",
            "token",
            components=set(),
        )


def test_runtime_preflight_checks_only_selected_component_port(monkeypatch, tmp_path):
    app = tmp_path / "wpsoffice.app"
    app.mkdir()
    checked = []
    monkeypatch.setattr(runtime.platform, "system", lambda: "Darwin")
    monkeypatch.setattr(runtime, "_require_free_port", checked.append)
    probe = runtime.ProbeRuntime(
        tmp_path,
        tmp_path / "runtime",
        "http://127.0.0.1:45678",
        "token",
        wps_app=app,
        components={"presentation"},
    )

    probe._preflight()

    assert checked == [3890]


def test_prepare_profiles_builds_only_selected_components(monkeypatch, tmp_path):
    built = []

    def build(assets, profiles_root, component, *args):
        built.append(component)
        profile = profiles_root / component
        profile.mkdir(parents=True)
        return profile

    monkeypatch.setattr(runtime, "build_profile", build)
    probe = runtime.ProbeRuntime(
        tmp_path,
        tmp_path / "runtime",
        "http://127.0.0.1:45678",
        "token",
        components={"spreadsheet"},
    )
    probe.runtime_dir.mkdir()

    profiles = probe.prepare_profiles()

    assert built == ["spreadsheet"]
    assert set(profiles) == {"spreadsheet"}


@posix_only
def test_stale_registration_recovers_across_random_runtime_roots_before_preflight(
    monkeypatch, tmp_path: Path
):
    publish = tmp_path / "publish.xml"
    original = b"<jsplugins><original/></jsplugins>"
    publish.write_bytes(original)
    stable_root = tmp_path / "stable" / "WPSComposer"
    recovery = stable_root.parent / ".wpscomposer-runtime/registration-recovery"
    crashed = RegistrationSnapshot.capture(publish, recovery)
    runtime.install_registration_entries(
        crashed,
        {"writer": {"addon_type": "wps", "port": 3889}},
        session_nonce="crashed-session",
        client_credentials=runtime.derive_client_credentials("private-crashed"),
    )

    probe = runtime.ProbeRuntime(
        tmp_path,
        tmp_path / "different-random-runtime",
        "http://127.0.0.1:45678",
        "token",
        publish_xml=publish,
        staging_root=stable_root,
    )
    monkeypatch.setattr(
        probe,
        "_preflight",
        lambda: publish.read_bytes() == original
        or pytest.fail("recovery must happen before port preflight"),
    )
    monkeypatch.setattr(runtime, "list_wps_processes", lambda app, **kwargs: {})

    with probe:
        pass


def test_registration_restore_merges_external_concurrent_changes(tmp_path: Path):
    publish = tmp_path / "publish.xml"
    publish.write_text(
        '<jsplugins><jspluginonline name="original" url="http://old/"/></jsplugins>',
        encoding="utf-8",
    )
    snapshot = RegistrationSnapshot.capture(publish, tmp_path / "recovery")
    runtime.install_registration_entries(
        snapshot,
        {"writer": {"addon_type": "wps", "port": 3889}},
        session_nonce="nonce-a",
        client_credentials=runtime.derive_client_credentials("private-a"),
    )
    tree = ET.parse(publish)
    ET.SubElement(
        tree.getroot(),
        "jspluginonline",
        {"name": "external", "url": "http://external/"},
    )
    tree.write(publish, encoding="utf-8", xml_declaration=True)

    snapshot.restore()

    names = {element.attrib.get("name") for element in ET.parse(publish).getroot()}
    assert names == {"original", "external"}


def test_registration_restore_uses_latest_prewrite_base_after_external_change(
    tmp_path: Path,
):
    publish = tmp_path / "publish.xml"
    original = b"<jsplugins><original/></jsplugins>"
    external = b'<jsplugins><original/><jspluginonline name="external"/></jsplugins>'
    publish.write_bytes(original)
    snapshot = RegistrationSnapshot.capture(publish, tmp_path / "recovery")
    publish.write_bytes(external)

    runtime.install_registration_entries(
        snapshot,
        {"writer": {"addon_type": "wps", "port": 3889}},
        session_nonce="nonce-a",
        client_credentials=runtime.derive_client_credentials("private-a"),
    )
    snapshot.restore()

    assert publish.read_bytes() == external


@pytest.mark.parametrize("capture_existed", [True, False])
def test_installed_crash_recovery_uses_latest_prewrite_base(
    tmp_path: Path, capture_existed: bool
):
    publish = tmp_path / "publish.xml"
    if capture_existed:
        publish.write_bytes(b"<jsplugins><original/></jsplugins>")
    recovery = tmp_path / "recovery"
    snapshot = RegistrationSnapshot.capture(publish, recovery)
    external = b'<jsplugins><jspluginonline name="external"/></jsplugins>'
    publish.write_bytes(external)

    runtime.install_registration_entries(
        snapshot,
        {"writer": {"addon_type": "wps", "port": 3889}},
        session_nonce="nonce-a",
        client_credentials=runtime.derive_client_credentials("private-a"),
    )
    RegistrationSnapshot._recover_stale(recovery)

    assert publish.read_bytes() == external
    assert not recovery.exists()


def test_registration_install_retries_concurrent_external_edit(
    monkeypatch, tmp_path: Path
):
    publish = tmp_path / "publish.xml"
    publish.write_text("<jsplugins><original/></jsplugins>", encoding="utf-8")
    snapshot = RegistrationSnapshot.capture(publish, tmp_path / "recovery")
    original_write = runtime._atomic_write
    raced = False

    def racing_write(path, content, mode, *, expected=None):
        nonlocal raced
        if not raced and path == publish:
            raced = True
            path.write_text(
                '<jsplugins><original/><jspluginonline name="external"/></jsplugins>',
                encoding="utf-8",
            )
        if expected is None:
            return original_write(path, content, mode)
        return original_write(path, content, mode, expected=expected)

    monkeypatch.setattr(runtime, "_atomic_write", racing_write)

    runtime.install_registration_entries(
        snapshot,
        {"writer": {"addon_type": "wps", "port": 3889}},
        session_nonce="nonce-a",
        client_credentials=runtime.derive_client_credentials("private-a"),
    )

    names = {element.attrib.get("name") for element in ET.parse(publish).getroot()}
    assert "external" in names


def test_activate_component_does_not_relaunch_one_component(
    monkeypatch, tmp_path: Path
):
    probe_root = tmp_path / "probe"
    resource_dir = probe_root / "node_modules/wpsjs/src/lib/res"
    resource_dir.mkdir(parents=True)
    (resource_dir / "wpsDemo.docx").write_bytes(b"fixture")
    _install_writer_activation_seed(probe_root)
    probe = runtime.ProbeRuntime(
        probe_root,
        tmp_path / "runtime",
        "http://127.0.0.1:45678",
        "token",
        wps_app=tmp_path / "wpsoffice.app",
    )
    probe.staging_dir = tmp_path / "container" / "session-1"
    probe.staging_dir.mkdir(parents=True)
    commands = []
    monkeypatch.setattr(
        runtime.subprocess,
        "run",
        lambda command, **kwargs: commands.append(command),
    )

    first = probe.activate_component("writer")
    second = probe.activate_component("writer")

    assert first == second
    assert first.parent == probe.staging_dir / "fixtures"
    assert first.read_bytes() == NATIVE_WRITER_BLANK.read_bytes()
    assert commands == [["open", "-a", str(probe.wps_app), str(first)]]


def test_writer_activation_uses_native_blank_and_registers_retained_claim(
    monkeypatch, tmp_path: Path
):
    probe_root = tmp_path / "probe"
    source = probe_root / "resources/writer-blank.docx"
    source.parent.mkdir(parents=True)
    source.write_bytes(b"native blank")
    probe = runtime.ProbeRuntime(
        probe_root,
        tmp_path / "runtime",
        "http://127.0.0.1:45678",
        "token",
        wps_app=tmp_path / "wpsoffice.app",
        components={"writer"},
    )
    probe.staging_dir = tmp_path / "container/session-1"
    probe.staging_dir.mkdir(parents=True)
    profile = tmp_path / "profile"
    profile.mkdir()
    (profile / "session.json").write_text("{}", encoding="utf-8")
    probe.profiles["writer"] = profile
    commands = []
    monkeypatch.setattr(
        runtime, "clone_activation_document",
        lambda root, directory, component: (
            directory / "wpscomposer-writer-blank.docx"
        ),
    )
    target = probe.staging_dir / "fixtures/wpscomposer-writer-blank.docx"
    target.parent.mkdir()
    target.write_bytes(b"native blank")
    monkeypatch.setattr(runtime.subprocess, "run", lambda command, **kwargs: commands.append(command))

    activated = probe.activate_component("writer", retain=True)

    assert activated == target.resolve()
    session = json.loads((profile / "session.json").read_text(encoding="utf-8"))
    assert session["activationDocument"] == str(target.resolve())
    assert session["retainActivationDocument"] is True
    assert commands == [["open", "-a", str(probe.wps_app), str(target.resolve())]]


@pytest.mark.parametrize("case", ["external", "symlink", "wrong-extension"])
def test_writer_activation_rejects_unowned_document_before_launch(
    monkeypatch, tmp_path: Path, case: str
):
    probe = runtime.ProbeRuntime(
        tmp_path / "probe", tmp_path / "runtime", "http://bridge", "token",
        wps_app=tmp_path / "wpsoffice.app", components={"writer"},
    )
    probe.staging_dir = tmp_path / "session"
    probe.staging_dir.mkdir()
    profile = tmp_path / "profile"
    profile.mkdir()
    (profile / "session.json").write_text("{}", encoding="utf-8")
    probe.profiles["writer"] = profile
    if case == "external":
        candidate = tmp_path / "outside.docx"
        candidate.write_bytes(b"x")
    elif case == "symlink":
        external = tmp_path / "outside.docx"
        external.write_bytes(b"x")
        candidate = probe.staging_dir / "owned.docx"
        candidate.symlink_to(external)
    else:
        candidate = probe.staging_dir / "owned.pptx"
        candidate.write_bytes(b"x")
    monkeypatch.setattr(runtime.subprocess, "run", lambda *a, **k: pytest.fail("must not launch"))

    with pytest.raises(ValueError, match="activation document"):
        probe.activate_component("writer", activation_document=candidate)


def test_activate_component_uses_launchservices(monkeypatch, tmp_path: Path):
    probe_root = tmp_path / "probe"
    resource_dir = probe_root / "node_modules/wpsjs/src/lib/res"
    resource_dir.mkdir(parents=True)
    (resource_dir / "wpsDemo.docx").write_bytes(b"fixture")
    _install_writer_activation_seed(probe_root)
    probe = runtime.ProbeRuntime(
        probe_root,
        tmp_path / "runtime",
        "http://127.0.0.1:45678",
        "token",
        wps_app=tmp_path / "wpsoffice.app",
    )
    probe.staging_dir = tmp_path / "container" / "session-1"
    probe.staging_dir.mkdir(parents=True)
    commands = []
    monkeypatch.setattr(
        runtime.subprocess,
        "run",
        lambda command, **kwargs: commands.append(command),
    )

    target = probe.activate_component("writer")

    assert commands == [["open", "-a", str(probe.wps_app), str(target)]]
    assert probe._owned_wps_processes == {}


def _probe_with_writer_fixture(tmp_path: Path) -> runtime.ProbeRuntime:
    probe_root = tmp_path / "probe"
    resource_dir = probe_root / "node_modules/wpsjs/src/lib/res"
    resource_dir.mkdir(parents=True)
    (resource_dir / "wpsDemo.docx").write_bytes(b"fixture")
    _install_writer_activation_seed(probe_root)
    probe = runtime.ProbeRuntime(
        probe_root,
        tmp_path / "runtime",
        "http://127.0.0.1:45678",
        "token",
        wps_app=tmp_path / "wpsoffice.app",
    )
    probe.staging_dir = tmp_path / "container" / "session-1"
    probe.staging_dir.mkdir(parents=True)
    return probe


def test_activate_component_propagates_launchservices_failure(
    monkeypatch, tmp_path: Path
):
    probe = _probe_with_writer_fixture(tmp_path)
    failure = OSError("launch failed")
    commands = []

    def fail(command, **kwargs):
        commands.append(command)
        raise failure

    monkeypatch.setattr(runtime.subprocess, "run", fail)

    with pytest.raises(OSError) as caught:
        probe.activate_component("writer")

    assert caught.value is failure
    assert commands == [[
        "open",
        "-a",
        str(probe.wps_app),
        str(probe.staging_dir / "fixtures/wpscomposer-writer-blank.docx"),
    ]]
