"""``--resave-hwpx``: HWPX input re-saved as HWPX beside it, never over it."""

from pathlib import Path

import pytest

from fakes import HWPX_STUB, FakeBackend, RecordingSink

from hwp2pdf import cli, config, jobs
from hwp2pdf.constants import applicable_output_formats, is_resaved_hwpx, output_path_for
from hwp2pdf.i18n import translate


def make_files(folder, *names):
    for name in names:
        (folder / name).write_bytes(b"original")
    return folder


def run(target, backend=None, **overrides):
    options = dict(
        target=str(target),
        recursive=True,
        overwrite=True,
        use_safe_copy=False,
        force_one_page=True,
        output_formats=("HWPX",),
        lang="ko",
        resave_hwpx=True,
    )
    options.update(overrides)
    sink = RecordingSink()
    backend = backend or FakeBackend()
    jobs.run_batch(sink, backend, **options)
    return sink, backend


def test_hwpx_to_hwpx_is_planned_only_with_resave():
    assert applicable_output_formats("a.hwpx", ("PDF", "HWPX")) == ("PDF",)
    assert applicable_output_formats("a.hwpx", ("PDF", "HWPX"), True) == ("PDF", "HWPX")
    assert applicable_output_formats("a.hwp", ("HWPX",), True) == ("HWPX",)


def test_a_resaved_file_is_never_resaved_again():
    assert is_resaved_hwpx("a.resaved.hwpx")
    assert is_resaved_hwpx("A.RESAVED.HWPX")
    assert not is_resaved_hwpx("a.hwpx")
    assert applicable_output_formats("a.resaved.hwpx", ("PDF", "HWPX"), True) == ("PDF",)


def test_output_path_keeps_the_source_out_of_reach():
    assert output_path_for(Path("d/a.hwpx"), "HWPX") == Path("d/a.resaved.hwpx")
    assert output_path_for(Path("d/a.hwp"), "HWPX") == Path("d/a.hwpx")
    assert output_path_for(Path("d/a.hwpx"), "PDF") == Path("d/a.pdf")
    assert output_path_for(Path("d/a.b.hwpx"), "HWPX") == Path("d/a.b.resaved.hwpx")


def test_resave_writes_beside_the_original(tmp_path):
    make_files(tmp_path, "modern.hwpx", "legacy.hwp")

    sink, backend = run(tmp_path)

    assert backend.converted == [("legacy.hwp", "HWPX"), ("modern.hwpx", "HWPX")]
    assert (tmp_path / "modern.hwpx").read_bytes() == b"original"
    assert (tmp_path / "modern.resaved.hwpx").read_bytes() == HWPX_STUB
    assert (tmp_path / "legacy.hwpx").read_bytes() == HWPX_STUB
    assert sink.done()[:3] == (2, 0, 0)


def test_rerunning_a_folder_does_not_stack_resaves(tmp_path):
    make_files(tmp_path, "modern.hwpx")
    run(tmp_path)
    _sink, backend = run(tmp_path)

    assert backend.converted == [("modern.hwpx", "HWPX")]
    assert not (tmp_path / "modern.resaved.resaved.hwpx").exists()


def test_without_resave_hwpx_input_is_still_left_alone(tmp_path):
    make_files(tmp_path, "modern.hwpx")

    sink, backend = run(tmp_path, resave_hwpx=False)

    assert sink.of_kind("error") == [translate("ko", "no_applicable_outputs")]
    assert backend.converted == []


def test_staged_resave_opens_and_saves_different_files(tmp_path, monkeypatch):
    staging = tmp_path / "staging"
    monkeypatch.setattr(jobs.paths, "temp_workdir", lambda: staging)
    source = tmp_path / "docs"
    source.mkdir()
    make_files(source, "modern.hwpx")

    seen = {}
    backend = FakeBackend(on_convert=lambda job: seen.update(open=job.open_path, save=job.save_path))
    run(source, backend=backend, use_safe_copy=True)

    assert seen["open"].parent == staging and seen["save"].parent == staging
    assert seen["open"] != seen["save"]
    assert seen["save"].name.endswith(".resaved.hwpx")
    assert (source / "modern.hwpx").read_bytes() == b"original"
    assert (source / "modern.resaved.hwpx").read_bytes() == HWPX_STUB


def test_an_output_path_equal_to_the_source_is_refused(tmp_path, monkeypatch):
    make_files(tmp_path, "modern.hwpx")
    monkeypatch.setattr(jobs, "output_path_for", lambda src, _fmt: Path(src))

    sink, backend = run(tmp_path)

    assert backend.converted == []
    assert (tmp_path / "modern.hwpx").read_bytes() == b"original"
    assert sink.done()[:3] == (0, 0, 1)


def test_cli_flag_implies_hwpx_output():
    args = cli.build_parser().parse_args(["t.hwpx", "--resave-hwpx"])
    assert args.resave_hwpx
    assert cli.selected_formats(args) == ("HWPX",)
    args = cli.build_parser().parse_args(["t.hwpx", "--pdf", "--resave-hwpx"])
    assert cli.selected_formats(args) == ("PDF", "HWPX")
    assert cli.selected_formats(cli.build_parser().parse_args(["t.hwpx", "--hwpx", "--resave-hwpx"])) == ("HWPX",)


def test_cli_refuses_resave_on_a_server(tmp_path, monkeypatch, capsys):
    monkeypatch.delenv("HWP2PDF_LOCAL", raising=False)
    monkeypatch.setattr(config, "server_settings", lambda: {"url": "", "token": "", "transport": "auto"})
    src = make_files(tmp_path, "a.hwpx") / "a.hwpx"

    with pytest.raises(SystemExit) as exc:
        cli.main([str(src), "--resave-hwpx", "--server", "http://127.0.0.1:9"])

    assert exc.value.code == 1
    assert "--resave-hwpx is local only" in capsys.readouterr().err


def test_cli_passes_resave_to_the_batch(tmp_path, monkeypatch):
    monkeypatch.setenv("HWP2PDF_LOCAL", "1")
    monkeypatch.setattr(cli, "prepare_hwp_processes", lambda _args: None)
    monkeypatch.setattr(cli, "create_backend", lambda *_a, **_k: FakeBackend())
    src = make_files(tmp_path, "a.hwpx") / "a.hwpx"

    assert cli.main([str(src), "--resave-hwpx"]) == 0
    assert (tmp_path / "a.resaved.hwpx").read_bytes() == HWPX_STUB
    assert src.read_bytes() == b"original"
