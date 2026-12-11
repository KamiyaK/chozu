# -*- coding: utf-8 -*-
"""ログ・エラー・ヘルプの多言語化(i18n.tr と messages/<lang>.toml)のテスト。

- コード中の tr("原文") がすべて英訳を持つこと(訳し忘れ・原文だけ直した、を検出)
- 英訳の埋め込み({name} など)が原文と同じこと
- CLI の言語の決まり方(--lang > CHOZU_LANG > OS)
- 出力ファイル(CSV見出し・_ng.csv の1行目)は環境の言語で変わらないこと
- --lang en でヘルプ・エラーに日本語が残らないこと
"""

import ast
import re
import tomllib
from pathlib import Path

import pytest

import chozu
from chozu import cli, i18n

SRC = Path(chozu.__file__).parent
EN = SRC / "i18n" / "messages" / "en.toml"
JP = re.compile(r"[぀-ヿ一-鿿]")
PLACEHOLDER = re.compile(r"(?<!\{)\{(\w*(?:![rsa])?(?::[^{}]*)?)\}(?!\})")


def _source_msgids() -> dict[str, str]:
    """コード中の tr("...") の第1引数(文字列リテラル)と、その場所。"""
    ids: dict[str, str] = {}
    for p in sorted(SRC.rglob("*.py")):
        for n in ast.walk(ast.parse(p.read_text(encoding="utf-8"))):
            if (isinstance(n, ast.Call) and getattr(n.func, "id", None) == "tr"
                    and n.args and isinstance(n.args[0], ast.Constant)
                    and isinstance(n.args[0].value, str)):
                ids.setdefault(n.args[0].value, f"{p.name}:{n.lineno}")
    return ids


def _dynamic_msgids() -> set[str]:
    """表に原文で持ち、使うときに tr() で訳している文言。"""
    from chozu import formats
    out = set(formats._KIND_LABEL.values())
    for _rx, label, harm in formats._KNOWN_UNSUPPORTED:
        out |= {label, harm}
    return out


def _en_entries() -> list[dict]:
    with open(EN, "rb") as f:
        return tomllib.load(f)["m"]


def _placeholders(s: str) -> list[str]:
    return sorted(PLACEHOLDER.findall(s.replace("{{", "").replace("}}", "")))


def test_every_message_has_english():
    en = {e["ja"] for e in _en_entries()}
    missing = {k: at for k, at in _source_msgids().items() if k not in en}
    missing.update({k: "(表)" for k in _dynamic_msgids() if k not in en})
    assert not missing, (
        "英訳がありません。src/chozu/i18n/messages/en.toml に足してください:\n"
        + "\n".join(f"  {at}: {k!r}" for k, at in missing.items()))


def test_no_stale_english_entries():
    """原文を直したのに en.toml の ja を直し忘れると、訳が使われなくなる。"""
    known = set(_source_msgids()) | _dynamic_msgids()
    stale = [e["ja"] for e in _en_entries() if e["ja"] not in known]
    assert not stale, "コードに無い原文の訳があります:\n" + "\n".join(
        f"  {s!r}" for s in stale)


def test_english_placeholders_match():
    bad = []
    for e in _en_entries():
        if not PLACEHOLDER.search(e["ja"].replace("{{", "").replace("}}", "")):
            continue                     # 埋め込みの無い文言は format しない
        if _placeholders(e["ja"]) != _placeholders(e["text"]):
            bad.append((e["ja"], e["text"]))
        if e["ja"].count("%%") != e["text"].count("%%"):
            bad.append((e["ja"], e["text"]))     # argparse の help
    assert not bad, bad


def test_no_duplicate_entries():
    seen = [e["ja"] for e in _en_entries()]
    assert len(seen) == len(set(seen))


# ---- 言語の決まり方 --------------------------------------------------------

@pytest.mark.parametrize("argv,env,lang,expected", [
    (["--lang", "en", "check", "x"], {"CHOZU_LANG": "ja"}, "ja_JP.UTF-8", "en"),
    (["check", "x", "--lang=ja"], {"CHOZU_LANG": "en"}, "en_US.UTF-8", "ja"),
    (["check", "x"], {"CHOZU_LANG": "en"}, "ja_JP.UTF-8", "en"),
    (["check", "x"], {}, "ja_JP.UTF-8", "ja"),
    (["check", "x"], {}, "en_US.UTF-8", "en"),
    (["check", "x"], {}, "C.UTF-8", "en"),       # 日本語と分からなければ英語
    (["--lang", "xx", "check"], {}, "ja_JP.UTF-8", "ja"),   # 未対応は無視
])
def test_resolve_cli_language(monkeypatch, argv, env, lang, expected):
    for var in ("CHOZU_LANG", "LC_ALL", "LC_MESSAGES"):
        monkeypatch.delenv(var, raising=False)
    for k, v in env.items():
        monkeypatch.setenv(k, v)
    monkeypatch.setenv("LANG", lang)
    assert i18n.resolve_cli_language(argv) == expected


def test_output_language_ignores_os(monkeypatch):
    monkeypatch.delenv("CHOZU_LANG", raising=False)
    monkeypatch.setenv("LANG", "en_US.UTF-8")
    assert i18n.output_language(None) == "ja"
    assert i18n.output_language("en") == "en"
    monkeypatch.setenv("CHOZU_LANG", "en")
    assert i18n.output_language(None) == "en"


def test_tr_falls_back_to_source():
    i18n.set_language("en")
    assert i18n.tr("この文言には訳がない {n}", n=1) == "この文言には訳がない 1"
    assert i18n.tr("{ 波かっこだけ }") == "{ 波かっこだけ }"


# ---- CLI ------------------------------------------------------------------

def _run(capsys, *argv):
    code = cli.main(list(argv))
    out = capsys.readouterr()
    return code, out.out, out.err


def test_cli_error_in_english(capsys, tmp_path):
    code, _out, err = _run(capsys, "check", str(tmp_path / "nope.toml"),
                           "--lang", "en")
    assert code != 0 or "File not found" in err or "File not found" in _out
    assert not JP.search(err.replace(str(tmp_path), ""))


def test_cli_extract_messages_english_but_csv_japanese(capsys, monkeypatch,
                                                      tmp_path, caplog):
    """英語の環境で動かしても、出力ファイルの中身は変わらない。"""
    monkeypatch.delenv("CHOZU_LANG", raising=False)
    monkeypatch.setenv("LANG", "en_US.UTF-8")
    root = Path(__file__).resolve().parents[1] / "examples"
    xlsx, toml = root / "realistic_sample.xlsx", root / "realistic_sample.toml"
    if not xlsx.exists():
        pytest.skip("examples/realistic_sample.* がありません")
    caplog.set_level("INFO")
    code, _out, _err = _run(capsys, "extract", str(xlsx), "SPEC",
                            "--toml", str(toml), "--out-dir", str(tmp_path))
    assert code == 0
    assert any(r.getMessage().startswith("Done:") for r in caplog.records)
    lines = (tmp_path / "output_SPEC_ng.csv").read_text(
        encoding="utf-8-sig").splitlines()
    assert "(更新 " in lines[0]                 # 1行目の刻印は常に同じ文言
    assert lines[1].startswith("シート名,")     # 見出しは明示しない限り ja


def test_cli_extract_lang_en_switches_csv_too(capsys, tmp_path):
    root = Path(__file__).resolve().parents[1] / "examples"
    xlsx, toml = root / "realistic_sample.xlsx", root / "realistic_sample.toml"
    if not xlsx.exists():
        pytest.skip("examples/realistic_sample.* がありません")
    code, _o, _e = _run(capsys, "extract", str(xlsx), "SPEC", "--toml",
                        str(toml), "--out-dir", str(tmp_path), "--lang", "en")
    assert code == 0
    lines = (tmp_path / "output_SPEC_ng.csv").read_text(
        encoding="utf-8-sig").splitlines()
    assert lines[1].startswith("Sheet,")


HELP_COMMANDS = [[], ["extract"], ["preview"], ["check"], ["fmt"], ["dump"],
                 ["try"], ["diff"], ["formats"], ["init"], ["agent-guide"]]


@pytest.mark.parametrize("cmd", HELP_COMMANDS, ids=lambda c: c[0] if c else "top")
def test_help_has_no_japanese_in_english(capsys, cmd):
    try:
        cli.main(["--lang", "en", *cmd, "--help"] if cmd else ["--lang", "en"])
    except SystemExit:
        pass                                    # argparse の --help は exit(0)
    out = capsys.readouterr().out
    assert out
    left = [line for line in out.splitlines() if JP.search(line)]
    assert not left, left
