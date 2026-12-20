# -*- coding: utf-8 -*-
"""文書(USER_GUIDE / AGENT_REFERENCE)と実装の突き合わせ。

文書の直し漏れは人の手ではよく起きる(オプション表の取り違え、
申告の種類の追加漏れ、古い表現の残り)。ここで仕組みとして防ぐ。

方針:
- 実装側(argparse のヘルプ、NOTICE_KINDS、check のコード)を正とし、
  文書の表と双方向に比べる
- 表に載せない意図的な例外は、このファイルの例外リストに理由つきで書く
- 表の見つけ方が文書の形の変化で外れたら、黙って通さず落ちるようにする
"""

import re
import subprocess
import sys
from pathlib import Path

import pytest

from chozu import core

ROOT = Path(__file__).resolve().parents[1]
GUIDE = (ROOT / "docs" / "USER_GUIDE.md").read_text(encoding="utf-8")
AGENT = (ROOT / "docs" / "AGENT_REFERENCE.md").read_text(encoding="utf-8")

_OPT_RE = re.compile(r"(?<![\w`-])(--?[a-zA-Z][\w-]*)")

#: どのコマンドのヘルプにも出るが、表には載せないもの
_ALWAYS_HIDDEN = {"-h", "--help"}


def _cli_options(cmd: str) -> set:
    """`chozu <cmd> --help` に出るオプション(実装が正)。"""
    out = subprocess.run(
        [sys.executable, "-c",
         "import sys; from chozu import cli; sys.exit(cli.main(sys.argv[1:]))",
         cmd, "--help"],
        capture_output=True, text=True, encoding="utf-8",
        env={**__import__("os").environ, "CHOZU_LANG": "en"})
    assert out.returncode == 0, out.stderr
    text = out.stdout
    # 「-o OUT, --out OUT」のような別名は、短い方に寄せる(文書は -o で書く)
    alias = dict((lng, sht) for sht, lng in
                 re.findall(r"^\s+(-[a-zA-Z])\b[^,\n]*, (--[\w-]+)", text, re.M))
    usage = text.split("\n", 1)[1] if text.startswith("usage") else text
    opts = {alias.get(o, o) for o in _OPT_RE.findall(usage)}
    return opts - _ALWAYS_HIDDEN - {"-c"}   # -c は「python -c」で起動した名残


# ---------------------------------------------------------------------------
# 1. CLI オプション
# ---------------------------------------------------------------------------

#: AGENT_REFERENCE §5 の構文に載せないもの(理由つき)
_AGENT_EXCEPTIONS: dict = {
}

#: USER_GUIDE のコマンドの節(見出し) → 最初の「オプション」表を見る
_GUIDE_SECTIONS = {
    "extract": "### 3.1 `extract`",
    "preview": "### 3.2 `preview`",
    "init": "### 3.3 `init`",
    "check": "### 3.4 `check`",
    "formats": "### 3.4b `formats`",
    "dump": "#### `dump`",
    "try": "#### `try`",
    "diff": "#### `diff`",
    "report": "#### `report`",
}

#: USER_GUIDE の表に載せないもの(理由つき)
_GUIDE_EXCEPTIONS: dict = {
}


def _agent_syntax(cmd: str) -> set:
    """AGENT_REFERENCE §5 の構文ブロックから、そのコマンドの行(続き行込み)。"""
    m = re.search(r"## 5\. CLI\s*\n+```\n(.*?)```", AGENT, re.S)
    assert m, "AGENT_REFERENCE §5 の構文ブロックが見つかりません"
    lines, cur = {}, None
    for line in m.group(1).splitlines():
        head = re.match(r"chozu ([\w-]+)", line)
        if head:
            cur = head.group(1)
            lines[cur] = line[head.end():]
        elif cur:
            lines[cur] += line
    assert cmd in lines, f"§5 に chozu {cmd} の行がありません"
    return set(_OPT_RE.findall(lines[cmd]))


def _guide_table(cmd: str) -> set:
    heading = _GUIDE_SECTIONS[cmd]
    start = GUIDE.find(heading)
    assert start >= 0, f"USER_GUIDE に見出し {heading!r} がありません"
    level = heading.split(" ", 1)[0]          # ### か ####
    nxt = min((i for i in (GUIDE.find("\n### ", start + 1),
                            GUIDE.find("\n" + level + " ", start + 1)) if i > 0),
              default=len(GUIDE))
    sec = GUIDE[start:nxt]
    m = re.search(r"\| オプション \|.*?\n((?:\|.*\n)+)", sec)
    assert m, f"{heading} の節にオプション表がありません"
    opts = set()
    for row in m.group(1).splitlines()[1:]:
        first = row.split("|")[1]
        opts |= set(_OPT_RE.findall(first.replace("`", " ")))
    return opts


CLI_COMMANDS = ["extract", "preview", "check", "dump", "try", "diff",
                "formats", "init", "fmt", "agent-guide", "report"]


@pytest.mark.parametrize("cmd", CLI_COMMANDS)
def test_agent_reference_cli_syntax_matches(cmd):
    impl = _cli_options(cmd)
    doc = _agent_syntax(cmd)
    hidden = set(_AGENT_EXCEPTIONS.get(cmd, ()))
    assert doc - impl == set(), f"§5 にあるが実装に無い: {sorted(doc - impl)}"
    assert impl - doc - hidden == set(), \
        f"実装にあるが §5 に無い: {sorted(impl - doc - hidden)}"


@pytest.mark.parametrize("cmd", sorted(_GUIDE_SECTIONS))
def test_user_guide_option_tables_match(cmd):
    impl = _cli_options(cmd)
    doc = _guide_table(cmd)
    hidden = set(_GUIDE_EXCEPTIONS.get(cmd, ()))
    assert doc - impl == set(), f"表にあるが実装に無い: {sorted(doc - impl)}"
    assert impl - doc - hidden == set(), \
        f"実装にあるが表に無い: {sorted(impl - doc - hidden)}"


# ---------------------------------------------------------------------------
# 2. 値の申告の種類
# ---------------------------------------------------------------------------

def _notice_table(text: str) -> set:
    return set(re.findall(r"^\| `((?:date|format|range)-[a-z0-9-]+)` \|", text, re.M))


@pytest.mark.parametrize("name,text", [("USER_GUIDE", GUIDE),
                                       ("AGENT_REFERENCE", AGENT)])
def test_notice_kinds_documented(name, text):
    assert _notice_table(text) == set(core.NOTICE_KINDS), name


# ---------------------------------------------------------------------------
# 3. check の指摘コード
# ---------------------------------------------------------------------------

def _check_codes() -> set:
    """check.py が _err / _warn に渡す code(4番目の引数)と、regex_findings の code。"""
    import ast
    src = (ROOT / "src" / "chozu" / "check.py").read_text(encoding="utf-8")
    codes = set()
    for node in ast.walk(ast.parse(src)):
        if not isinstance(node, ast.Call):
            continue
        name = getattr(node.func, "id", "")
        args = list(node.args)
        if name in ("_err", "_warn") and len(args) >= 4:
            cand = args[3]
        elif isinstance(node.func, ast.Name) and name == "" :
            continue
        else:
            continue
        if isinstance(cand, ast.Constant) and isinstance(cand.value, str):
            codes.add(cand.value)
    # regex_findings は (code, 文言, 修正案) のタプルで返す
    codes |= set(re.findall(r'^\s+"(regex-[a-z-]+)",', src, re.M))
    codes |= set(re.findall(r'"(regex-[a-z-]+)"', src))
    return {c for c in codes if c}


def test_check_codes_documented():
    codes = _check_codes()
    m = re.search(r"### 6\.2 .*?\n(.*?)\n### ", AGENT, re.S)
    assert m, "AGENT_REFERENCE §6.2 が見つかりません"
    documented = set()
    for row in re.findall(r"^\| (`[^|]*`) \| (?:ERROR|WARN|INFO)", m.group(1), re.M):
        documented |= set(re.findall(r"`([a-z]+(?:-[a-z0-9]+)+)`", row))
    assert documented, "AGENT_REFERENCE §6.2 の表が見つかりません"
    assert codes - documented == set(), f"表に無いコード: {sorted(codes - documented)}"
    assert documented - codes == set(), f"実装に無いコード: {sorted(documented - codes)}"


# ---------------------------------------------------------------------------
# 4. 古い表現(実際に残っていたものだけ)
# ---------------------------------------------------------------------------

_STALE = [
    "表示形式モード(2)",          # v3 以前の mode の番号
    "xlsx / xlsm 以外のファイル",  # .xls / .ods も読める
    "までは判定しません",          # check は正規表現の書き間違いも警告する
]


@pytest.mark.parametrize("phrase", _STALE)
def test_no_stale_phrases(phrase):
    for name, text in (("USER_GUIDE", GUIDE), ("AGENT_REFERENCE", AGENT)):
        assert phrase not in text, f"{name} に古い表現: {phrase}"
