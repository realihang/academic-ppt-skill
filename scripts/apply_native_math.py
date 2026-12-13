"""Turn $...$ LaTeX in slide text into native, editable Office Math equations.

Each shape that receives an equation is wrapped in mc:AlternateContent, the same
structure PowerPoint writes for its own equations: PowerPoint 2010+ and WPS show
the native equation (mc:Choice); viewers without Office Math, such as LibreOffice,
show a plain-text copy with sub- and superscripts (mc:Fallback). Shape ids, notes,
animations and links are kept. Run it as the last step, after finalize_presentation.py.
"""

from __future__ import annotations

import argparse
import copy
import json
import re
import unicodedata
from collections.abc import Callable
from pathlib import Path
from zipfile import BadZipFile, ZIP_DEFLATED, ZipFile

from lxml import etree as ET


P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS = {"p": P, "a": A, "m": M, "a14": A14, "mc": MC}
EMU_PER_PT = 12700
MAX_MACRO_CHARS = 65536
SizeLookup = Callable[[str | None, str | None, int], float | None]

SYMBOLS = {
    "le": "≤", "leq": "≤", "ge": "≥", "geq": "≥", "ne": "≠", "neq": "≠", "ll": "≪", "gg": "≫",
    "in": "∈", "notin": "∉", "ni": "∋", "subset": "⊂", "subseteq": "⊆", "supset": "⊃",
    "supseteq": "⊇", "cap": "∩", "cup": "∪", "setminus": "∖", "emptyset": "∅", "varnothing": "∅",
    "to": "→", "rightarrow": "→", "leftarrow": "←", "gets": "←", "mapsto": "↦",
    "Rightarrow": "⇒", "Leftarrow": "⇐", "Leftrightarrow": "⇔", "iff": "⇔", "implies": "⇒",
    "cdot": "·", "times": "×", "div": "÷", "pm": "±", "mp": "∓", "ast": "∗", "star": "⋆",
    "circ": "∘", "odot": "⊙", "oplus": "⊕", "otimes": "⊗", "sum": "∑", "prod": "∏", "int": "∫",
    "forall": "∀", "exists": "∃", "neg": "¬", "lnot": "¬", "wedge": "∧", "land": "∧",
    "vee": "∨", "lor": "∨", "nabla": "∇", "partial": "∂", "infty": "∞", "propto": "∝",
    "sim": "∼", "simeq": "≃", "approx": "≈", "equiv": "≡", "coloneqq": "≔", "perp": "⊥",
    "top": "⊤", "mid": "|", "parallel": "∥", "prime": "′", "dots": "…", "ldots": "…",
    "cdots": "⋯", "lVert": "‖", "rVert": "‖", "Vert": "‖", "langle": "⟨", "rangle": "⟩",
    "lbrace": "{", "rbrace": "}", "lfloor": "⌊", "rfloor": "⌋", "lceil": "⌈", "rceil": "⌉",
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ϵ", "varepsilon": "ε",
    "zeta": "ζ", "eta": "η", "theta": "θ", "vartheta": "ϑ", "iota": "ι", "kappa": "κ",
    "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ", "pi": "π", "varpi": "ϖ", "rho": "ρ",
    "varrho": "ϱ", "sigma": "σ", "varsigma": "ς", "tau": "τ", "upsilon": "υ", "phi": "ϕ",
    "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω", "Gamma": "Γ", "Delta": "Δ",
    "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ", "Pi": "Π", "Sigma": "Σ", "Upsilon": "Υ",
    "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω", "ell": "ℓ",
}
FUNCTIONS = {
    "max", "min", "sup", "inf", "lim", "log", "ln", "exp", "sin", "cos", "tan", "tanh",
    "sinh", "cosh", "arg", "det", "dim", "ker", "deg", "gcd", "Pr", "diag", "clip", "sgn",
}
SPACES = {",": " ", ":": " ", ";": " ", " ": " ", "quad": " ", "qquad": "  ", "!": ""}
ACCENTS = {"hat": "\u0302", "widehat": "\u0302", "bar": "\u0305", "overline": "\u0305",
           "tilde": "\u0303", "widetilde": "\u0303", "dot": "\u0307", "ddot": "\u0308",
           "vec": "\u20d7", "check": "\u030c"}
IGNORED = {"left", "right", "big", "Big", "bigg", "Bigg", "bigl", "bigr", "Bigl", "Bigr",
           "biggl", "biggr", "displaystyle", "textstyle", "limits", "nolimits"}
COLORS = {"blue": "084B99", "lightblue": "ECF2FE", "lightyellow": "FDFFEB", "gray": "7F7F7F",
          "grey": "7F7F7F", "black": "000000", "red": "C00000", "yellow": "FFFF00",
          "white": "FFFFFF"}
DOUBLE_STRUCK = {"C": "ℂ", "H": "ℍ", "N": "ℕ", "P": "ℙ", "Q": "ℚ", "R": "ℝ", "Z": "ℤ"}
SCRIPT = {"B": "ℬ", "E": "ℰ", "F": "ℱ", "H": "ℋ", "I": "ℐ", "L": "ℒ", "M": "ℳ", "R": "ℛ"}
CAMBRIA_PANOSE = "02040503050406030204"
TOKEN = re.compile(r"\\[A-Za-z]+|\\[^A-Za-z]|[{}_^\[\]]|\s+|.", re.S)


def m(tag: str) -> str:
    return f"{{{M}}}{tag}"


def a(tag: str) -> str:
    return f"{{{A}}}{tag}"


# ------------------------------------------------------------------ LaTeX subset parser
class Parser:
    """Parse a small LaTeX subset into nested tuples.

    Nodes: ("ch", c), ("grp", nodes), ("txt", text, style), ("col", rgb, nodes),
    ("acc", combining_char, nodes), ("frac", num, den), ("rad", degree, body),
    ("scr", base, sub, sup).
    """

    def __init__(self, source: str) -> None:
        self.tokens = TOKEN.findall(source)
        self.index = 0

    def peek(self) -> str | None:
        while self.index < len(self.tokens) and self.tokens[self.index].isspace():
            self.index += 1
        return self.tokens[self.index] if self.index < len(self.tokens) else None

    def next(self) -> str:
        token = self.peek()
        if token is None:
            raise ValueError("公式意外结束，请检查括号是否成对")
        self.index += 1
        return token

    def raw_group(self) -> str:
        if self.next() != "{":
            raise ValueError("此处需要 {...} 参数")
        depth, out = 1, ""
        while self.index < len(self.tokens):
            token = self.tokens[self.index]
            self.index += 1
            if token == "{":
                depth += 1
            elif token == "}":
                depth -= 1
                if depth == 0:
                    return out
            out += token
        raise ValueError("缺少右花括号 }")

    def text_group(self, *, literal: bool = False) -> str:
        """Read {...} as text: spacing commands become spaces and escapes become their characters."""
        raw = self.raw_group()
        spaces = {"\\,": "\u2009", "\\:": "\u2005", "\\;": "\u2005", "\\ ": " ", "\\!": "",
                  "\\quad": "\u2003", "\\qquad": "\u2003\u2003"}
        for command, value in spaces.items():
            boundary = r"(?![A-Za-z]) ?" if command[-1].isalpha() else ""
            raw = re.sub(re.escape(command) + boundary, value, raw)
        if re.search(r"\\(?![{}%&#_$])", raw):
            raise ValueError("文字或字体命令内不支持嵌套命令，请将公式写在命令外")
        if not literal and re.search(r"(?<!\\)[_^{}]", raw):
            raise ValueError("请将上下标和分组写在字体命令外，例如 \\mathbf{x}_i")
        return re.sub(r"\\([{}%&#_$])", r"\1", raw)

    def optional(self) -> list | None:
        if self.peek() != "[":
            return None
        self.next()
        return self.sequence("]")

    def sequence(self, stop: str | None = None) -> list:
        out = []
        while True:
            token = self.peek()
            if token is None:
                if stop:
                    raise ValueError(f"缺少 {stop}")
                return out
            if token == stop:
                self.next()
                return out
            out.append(self.with_scripts())

    def argument(self) -> list:
        if self.peek() == "{":
            self.next()
            return self.sequence("}")
        return [self.atom()]

    def with_scripts(self) -> tuple:
        base = self.atom()
        sub = sup = None
        while self.peek() in ("_", "^"):
            if self.next() == "_":
                if sub is not None:
                    raise ValueError("同一项有多个下标，请用花括号分组")
                sub = self.argument()
            else:
                if sup is not None:
                    raise ValueError("同一项有多个上标，请用花括号分组")
                sup = self.argument()
        if sub is None and sup is None:
            return base
        return ("scr", base, sub, sup)

    def color(self) -> str:
        model = self.optional()
        name = self.raw_group().strip()
        if model is not None:
            if model != [("ch", c) for c in "HTML"] or not re.fullmatch(r"#?[0-9A-Fa-f]{6}", name):
                raise ValueError("请使用 \\color[HTML]{RRGGBB} 指定六位颜色值")
            return name.lstrip("#").upper()
        if re.fullmatch(r"#?[0-9A-Fa-f]{6}", name):
            return name.lstrip("#").upper()
        if name not in COLORS:
            raise ValueError(f"未知颜色 {name}；可用 {', '.join(COLORS)}，或 \\color[HTML]{{RRGGBB}}")
        return COLORS[name]

    def atom(self) -> tuple:
        token = self.next()
        if token == "{":
            return ("grp", self.sequence("}"))
        if token in ("}", "_", "^"):
            raise ValueError(f"位置不当的 {token}")
        if not token.startswith("\\") or len(token) == 1:
            return ("ch", {"-": "−", "*": "∗", "'": "′"}.get(token, token))
        name = token[1:]
        if name in ("frac", "tfrac", "dfrac"):
            return ("frac", self.argument(), self.argument())
        if name == "sqrt":
            degree = self.optional()
            return ("rad", degree, self.argument())
        if name in ACCENTS:
            return ("acc", ACCENTS[name], self.argument())
        if name in ("mathrm", "text", "textrm", "operatorname", "mathup"):
            literal = name in ("text", "textrm", "operatorname")
            return ("txt", self.text_group(literal=literal), "p")
        if name in ("mathit",):
            return ("grp", [("ch", c) for c in self.text_group()])
        if name in ("mathbf", "boldsymbol", "bm"):
            return ("txt", "".join(bold_char(c) for c in self.text_group()), "p")
        if name == "mathbb":
            return ("txt", "".join(double_struck(c) for c in self.text_group()), "p")
        if name == "mathcal":
            return ("txt", "".join(script_char(c) for c in self.text_group()), "p")
        if name in ("color", "textcolor"):
            rgb = self.color()
            return ("col", rgb, self.argument())
        if name in IGNORED:
            # A dot immediately following a delimiter command is invisible.
            if name in ("left", "right") and self.peek() == ".":
                self.next()
            return ("grp", [])
        if name in FUNCTIONS:
            return ("txt", name, "p")
        if name in SYMBOLS:
            return ("ch", SYMBOLS[name])
        if name in SPACES:
            return ("ch", SPACES[name])
        if name in ("{", "}", "|", "_", "%", "#", "&", "$"):
            return ("ch", "‖" if name == "|" else name)
        raise ValueError(f"不支持的命令 {token}；可在 --macros 中把它定义为受支持的写法")


def bold_char(c: str) -> str:
    if "A" <= c <= "Z":
        return chr(0x1D400 + ord(c) - ord("A"))
    if "a" <= c <= "z":
        return chr(0x1D41A + ord(c) - ord("a"))
    if "0" <= c <= "9":
        return chr(0x1D7CE + ord(c) - ord("0"))
    return c


def double_struck(c: str) -> str:
    if c in DOUBLE_STRUCK:
        return DOUBLE_STRUCK[c]
    if "A" <= c <= "Z":
        return chr(0x1D538 + ord(c) - ord("A"))
    if "0" <= c <= "9":
        return chr(0x1D7D8 + ord(c) - ord("0"))
    return c


def script_char(c: str) -> str:
    if c in SCRIPT:
        return SCRIPT[c]
    if "A" <= c <= "Z":
        return chr(0x1D49C + ord(c) - ord("A"))
    return c


def expand_macros(source: str, macros: dict[str, str]) -> str:
    """Replace user macros (e.g. {"E": "\\mathbb{E}"}) before parsing."""
    if not macros:
        return source
    if len(source) > MAX_MACRO_CHARS:
        raise ValueError("公式太长，无法展开宏")
    pattern = re.compile(r"\\(" + "|".join(sorted(map(re.escape, macros), key=len, reverse=True))
                         + r")(?![A-Za-z])")
    for _ in range(10):
        # Bound the expansion before joining it, even for self-replicating macros.
        size = len(source)

        def substitute(match: re.Match[str]) -> str:
            nonlocal size
            value = macros[match.group(1)]
            size += len(value) - len(match.group(0))
            if size > MAX_MACRO_CHARS:
                raise ValueError("公式宏展开过长，请检查循环定义")
            return value

        expanded = pattern.sub(substitute, source)
        if expanded == source:
            if pattern.search(source):
                raise ValueError("宏定义循环展开")
            return source
        source = expanded
    raise ValueError("宏定义循环展开")


def braced(text: str, start: int) -> tuple[str, int]:
    """Return the balanced {...} group starting at text[start] and the index after it."""
    depth = 0
    for index in range(start, len(text)):
        if text[index] == "\\":
            continue
        if text[index] == "{" and (index == 0 or text[index - 1] != "\\"):
            depth += 1
        elif text[index] == "}" and text[index - 1] != "\\":
            depth -= 1
            if depth == 0:
                return text[start + 1:index], index + 1
    raise ValueError("宏定义的花括号不匹配")


def load_macros(path: Path) -> dict[str, str]:
    """Read macros from JSON ({"E": "\\mathbb{E}"} or {"\\E": ...}) or from a .tex/.sty file.

    In a LaTeX file, argument-free \\newcommand, \\renewcommand, \\providecommand and
    \\DeclareMathOperator definitions are used; definitions with arguments are skipped.
    """
    text = path.read_text(encoding="utf-8")
    if path.suffix.lower() == ".json":
        values = json.loads(text)
        if not isinstance(values, dict) or not all(
            re.fullmatch(r"\\?[A-Za-z]+", key) and isinstance(value, str)
            for key, value in values.items()
        ):
            raise ValueError("JSON 宏应为命令名到字符串的映射")
        return {key.lstrip("\\"): value for key, value in values.items()}
    text = re.sub(r"(?<!\\)%.*", "", text)
    macros = {}
    pattern = re.compile(r"\\(newcommand|renewcommand|providecommand|DeclareMathOperator)\*?\s*"
                         r"(?:\{\s*\\([A-Za-z]+)\s*\}|\\([A-Za-z]+))\s*(\[\d\])?\s*(?=\{)")
    for match in pattern.finditer(text):
        body, _ = braced(text, match.end())
        if match.group(4):
            continue
        name = match.group(2) or match.group(3)
        macros[name] = rf"\operatorname{{{body}}}" if match.group(1) == "DeclareMathOperator" else body
    return macros


def parse(source: str, macros: dict[str, str]) -> list:
    return Parser(expand_macros(source, macros)).sequence()


# ------------------------------------------------------------------ OMML emission
def italic_char(c: str) -> str:
    if c == "h":
        return "ℎ"
    if "a" <= c <= "z":
        return chr(0x1D44E + ord(c) - ord("a"))
    if "A" <= c <= "Z":
        return chr(0x1D434 + ord(c) - ord("A"))
    if "α" <= c <= "ω":
        return chr(0x1D6FC + ord(c) - ord("α"))
    return {"ϵ": "𝜖", "ϑ": "𝜗", "ϕ": "𝜙", "ϱ": "𝜚", "ϖ": "𝜛"}.get(c, c)


def is_variable(c: str) -> bool:
    """Latin letters and lowercase Greek are italic, as in LaTeX."""
    return ("a" <= c <= "z") or ("A" <= c <= "Z") or ("α" <= c <= "ω") or c in "ϵϑϕϱϖ"


class Emitter:
    def __init__(self, style: dict) -> None:
        self.style = style
        self.depth = 0

    def run_properties(self, italic: bool, fill: ET._Element | None, font: str,
                       scale: float = 1.0) -> ET._Element:
        props = ET.Element(a("rPr"), nsmap={"a": A})
        props.set("lang", "en-US")
        if self.style["size"]:
            props.set("sz", str(int(round(self.style["size"] * scale))))
        props.set("b", "0")
        props.set("i", "1" if italic else "0")
        if fill is not None:
            props.append(copy.deepcopy(fill))
        for tag in ("latin", "ea", "cs"):
            node = ET.SubElement(props, a(tag), typeface=font)
            if font == "Cambria Math":
                node.set("panose", CAMBRIA_PANOSE)
            node.set("pitchFamily", "18")
            node.set("charset", "0")
        return props

    def run(self, text: str, style: str, fill: ET._Element | None) -> ET._Element:
        node = ET.Element(m("r"), nsmap={"m": M})
        if style == "p":
            ET.SubElement(ET.SubElement(node, m("rPr")), m("sty")).set(m("val"), "p")
        italic = style == "i"
        if italic:
            text = "".join(italic_char(c) for c in text)
        node.append(self.run_properties(italic, fill, self.style["math_font"]))
        t = ET.SubElement(node, m("t"))
        t.text = text
        if text != text.strip():
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        return node

    def text_run(self, text: str, fill: ET._Element | None) -> ET._Element:
        """An accented letter as normal text in an italic text face (WPS keeps it upright otherwise)."""
        node = ET.Element(m("r"), nsmap={"m": M})
        ET.SubElement(ET.SubElement(node, m("rPr")), m("nor"))
        node.append(self.run_properties(True, fill, self.style["text_font"],
                                        0.72 if self.depth else 1.0))
        ET.SubElement(node, m("t")).text = text
        return node

    def control(self, parent: ET._Element, fill: ET._Element | None) -> None:
        ET.SubElement(parent, m("ctrlPr")).append(
            self.run_properties(True, fill, self.style["math_font"]))

    def nodes(self, nodes: list, fill: ET._Element | None) -> list[ET._Element]:
        out: list[ET._Element] = []
        buffer, kind = "", None

        def flush() -> None:
            nonlocal buffer, kind
            if buffer:
                out.append(self.run(buffer, kind, fill))
            buffer, kind = "", None

        for node in nodes:
            if node[0] == "ch":
                if not node[1]:
                    continue
                current = "i" if is_variable(node[1]) else "p"
                if kind is not None and current != kind:
                    flush()
                buffer += node[1]
                kind = current
                continue
            flush()
            out.extend(self.node(node, fill))
        flush()
        return out

    def node(self, node: tuple, fill: ET._Element | None) -> list[ET._Element]:
        kind = node[0]
        if kind == "grp":
            return self.nodes(node[1], fill)
        if kind == "txt":
            return [self.run(node[1], node[2], fill)]
        if kind == "col":
            color = ET.Element(a("solidFill"), nsmap={"a": A})
            ET.SubElement(color, a("srgbClr"), val=node[1])
            return self.nodes(node[2], color)
        if kind == "acc":
            return self.accent(node[1], node[2], fill)
        if kind == "frac":
            element = ET.Element(m("f"), nsmap={"m": M})
            self.control(ET.SubElement(element, m("fPr")), fill)
            for tag, part in (("num", node[1]), ("den", node[2])):
                ET.SubElement(element, m(tag)).extend(self.nodes(part, fill))
            return [element]
        if kind == "rad":
            element = ET.Element(m("rad"), nsmap={"m": M})
            props = ET.SubElement(element, m("radPr"))
            if node[1] is None:
                ET.SubElement(props, m("degHide")).set(m("val"), "1")
            self.control(props, fill)
            ET.SubElement(element, m("deg")).extend(self.nodes(node[1] or [], fill))
            ET.SubElement(element, m("e")).extend(self.nodes(node[2], fill))
            return [element]
        if kind == "scr":
            base, sub, sup = node[1], node[2], node[3]
            tag = "sSubSup" if sub is not None and sup is not None else (
                "sSub" if sub is not None else "sSup")
            element = ET.Element(m(tag), nsmap={"m": M})
            self.control(ET.SubElement(element, m(tag + "Pr")), fill)
            ET.SubElement(element, m("e")).extend(self.nodes([base], fill))
            self.depth += 1
            for name, part in (("sub", sub), ("sup", sup)):
                if part is not None:
                    ET.SubElement(element, m(name)).extend(self.nodes(part, fill))
            self.depth -= 1
            return [element]
        raise ValueError(kind)

    def accent(self, mark: str, body: list, fill: ET._Element | None) -> list[ET._Element]:
        letter = body[0][1] if len(body) == 1 and body[0][0] == "ch" else None
        if self.style["accent_mode"] == "text" and letter and is_variable(letter):
            composed = unicodedata.normalize("NFC", letter + {"\u0305": "\u0304"}.get(mark, mark))
            if len(composed) == 1:
                return [self.text_run(composed, fill)]
            base = [self.text_run(letter, fill)]
        else:
            base = self.nodes(body, fill)
        element = ET.Element(m("acc"), nsmap={"m": M})
        props = ET.SubElement(element, m("accPr"))
        ET.SubElement(props, m("chr")).set(m("val"), mark)
        self.control(props, fill)
        ET.SubElement(element, m("e")).extend(base)
        return [element]


def equation(
    tree: list, style: dict, fill: ET._Element | None, display: bool, align: str,
) -> ET._Element:
    wrapper = ET.Element(f"{{{A14}}}m", nsmap={"a14": A14, "m": M, "a": A})
    parent = wrapper
    if display:
        parent = ET.SubElement(wrapper, m("oMathPara"))
        ET.SubElement(ET.SubElement(parent, m("oMathParaPr")), m("jc")).set(m("val"), align)
    ET.SubElement(parent, m("oMath")).extend(Emitter(style).nodes(tree, fill))
    return wrapper


# ------------------------------------------------------------------ plain-text fallback
def plain_spans(
    nodes: list, level: str = "", color: str | None = None,
) -> list[tuple[str, str, str | None]]:
    """Return (text, "" | "sub" | "sup", rgb) spans for viewers without Office Math."""
    out: list[tuple[str, str, str | None]] = []

    def add(text: str, lv: str = level, col: str | None = color) -> None:
        if out and out[-1][1:] == (lv, col):
            out[-1] = (out[-1][0] + text, lv, col)
        elif text:
            out.append((text, lv, col))

    for node in nodes:
        kind = node[0]
        if kind == "ch":
            add(node[1])
        elif kind == "txt":
            add(node[1])
        elif kind == "grp":
            for span in plain_spans(node[1], level, color):
                add(*span)
        elif kind == "col":
            for span in plain_spans(node[2], level, node[1]):
                add(*span)
        elif kind == "acc":
            inner = plain_spans(node[2], level, color)
            text = "".join(span[0] for span in inner)
            add(unicodedata.normalize("NFC", text + {"\u0305": "\u0304"}.get(node[1], node[1])))
        elif kind == "frac":
            for part, sep in ((node[1], "/"), (node[2], "")):
                inner = plain_spans(part, level, color)
                text = "".join(span[0] for span in inner)
                wrap = len(text) > 1 and not text.isalnum()
                add("(" if wrap else "")
                for span in inner:
                    add(*span)
                add((")" if wrap else "") + sep)
        elif kind == "rad":
            if node[1]:
                degree = "".join(span[0] for span in plain_spans(node[1]))
                if degree.isascii() and degree.isdigit():
                    add(degree.translate(str.maketrans("0123456789", "⁰¹²³⁴⁵⁶⁷⁸⁹")))
                else:
                    add(degree, "sup")
            add("√(")
            for span in plain_spans(node[2], level, color):
                add(*span)
            add(")")
        elif kind == "scr":
            for span in plain_spans([node[1]], level, color):
                add(*span)
            for part, lv in ((node[2], "sub"), (node[3], "sup")):
                if part is not None:
                    for span in plain_spans(part, level or lv, color):
                        add(*span)
    return out


# ------------------------------------------------------------------ slide processing
MATH_SPAN = re.compile(r"(?<!\\)\$(.+?)(?<!\\)\$", re.S)


def split_math(text: str) -> list[tuple[bool, str]]:
    parts, last = [], 0
    for match in MATH_SPAN.finditer(text):
        if match.start() > last:
            parts.append((False, text[last:match.start()]))
        parts.append((True, match.group(1)))
        last = match.end()
    if last < len(text):
        parts.append((False, text[last:]))
    return [(is_math, value if is_math else value.replace("\\$", "$")) for is_math, value in parts]


def has_math(text: str) -> bool:
    return MATH_SPAN.search(text) is not None


def split_formula(paragraph: ET._Element) -> str | None:
    """Find a formula spanning multiple runs before either copy is modified."""
    parts = paragraph.xpath("a:r/a:t/text()", namespaces=NS)
    if len(parts) < 2:
        return None
    matches = iter(MATH_SPAN.finditer("".join(parts)))
    match = next(matches, None)
    boundary = 0
    for part in parts[:-1]:
        boundary += len(part)
        while match and match.end() <= boundary:
            match = next(matches, None)
        if match is None:
            return None
        if match.start() < boundary:
            return match.group(0)
    return None


def run_size(run: ET._Element, paragraph: ET._Element) -> float | None:
    """Font size in hundredths of a point from the run, the paragraph or the text box list style."""
    props = run.find("a:rPr", NS)
    if props is not None and props.get("sz"):
        return float(props.get("sz"))
    ppr = paragraph.find("a:pPr", NS)
    if ppr is not None:
        default = ppr.find("a:defRPr", NS)
        if default is not None and default.get("sz"):
            return float(default.get("sz"))
    level = int(ppr.get("lvl", "0")) + 1 if ppr is not None else 1
    body = paragraph.getparent()
    for xpath in (f"a:lstStyle/a:lvl{level}pPr/a:defRPr/@sz", "a:lstStyle/a:lvl1pPr/a:defRPr/@sz"):
        found = body.xpath(xpath, namespaces=NS) if body is not None else []
        if found:
            return float(found[0])
    end = paragraph.find("a:endParaRPr", NS)
    if end is not None and end.get("sz"):
        return float(end.get("sz"))
    return None


def run_fill(run: ET._Element) -> ET._Element | None:
    props = run.find("a:rPr", NS)
    if props is None:
        return None
    for tag in ("solidFill", "gradFill", "noFill", "pattFill"):
        node = props.find(f"a:{tag}", NS)
        if node is not None:
            return node
    return None


def text_width(paragraph: ET._Element) -> float | None:
    """Usable text width in points for a paragraph in a shape or a table cell."""
    cell = next(paragraph.iterancestors(a("tc")), None)
    if cell is not None:
        row = cell.getparent()
        table = row.getparent()
        column = list(row).index(cell)
        widths = [int(col.get("w", "0")) for col in table.findall("a:tblGrid/a:gridCol", NS)]
        if column < len(widths):
            props = cell.find("a:tcPr", NS)
            inset = 91440 * 2
            if props is not None:
                inset = int(props.get("marL", "91440")) + int(props.get("marR", "91440"))
            return (widths[column] - inset) / EMU_PER_PT
        return None
    shape = next(paragraph.iterancestors(f"{{{P}}}sp"), None)
    if shape is None:
        return None
    ext = shape.find("p:spPr/a:xfrm/a:ext", NS)
    if ext is None:
        return None
    body = shape.find("p:txBody/a:bodyPr", NS)
    inset = 91440 * 2
    if body is not None:
        inset = int(body.get("lIns", "91440")) + int(body.get("rIns", "91440"))
    ppr = paragraph.find("a:pPr", NS)
    indent = int(ppr.get("marL", "0")) if ppr is not None else 0
    return (int(ext.get("cx")) - inset - indent) / EMU_PER_PT


SPACED = set("=<>+−±∓≤≥≠≈≡∼∈∉⊂⊆→←⇒⇔↦∝·×")


NARROW = set(" ,.;:!'()[]{}|‖/ilj")


def text_em(text: str) -> float:
    """Rough width in em: CJK and spaced operators 1 em, narrow marks 0.3 em, other Latin 0.5 em."""
    def width(char: str) -> float:
        if unicodedata.east_asian_width(char) in ("W", "F") or char in SPACED:
            return 1.0
        return 0.3 if char in NARROW else 0.5
    return sum(width(char) for char in text)


def tree_em(nodes: list | None) -> float:
    """Rough rendered width of a parsed formula in em (fractions stack, scripts shrink)."""
    width = 0.0
    for node in nodes or []:
        kind = node[0]
        if kind in ("ch", "txt"):
            width += text_em(node[1])
        elif kind == "grp":
            width += tree_em(node[1])
        elif kind in ("col", "acc"):
            width += tree_em(node[2])
        elif kind == "frac":
            width += max(tree_em(node[1]), tree_em(node[2])) + 0.3
        elif kind == "rad":
            width += tree_em(node[2]) + 0.8
        elif kind == "scr":
            width += tree_em([node[1]]) + 0.7 * max(tree_em(node[2]), tree_em(node[3]))
    return width


def tree_extent(nodes: list | None, inline: bool = False) -> tuple[float, float]:
    """Rough (ascent, descent) of a parsed formula in em; a plain text line is (0.75, 0.25)."""
    ascent, descent = 0.75, 0.25
    for node in nodes or []:
        kind = node[0]
        if kind in ("grp", "col"):
            up, down = tree_extent(node[1] if kind == "grp" else node[2], inline)
        elif kind == "acc":
            up, down = tree_extent(node[2], inline)
            up += 0.15
        elif kind == "rad":
            up, down = tree_extent(node[2], inline)
            up += 0.1
        elif kind == "frac":
            scale = 0.75 if inline else 1.0
            num = sum(tree_extent(node[1], inline))
            den = sum(tree_extent(node[2], inline))
            up, down = 0.35 + scale * num, -0.15 + scale * den
        elif kind == "scr":
            up, down = tree_extent([node[1]], inline)
            if node[3] is not None:
                up = max(up, 0.35 + 0.6 * tree_extent(node[3], inline)[0])
            if node[2] is not None:
                down = max(down, 0.2 + 0.6 * tree_extent(node[2], inline)[1])
        else:
            continue
        ascent, descent = max(ascent, up), max(descent, down)
    return ascent, descent


def spacing_points(ppr: ET._Element, tag: str, size_pt: float) -> float:
    points = ppr.find(f"a:{tag}/a:spcPts", NS)
    if points is not None:
        return int(points.get("val")) / 100
    percent = ppr.find(f"a:{tag}/a:spcPct", NS)
    if percent is None:
        return 0.0
    value = percent.get("val", "0")
    ratio = float(value[:-1]) / 100 if value.endswith("%") else int(value) / 100000
    return size_pt * ratio


def set_spacing(ppr: ET._Element, tag: str, points: float) -> None:
    """Set a:spcBef / a:spcAft in points, keeping the schema order lnSpc, spcBef, spcAft."""
    old = ppr.find(f"a:{tag}", NS)
    if old is not None:
        ppr.remove(old)
    node = ET.Element(a(tag))
    ET.SubElement(node, a("spcPts"), val=str(int(round(points * 100))))
    order = ["lnSpc", "spcBef", "spcAft"]
    position = 0
    for index, child in enumerate(ppr):
        if child.tag in (a(t) for t in order[:order.index(tag)]):
            position = index + 1
    ppr.insert(position, node)


class SlideConverter:
    def __init__(
        self, style: dict, macros: dict[str, str], slide: int, inherited: SizeLookup,
    ) -> None:
        self.spacing: list[dict] = []
        self.math_trees: dict = {}
        self.style = style
        self.macros = macros
        self.slide = slide
        self.inherited = inherited
        self.count = 0
        self.errors: list[str] = []
        self.warnings: list[dict] = []
        self.paragraphs: dict = {}

    def size(self, run: ET._Element, paragraph: ET._Element) -> float | None:
        found = run_size(run, paragraph)
        if found is None:
            shape = next(paragraph.iterancestors(f"{{{P}}}sp"), None)
            ph = shape.find("p:nvSpPr/p:nvPr/p:ph", NS) if shape is not None else None
            if ph is not None:
                ppr = paragraph.find("a:pPr", NS)
                level = int(ppr.get("lvl", "0")) + 1 if ppr is not None else 1
                found = self.inherited(ph.get("idx"), ph.get("type"), level)
        return found

    def shape_name(self, element: ET._Element) -> str:
        props = element.find(".//p:cNvPr", NS)
        return props.get("name", "") if props is not None else ""

    def convert(self, choice: ET._Element, fallback: ET._Element) -> None:
        name = self.shape_name(choice)
        # Replacing earlier runs must not turn a later inline equation into display math.
        standalone = set()
        for paragraph in choice.iter(a("p")):
            visible = [
                child for child in paragraph
                if child.tag in (a("br"), f"{{{A14}}}m", a("fld"))
                or (child.tag == a("r") and (child.findtext(a("t")) or "").strip())
            ]
            if len(visible) == 1:
                standalone.add(visible[0])
            split = split_formula(paragraph)
            if split is not None:
                self.errors.append(
                    f"第{self.slide}页 {name}: {split!r} 跨多个文本片段，请合并为同一格式后重试"
                )
                return
        # Snapshot matching runs before replacing any nodes in either copy.
        pairs = list(zip(choice.iter(a("r")), fallback.iter(a("r")), strict=True))
        for run, twin in pairs:
            text = "".join(run.xpath("a:t/text()", namespaces=NS))
            if not has_math(text):
                continue
            paragraph = run.getparent()
            parts = split_math(text)
            try:
                for is_math, value in parts:
                    bare = re.sub(r"\\(?:text|textrm|mathrm|operatorname)\{[^}]*\}", "", value)
                    if is_math and any(unicodedata.east_asian_width(c) in ("W", "F") for c in bare):
                        raise ValueError("公式中有中文；中文请放在 \\text{...} 中，普通美元符号请写成 \\$")
                trees = [parse(value, self.macros) if is_math else None for is_math, value in parts]
            except ValueError as error:
                self.errors.append(f"第{self.slide}页 {name}: {text!r}: {error}")
                continue
            display = (
                run in standalone
                and all(not value.strip() for is_math, value in parts if not is_math)
                and sum(is_math for is_math, _ in parts) == 1
            )
            size = self.size(run, paragraph)
            self.replace_choice(run, paragraph, parts, trees, display, size)
            self.replace_fallback(twin, parts, trees)
            entry = self.paragraphs.setdefault(paragraph, {"shape": name, "size": size, "items": []})
            entry["items"].extend((tree, display) for tree in trees if tree is not None)
        entries = dict(self.paragraphs)
        self.check_layout()
        trees_by_paragraph = {
            p: (e["items"], e.get("overflow", (0.0, 0.0)), e["size"])
            for p, e in entries.items()
        }
        for shape in [choice] if choice.tag == f"{{{P}}}sp" else choice.iter(f"{{{P}}}sp"):
            self.check_height(shape, trees_by_paragraph)

    def replace_choice(
        self, run: ET._Element, paragraph: ET._Element, parts: list[tuple[bool, str]],
        trees: list[list | None], display: bool, size: float | None,
    ) -> None:
        fill = run_fill(run)
        ppr = paragraph.find("a:pPr", NS)
        align = {"ctr": "center", "r": "right"}.get(ppr.get("algn") if ppr is not None else None, "left")
        position = list(paragraph).index(run)
        paragraph.remove(run)
        new = []
        for (is_math, value), tree in zip(parts, trees):
            if is_math:
                style = dict(self.style, size=size)
                element = equation(tree, style, fill, display, align)
                links = run.xpath("a:rPr/a:hlinkClick | a:rPr/a:hlinkMouseOver", namespaces=NS)
                if links:
                    for props in element.findall(".//m:r/a:rPr", NS):
                        props.extend(copy.deepcopy(link) for link in links)
                self.math_trees[element] = tree
                new.append(element)
                self.count += 1
            elif value and not display:
                piece = copy.deepcopy(run)
                piece.find("a:t", NS).text = value
                for extra in piece.findall("a:t", NS)[1:]:
                    piece.remove(extra)
                new.append(piece)
        for offset, element in enumerate(new):
            paragraph.insert(position + offset, element)

    def replace_fallback(
        self, run: ET._Element, parts: list[tuple[bool, str]], trees: list[list | None],
    ) -> None:
        paragraph = run.getparent()
        position = list(paragraph).index(run)
        paragraph.remove(run)
        spans: list[tuple[str, str, str | None]] = []
        for (is_math, value), tree in zip(parts, trees):
            spans.extend(plain_spans(tree) if is_math else [(value, "", None)])
        for offset, (text, level, color) in enumerate(s for s in spans if s[0]):
            piece = copy.deepcopy(run)
            piece.find("a:t", NS).text = text
            for extra in piece.findall("a:t", NS)[1:]:
                piece.remove(extra)
            props = piece.find("a:rPr", NS)
            if props is None:
                props = ET.Element(a("rPr"))
                piece.insert(0, props)
            if level:
                props.set("baseline", "-25000" if level == "sub" else "30000")
            if color:
                for tag in ("solidFill", "gradFill", "noFill", "pattFill"):
                    for node in props.findall(f"a:{tag}", NS):
                        props.remove(node)
                fill = ET.Element(a("solidFill"))
                ET.SubElement(fill, a("srgbClr"), val=color)
                anchor = props.find("a:ln", NS)
                props.insert(1 if anchor is not None else 0, fill)
            paragraph.insert(position + offset, piece)

    def make_room(self, paragraph: ET._Element, entry: dict, size_pt: float) -> None:
        """WPS lays lines out by font size only, so tall formulas overlap nearby lines.

        Add paragraph spacing for the extra height of stacked fractions, roots and
        nested scripts; ordinary sub- and superscripts need none.
        """
        if not self.style.get("tall_spacing", True):
            return
        ascent, descent = 0.75, 0.25
        for tree, display in entry["items"]:
            up, down = tree_extent(tree, inline=not display)
            ascent, descent = max(ascent, up), max(descent, down)
        ppr = paragraph.find("a:pPr", NS)
        line = ppr.find("a:lnSpc/a:spcPct", NS) if ppr is not None else None
        slack = ((int(line.get("val")) / 100000 if line is not None else 1.2) - 1.0) / 2
        # 0.1 em keeps a visible gap between a fraction and the next line.
        extra_top, extra_bottom = ascent - 0.65 - slack, descent - 0.15 - slack
        entry["overflow"] = (max(0.0, extra_top) * size_pt, max(0.0, extra_bottom) * size_pt)
        if max(extra_top, extra_bottom) < 0.35:
            return
        if ppr is None:
            ppr = ET.Element(a("pPr"))
            paragraph.insert(0, ppr)
        added = {}
        body = paragraph.getparent()
        first = body.find("a:p", NS) is paragraph
        props = body.find("a:bodyPr", NS)
        for tag, extra in (("spcBef", extra_top), ("spcAft", extra_bottom)):
            need = round(max(0.0, extra) * size_pt, 1)
            if tag == "spcBef" and first:
                # Renderers skip space before the first paragraph, so lower the text with the top inset.
                shape = body.getparent()
                placeholder = shape.find("p:nvSpPr/p:nvPr/p:ph", NS) is not None
                anchor = props.get("anchor") if props is not None else None
                top_aligned = anchor == "t" or (anchor is None and not placeholder)
                if need and props is not None and top_aligned:
                    old = int(props.get("tIns", "45720"))
                    if need * EMU_PER_PT > old:
                        props.set("tIns", str(int(need * EMU_PER_PT)))
                        added["top_inset"] = need
                continue
            if need > spacing_points(ppr, tag, size_pt):
                set_spacing(ppr, tag, need)
                added[tag] = need
        if added:
            self.spacing.append({
                "slide": self.slide,
                "shape": entry["shape"],
                "formulas": ["".join(s[0] for s in plain_spans(t)) for t, _ in entry["items"]],
                "spacing_pt": added,
            })

    def check_height(self, shape: ET._Element, trees_by_paragraph: dict) -> None:
        """Estimate whether the text, with taller formula lines and added spacing, still fits."""
        ext = shape.find("p:spPr/a:xfrm/a:ext", NS)
        body = shape.find("p:txBody", NS)
        if ext is None or body is None:
            return
        if not any(p in trees_by_paragraph for p in body.findall("a:p", NS)):
            return
        # A shape set to grow with its text keeps its stored height until the app re-lays it out,
        # and WPS draws the stored height, so such shapes are checked as well.
        props = body.find("a:bodyPr", NS)
        inset = 45720 * 2
        if props is not None:
            inset = int(props.get("tIns", "45720")) + int(props.get("bIns", "45720"))
        available = (int(ext.get("cy")) - inset) / EMU_PER_PT
        needed = 0.0
        paragraphs = body.findall("a:p", NS)
        for index, paragraph in enumerate(paragraphs):
            items, overflow, known = trees_by_paragraph.get(paragraph, ([], (0.0, 0.0), None))
            run = paragraph.find("a:r", NS)
            if known is None:
                known = self.size(run, paragraph) if run is not None else run_size(paragraph, paragraph)
            size_pt = (known or 1800) / 100
            ppr = paragraph.find("a:pPr", NS)
            line = ppr.find("a:lnSpc/a:spcPct", NS) if ppr is not None else None
            factor = int(line.get("val")) / 100000 if line is not None else 1.2
            if any(sum(tree_extent(tree, inline=not display)) > 1.6 for tree, display in items):
                factor = max(factor, 1.5)  # WPS gives lines with stacked fractions extra height
            text = "".join(paragraph.xpath("a:r/a:t/text()", namespaces=NS))
            width = text_width(paragraph) or 1e9
            total = (text_em(text) + sum(tree_em(tree) for tree, _ in items)) * size_pt
            lines = max(1, int(total // width) + 1) if total else 1
            needed += lines * factor * size_pt
            last = index == len(paragraphs) - 1
            if ppr is not None:
                needed += spacing_points(ppr, "spcBef", size_pt) if index else 0
                needed += 0 if last else spacing_points(ppr, "spcAft", size_pt)
            if last:
                needed += overflow[1]  # a tall last line hangs below its line box
        if needed > available + inset / EMU_PER_PT * 0.75 + 2:
            self.warnings.append({"slide": self.slide, "shape": self.shape_name(shape), "formulas": [],
                                  "check": f"文本框高度可能不足：估计需要约{needed:.0f}磅，可用约{available:.0f}磅"})

    def check_layout(self) -> None:
        """Flag formulas that the real renderer may split across lines or push out of the box."""
        for paragraph, entry in self.paragraphs.items():
            formulas = ["".join(span[0] for span in plain_spans(tree)) for tree, _ in entry["items"]]
            base = {"slide": self.slide, "shape": entry["shape"], "formulas": formulas}
            if entry["size"] is None:
                self.warnings.append(dict(base, check="未找到字号，公式沿用继承字号；请在应用内核对大小"))
                continue
            size_pt = entry["size"] / 100
            self.make_room(paragraph, entry, size_pt)
            width = text_width(paragraph)
            if width is None:
                continue
            if any(display for _, display in entry["items"]):
                total = sum(tree_em(tree) for tree, _ in entry["items"]) * size_pt
                if total > width:
                    self.warnings.append(dict(base, check="单独成行的公式可能超出文本框宽度"))
                continue
            # Walk the line in order and flag formulas whose estimated span crosses a line end.
            # Within 8% of a line end the estimate is not reliable enough to tell, so flag that too.
            position, risky = 0.0, []
            for child in paragraph:
                if child.tag == a("r") or child.tag == a("fld"):
                    position += text_em("".join(child.xpath("a:t/text()", namespaces=NS))) * size_pt
                elif child in self.math_trees:
                    tree = self.math_trees[child]
                    start, end = position, position + tree_em(tree) * size_pt
                    line_end = (int(start // width) + 1) * width
                    if end > line_end - 0.08 * width and end - start < width:
                        risky.append("".join(span[0] for span in plain_spans(tree)))
                    position = end
            if risky:
                self.warnings.append(dict(base, formulas=risky,
                                          check="行内公式靠近行尾，可能被拆开或挤到下一行"))
        self.paragraphs = {}


def wrap(sptree: ET._Element, element: ET._Element, fallback: ET._Element) -> None:
    index = sptree.index(element)
    alternate = ET.Element(f"{{{MC}}}AlternateContent", nsmap={"mc": MC})
    choice = ET.SubElement(alternate, f"{{{MC}}}Choice", nsmap={"a14": A14}, Requires="a14")
    fallback_parent = ET.SubElement(alternate, f"{{{MC}}}Fallback")
    sptree.remove(element)
    choice.append(element)
    fallback_parent.append(fallback)
    sptree.insert(index, alternate)


def related(data: dict[str, bytes], part: str, kind: str) -> str | None:
    folder, filename = part.rsplit("/", 1)
    rels = data.get(f"{folder}/_rels/{filename}.rels")
    if rels is None:
        return None
    for node in ET.fromstring(rels):
        if node.get("Type", "").endswith("/" + kind):
            target = node.get("Target", "")
            if target.startswith("/"):
                return target.lstrip("/")
            parts = folder.split("/")
            for piece in target.split("/"):
                if piece == "..":
                    parts.pop()
                elif piece != ".":
                    parts.append(piece)
            return "/".join(parts)
    return None


def placeholder_sizes(data: dict[str, bytes], slide_part: str) -> SizeLookup:
    """Return a lookup (idx, type, level) -> inherited size from the slide layout and master."""
    layout = related(data, slide_part, "slideLayout")
    master = related(data, layout, "slideMaster") if layout else None
    roots = {name: ET.fromstring(data[name]) for name in (layout, master) if name and name in data}

    def from_shape(shape: ET._Element, level: int) -> float | None:
        for xpath in (f"p:txBody/a:lstStyle/a:lvl{level}pPr/a:defRPr/@sz",
                      "p:txBody/a:lstStyle/a:lvl1pPr/a:defRPr/@sz",
                      "p:txBody//a:rPr/@sz", "p:txBody//a:endParaRPr/@sz"):
            found = shape.xpath(xpath, namespaces=NS)
            if found:
                return float(found[0])
        return None

    def lookup(idx: str | None, kind: str | None, level: int) -> float | None:
        for name in (layout, master):
            root = roots.get(name)
            if root is None:
                continue
            for shape in root.findall("p:cSld/p:spTree/p:sp", NS):
                ph = shape.find("p:nvSpPr/p:nvPr/p:ph", NS)
                if ph is None:
                    continue
                same = (idx is not None and ph.get("idx") == idx) or (
                    idx is None and kind and ph.get("type") == kind)
                if same or (name == master and kind and ph.get("type") == kind):
                    found = from_shape(shape, level)
                    if found:
                        return found
        root = roots.get(master)
        if root is not None:
            style = "titleStyle" if kind in ("title", "ctrTitle") else (
                "bodyStyle" if kind in (None, "body", "obj", "subTitle") else "otherStyle")
            found = root.xpath(f"p:txStyles/p:{style}/a:lvl{level}pPr/a:defRPr/@sz", namespaces=NS)
            if found:
                return float(found[0])
        return None

    return lookup


def convert_slide(
    data: bytes, slide: int, style: dict, macros: dict[str, str],
    inherited: SizeLookup = lambda *args: None,
) -> tuple[bytes | None, SlideConverter]:
    root = ET.fromstring(data)
    converter = SlideConverter(style, macros, slide, inherited)
    sptree = root.find("p:cSld/p:spTree", NS)
    targets = [child for child in sptree if child.tag != f"{{{MC}}}AlternateContent"
               and has_math("".join(child.xpath(".//a:r/a:t/text()", namespaces=NS)))]
    for element in targets:
        fallback = copy.deepcopy(element)
        before = len(converter.errors)
        previous = converter.count
        converter.convert(element, fallback)
        if len(converter.errors) == before and converter.count > previous:
            wrap(sptree, element, fallback)
    escaped = root.xpath(".//a:t[contains(text(), '\\$')]", namespaces=NS)
    for node in escaped:
        node.text = node.text.replace("\\$", "$")
    if not converter.count and not escaped:
        return None, converter
    # A namespace may be referenced only by mc:Ignorable or mc:Choice/@Requires.
    # Preserve existing bindings when serializing a slide with other extensions.
    return ET.tostring(root, encoding="utf-8", xml_declaration=True, standalone=True), converter


def slide_order(data: dict[str, bytes]) -> dict[str, int]:
    presentation = ET.fromstring(data["ppt/presentation.xml"])
    rels = ET.fromstring(data["ppt/_rels/presentation.xml.rels"])
    targets = {
        node.get("Id"): "ppt/" + node.get("Target").lstrip("/").removeprefix("ppt/")
        for node in rels
    }
    ids = presentation.xpath("p:sldIdLst/p:sldId/@r:id", namespaces={
        "p": P, "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"})
    return {targets[rid]: number for number, rid in enumerate(ids, 1)}


def apply(source: Path, output: Path, style: dict, macros: dict[str, str]) -> dict[str, object]:
    if source.resolve() == output.resolve() or output.exists():
        raise ValueError("请使用新的输出文件名，保留原始PPT")
    with ZipFile(source) as archive:
        infos = archive.infolist()
        data = {info.filename: archive.read(info.filename) for info in infos}
    order = slide_order(data)
    formulas, errors, warnings, per_slide, spacing = 0, [], [], {}, []
    for name in sorted(order, key=order.get):
        new, converter = convert_slide(data[name], order[name], style, macros,
                                       placeholder_sizes(data, name))
        errors.extend(converter.errors)
        warnings.extend(converter.warnings)
        spacing.extend(converter.spacing)
        if new is not None:
            data[name] = new
            per_slide[order[name]] = converter.count
            formulas += converter.count
    if errors:
        raise ValueError("以下公式无法转换，未写出文件：\n" + "\n".join(errors))
    output.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(output, "x", ZIP_DEFLATED) as archive:
        for info in infos:
            archive.writestr(info, data[info.filename])
    return {"formulas": formulas, "formulas_per_slide": per_slide, "math_font": style["math_font"],
            "accent_mode": style["accent_mode"], "spacing_added": spacing, "layout_checks": warnings,
            "output": str(output.resolve())}


def main() -> None:
    parser = argparse.ArgumentParser(description="把文本中的 $...$ LaTeX 公式转为可编辑的原生公式，并保留纯文本备用显示")
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--math-font", default="Cambria Math",
                        help="公式字体；PowerPoint默认Cambria Math，macOS上的WPS可用系统自带的STIX Two Math")
    parser.add_argument("--text-font", default=None,
                        help="text重音模式下带重音字母所用的斜体字体，默认按公式字体选择")
    parser.add_argument("--accent-mode", choices=("auto", "acc", "text"), default="auto",
                        help="acc为标准公式重音；text为预组合斜体字母，可避免WPS在STIX字体下重音压字；auto按字体选择")
    parser.add_argument("--no-tall-spacing", action="store_true",
                        help="不为分式、根号等高公式自动增加段前段后间距（WPS按字号排行，默认补足以免与相邻行重叠）")
    parser.add_argument("--macros", type=Path,
                        help='宏定义：JSON（如 {"E": "\\\\mathbb{E}"}），或含 \\newcommand 的 .tex/.sty 文件')
    args = parser.parse_args()
    stix = args.math_font.startswith("STIX")
    style = {
        "math_font": args.math_font,
        "text_font": args.text_font or ("STIX Two Text" if stix else "Cambria"),
        "accent_mode": args.accent_mode if args.accent_mode != "auto" else ("text" if stix else "acc"),
        "tall_spacing": not args.no_tall_spacing,
    }
    try:
        macros = load_macros(args.macros) if args.macros else {}
        result = apply(args.source, args.output, style, macros)
    except (OSError, ValueError, KeyError, BadZipFile, ET.XMLSyntaxError) as error:
        parser.exit(1, f"{error}\n")
    print(json.dumps(result, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
