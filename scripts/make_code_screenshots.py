"""
Generate crisp, IDE-style syntax-highlighted PNG screenshots of real project source code
for Slide 6 (RESULTS — [Add screen shots of your code]) of the Annual Review presentation.
"""

from pathlib import Path
from PIL import Image, ImageDraw, ImageFont
from pygments import lex
from pygments.lexers import PythonLexer
from pygments.token import Token

BASE_DIR = Path(__file__).resolve().parent.parent
OUT_DIR = BASE_DIR / "screenshots"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Modern dark-editor palette for crisp readability on light slides
BG = "#0F172A"
TITLE_BAR = "#1E293B"
GUTTER_BG = "#111C31"
LINE_NUM_COLOR = "#64748B"
BORDER = "#334155"

TOKEN_COLORS = {
    Token.Keyword: "#7DD3FC",
    Token.Keyword.Namespace: "#C4B5FD",
    Token.Name.Function: "#6EE7B7",
    Token.Name.Class: "#FCD34D",
    Token.Name.Builtin: "#38BDF8",
    Token.Name.Decorator: "#F9A8D4",
    Token.String: "#86EFAC",
    Token.Number: "#FCA5A5",
    Token.Comment: "#64748B",
    Token.Operator: "#94A3B8",
    Token.Punctuation: "#CBD5E1",
}


def token_color(tok_type):
    t = tok_type
    while t not in TOKEN_COLORS and t.parent is not None:
        t = t.parent
    return TOKEN_COLORS.get(t, "#E2E8F0")


def load_mono_font(size=18):
    for candidate in [
        r"C:\Windows\Fonts\consola.ttf",
        r"C:\Windows\Fonts\cour.ttf",
        r"C:\Windows\Fonts\lucon.ttf",
    ]:
        if Path(candidate).exists():
            return ImageFont.truetype(candidate, size)
    return ImageFont.load_default()


def load_ui_font(size=16):
    for candidate in [
        r"C:\Windows\Fonts\segoeui.ttf",
        r"C:\Windows\Fonts\arial.ttf",
    ]:
        if Path(candidate).exists():
            return ImageFont.truetype(candidate, size)
    return ImageFont.load_default()


def render_code_card(source_path: Path, out_name: str, start_line: int, end_line: int, lexer=None):
    lines = source_path.read_text(encoding="utf-8").splitlines()
    snippet_lines = lines[start_line - 1 : end_line]
    snippet = "\n".join(snippet_lines)

    mono = load_mono_font(17)
    ui_font = load_ui_font(15)
    line_height = 26
    pad_x = 22
    gutter_w = 62
    title_h = 46

    max_chars = max((len(l) for l in snippet_lines), default=40)
    img_w = max(1060, min(1450, gutter_w + pad_x * 2 + int(max_chars * 10.6)))
    img_h = title_h + 20 + len(snippet_lines) * line_height + 16

    img = Image.new("RGB", (img_w, img_h), BG)
    draw = ImageDraw.Draw(img)

    # Window chrome
    draw.rectangle([0, 0, img_w, title_h], fill=TITLE_BAR)
    for i, dot_col in enumerate(["#F87171", "#FBBF24", "#34D399"]):
        cx = 22 + i * 22
        draw.ellipse([cx - 6, title_h // 2 - 6, cx + 6, title_h // 2 + 6], fill=dot_col)
    rel_label = f"{source_path.relative_to(BASE_DIR)}  (lines {start_line}–{end_line})"
    draw.text((100, title_h // 2 - 10), rel_label, fill="#E2E8F0", font=ui_font)

    # Gutter
    draw.rectangle([0, title_h, gutter_w, img_h], fill=GUTTER_BG)
    draw.line([(gutter_w, title_h), (gutter_w, img_h)], fill=BORDER, width=1)

    for idx in range(len(snippet_lines)):
        y = title_h + 16 + idx * line_height
        ln = str(start_line + idx)
        draw.text((gutter_w - 14 - len(ln) * 9, y), ln, fill=LINE_NUM_COLOR, font=mono)

    # Syntax-highlighted tokens
    if lexer is None:
        lexer = PythonLexer()
    x = gutter_w + pad_x
    y = title_h + 16
    for ttype, value in lex(snippet, lexer):
        col = token_color(ttype)
        parts = value.split("\n")
        for p_idx, part in enumerate(parts):
            if part:
                draw.text((x, y), part, fill=col, font=mono)
                bbox = draw.textbbox((x, y), part, font=mono)
                x = bbox[2]
            if p_idx < len(parts) - 1:
                x = gutter_w + pad_x
                y += line_height

    # Subtle outer border
    draw.rectangle([0, 0, img_w - 1, img_h - 1], outline=BORDER, width=2)
    out_path = OUT_DIR / out_name
    img.save(out_path, "PNG")
    print(f"Saved code screenshot: {out_path}")


def main():
    render_code_card(
        BASE_DIR / "ml" / "train_pipeline.py",
        "code_ml_pipeline.png",
        start_line=73,
        end_line=90,
    )
    render_code_card(
        BASE_DIR / "ml" / "train_pipeline.py",
        "code_model_training.png",
        start_line=394,
        end_line=425,
    )
    render_code_card(
        BASE_DIR / "predictor" / "ml_service.py",
        "code_django_predictor.png",
        start_line=76,
        end_line=97,
    )
    render_code_card(
        BASE_DIR / "predictor" / "views.py",
        "code_django_views.png",
        start_line=1,
        end_line=34,
    )


if __name__ == "__main__":
    main()
