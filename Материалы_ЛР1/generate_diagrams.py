"""Генерация схем для отчёта по лабораторной работе №1 (вариант 4).

Схема 1.1 поясняет архитектуру Git. Схема 2.1 построена по фактическим
данным архива Variant4Repo.zip (хеши, даты и сообщения из .git).
"""
from __future__ import annotations

from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

HERE = Path(__file__).resolve().parent
FIG_DIR = HERE / "Иллюстрации"
FIG_DIR.mkdir(parents=True, exist_ok=True)

FONT_CANDIDATES = {
    "serif": [
        "/tmp/fonts/Tinos-Regular.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf",
    ],
    "serif_bold": [
        "/tmp/fonts/Tinos-Bold.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSerif-Bold.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf",
    ],
    "serif_italic": [
        "/tmp/fonts/Tinos-Italic.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSerif-Italic.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf",
    ],
    "mono": [
        "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf",
    ],
    "mono_bold": [
        "/usr/share/fonts/truetype/dejavu/DejaVuSansMono-Bold.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf",
    ],
}


def get_font(kind: str, size: int) -> ImageFont.FreeTypeFont:
    for candidate in FONT_CANDIDATES[kind]:
        if Path(candidate).exists():
            return ImageFont.truetype(candidate, size=size)
    return ImageFont.load_default()


INK = "#1F2933"
MUTED = "#52606D"
LINE = "#52606D"
BLUE_FILL = "#EAF1F8"
BLUE_BORDER = "#2F5D8A"
GREEN_FILL = "#E8F5EE"
GREEN_BORDER = "#2E7D52"
AMBER_FILL = "#FFF8E6"
AMBER_BORDER = "#B07D1E"
GRAY_FILL = "#F5F7FA"
GRAY_BORDER = "#7B8794"
WHITE = "#FFFFFF"


def text_size(draw: ImageDraw.ImageDraw, text: str, font: ImageFont.FreeTypeFont) -> tuple[int, int]:
    box = draw.textbbox((0, 0), text, font=font)
    return box[2] - box[0], box[3] - box[1]


def draw_centered(draw: ImageDraw.ImageDraw, cx: float, y: float, text: str, font, fill=INK) -> float:
    w, h = text_size(draw, text, font)
    draw.text((cx - w / 2, y), text, font=font, fill=fill)
    return y + h


def draw_arrow(draw: ImageDraw.ImageDraw, start: tuple[float, float], end: tuple[float, float],
               color=LINE, width=4, dashed=False, head_len=16, head_w=11) -> None:
    x1, y1 = start
    x2, y2 = end
    if dashed:
        length = abs(x2 - x1) + abs(y2 - y1)
        steps = max(1, int(length // 16))
        for i in range(steps):
            if i % 2 == 0:
                t0 = i / steps
                t1 = min(1.0, (i + 1) / steps)
                draw.line((x1 + (x2 - x1) * t0, y1 + (y2 - y1) * t0,
                           x1 + (x2 - x1) * t1, y1 + (y2 - y1) * t1), fill=color, width=width)
    else:
        draw.line((x1, y1, x2, y2), fill=color, width=width)
    if abs(x2 - x1) >= abs(y2 - y1):
        sign = 1 if x2 > x1 else -1
        pts = [(x2, y2), (x2 - sign * head_len, y2 - head_w), (x2 - sign * head_len, y2 + head_w)]
    else:
        sign = 1 if y2 > y1 else -1
        pts = [(x2, y2), (x2 - head_w, y2 - sign * head_len), (x2 + head_w, y2 - sign * head_len)]
    draw.polygon(pts, fill=color)


def box(draw: ImageDraw.ImageDraw, xy, fill, outline, radius=16, width=3, dashed=False):
    x1, y1, x2, y2 = xy
    if dashed:
        dash = 14
        for x in range(int(x1 + radius), int(x2 - radius), dash * 2):
            draw.line((x, y1, min(x + dash, x2 - radius), y1), fill=outline, width=width)
            draw.line((x, y2, min(x + dash, x2 - radius), y2), fill=outline, width=width)
        for y in range(int(y1 + radius), int(y2 - radius), dash * 2):
            draw.line((x1, y, x1, min(y + dash, y2 - radius)), fill=outline, width=width)
            draw.line((x2, y, x2, min(y + dash, y2 - radius)), fill=outline, width=width)
        for cx, cy, start in [(x1 + radius, y1 + radius, 180), (x2 - radius, y1 + radius, 270),
                              (x2 - radius, y2 - radius, 0), (x1 + radius, y2 - radius, 90)]:
            draw.arc((cx - radius, cy - radius, cx + radius, cy + radius), start, start + 90,
                     fill=outline, width=width)
        # mask interior cleanly first
        inner = Image.new("RGBA", (int(x2 - x1 - width * 2), int(y2 - y1 - width * 2)), fill)
        draw._image.paste(inner, (int(x1 + width), int(y1 + width)), inner)
    else:
        draw.rounded_rectangle(xy, radius=radius, fill=fill, outline=outline, width=width)


def elbow_arrow(draw: ImageDraw.ImageDraw, x_from: float, x_to: float, y_edge: float, y_mid: float,
                color=LINE, width=4) -> None:
    """Ортогональная стрелка: выход из центра стороны блока, переход по y_mid и вход в соседний блок."""
    draw.line((x_from, y_edge, x_from, y_mid), fill=color, width=width)
    draw.line((x_from, y_mid, x_to, y_mid), fill=color, width=width)
    sign = 1 if y_edge > y_mid else -1
    end_y = y_edge
    draw.line((x_to, y_mid, x_to, end_y - sign * 2), fill=color, width=width)
    pts = [(x_to, end_y), (x_to - 11, end_y - sign * 16), (x_to + 11, end_y - sign * 16)]
    draw.polygon(pts, fill=color)


def make_git_states_diagram() -> Path:
    W, H = 1860, 1135
    img = Image.new("RGBA", (W, H), WHITE)
    draw = ImageDraw.Draw(img)

    f_title = get_font("serif_bold", 29)
    f_panel = get_font("serif_bold", 33)
    f_sub = get_font("serif_italic", 26)
    f_body = get_font("serif", 27)
    f_mono = get_font("mono_bold", 25)
    f_small = get_font("serif", 25)

    margin = 45
    gap = 85
    bw = (W - 2 * margin - 3 * gap) // 4
    top, bottom = 145, 425
    areas = [
        ("Рабочий каталог", "Working Directory", ["Файлы проекта в папке", "Variant4Repo", "(notes.txt)"], BLUE_FILL, BLUE_BORDER),
        ("Область подготовления", "Staging Area (Index)", ["Отобранные изменения", "для следующего коммита", "(.git/index)"], GRAY_FILL, GRAY_BORDER),
        ("Локальный репозиторий", "Repository (.git)", ["История коммитов", "и указатель HEAD", "(refs/heads/master)"], GREEN_FILL, GREEN_BORDER),
        ("Удалённый репозиторий", "Remote (GitHub)", ["Общая копия истории", "на сервере", "(origin)"], BLUE_FILL, BLUE_BORDER),
    ]
    centers = []
    for i, (title, sub, lines, fill, border) in enumerate(areas):
        x1 = margin + i * (bw + gap)
        x2 = x1 + bw
        cx = (x1 + x2) / 2
        centers.append((x1, x2, cx))
        box(draw, (x1, top, x2, bottom), fill, border)
        y = draw_centered(draw, cx, top + 20, title, f_title)
        y = draw_centered(draw, cx, y + 8, sub, f_sub, MUTED)
        draw.line((x1 + 28, y + 16, x2 - 28, y + 16), fill=border, width=2)
        y += 30
        for line in lines:
            y = draw_centered(draw, cx, y, line, f_body)
            y += 8

    fwd_labels = ['git add notes.txt', 'git commit -m "..."', 'git push']
    for i, label in enumerate(fwd_labels):
        xa = centers[i][2]
        xb = centers[i + 1][2]
        elbow_arrow(draw, xa, xb, top, 92, color=BLUE_BORDER)
        draw_centered(draw, (xa + xb) / 2, 46, label, f_mono, BLUE_BORDER)

    back_labels = ["git restore <файл>", "git restore --staged", "git pull / git fetch"]
    for i, label in enumerate(back_labels):
        xa = centers[i + 1][2]
        xb = centers[i][2]
        elbow_arrow(draw, xa, xb, bottom, 482, color=MUTED)
        draw_centered(draw, (xa + xb) / 2, 494, label, get_font("mono", 23), MUTED)

    # Lifecycle panel
    py1, py2 = 555, 1095
    box(draw, (margin, py1, W - margin, py2), "#FAFBFC", "#CBD2D9", radius=16, width=2)
    draw_centered(draw, W / 2, py1 + 16, "Жизненный цикл состояния файла в Git", f_panel)

    states = [
        ("Неотслеживаемый", "Untracked", "новый файл ещё не в Git", GRAY_FILL, GRAY_BORDER),
        ("Подготовленный", "Staged", "изменения в индексе", BLUE_FILL, BLUE_BORDER),
        ("Неизменённый", "Unmodified (Committed)", "совпадает с последним коммитом", GREEN_FILL, GREEN_BORDER),
        ("Изменённый", "Modified", "отслеживается, есть правки", AMBER_FILL, AMBER_BORDER),
    ]
    s_gap = 75
    sw = (W - 2 * margin - 80 - 3 * s_gap) // 4
    sy1, sy2 = py1 + 170, py1 + 340
    step_labels = ["git add", "git commit", "редактирование файла"]
    scx = []
    for i, (title, en, desc, fill, border) in enumerate(states):
        x1 = margin + 40 + i * (sw + s_gap)
        x2 = x1 + sw
        cx = (x1 + x2) / 2
        scx.append(cx)
        box(draw, (x1, sy1, x2, sy2), fill, border, radius=12, width=2)
        y = draw_centered(draw, cx, sy1 + 16, title, get_font("serif_bold", 29))
        y = draw_centered(draw, cx, y + 6, en, get_font("serif_italic", 24), MUTED)
        draw_centered(draw, cx, y + 10, desc, get_font("serif", 24))

    for i, label in enumerate(step_labels):
        xa, xb = scx[i], scx[i + 1]
        elbow_arrow(draw, xa, xb, sy1, sy1 - 48, color=LINE, width=3)
        draw_centered(draw, (xa + xb) / 2, sy1 - 92, label, get_font("mono_bold", 23), MUTED)

    # Loop arrow: Modified -> Staged via git add
    loop_y = sy2 + 48
    x_right, x_left = scx[3], scx[1]
    draw.line((x_right, sy2, x_right, loop_y), fill=AMBER_BORDER, width=3)
    draw.line((x_right, loop_y, x_left, loop_y), fill=AMBER_BORDER, width=3)
    draw.polygon([(x_left, sy2), (x_left - 11, sy2 + 16), (x_left + 11, sy2 + 16)], fill=AMBER_BORDER)
    draw_centered(draw, (x_left + x_right) / 2, loop_y + 10, "повторное выполнение git add после редактирования", get_font("serif", 24), AMBER_BORDER)

    draw_centered(
        draw, W / 2, py2 - 50,
        "Контроль состояния: git status — статус файлов;  git diff — неподготовленные правки;  git log — история коммитов",
        get_font("serif", 25), MUTED,
    )

    out = FIG_DIR / "Рисунок_1_1_Состояния_файлов_Git.png"
    img.convert("RGB").save(out, dpi=(300, 300))
    return out


def make_commit_graph_diagram() -> Path:
    W, H = 1860, 820
    img = Image.new("RGBA", (W, H), WHITE)
    draw = ImageDraw.Draw(img)

    f_hash = get_font("mono_bold", 34)
    f_date = get_font("serif", 25)
    f_msg = get_font("serif_bold", 28)
    f_body = get_font("serif", 26)
    f_mono = get_font("mono", 25)
    f_badge = get_font("mono_bold", 24)

    margin = 40
    gap = 55
    cw = (W - 2 * margin - 3 * gap) // 4
    top, bottom = 150, 650

    commits = [
        {
            "hash": "fa82fd5",
            "date": "20.10.2026  12:18:18",
            "msg": "Добавлена первая строка",
            "file": ["Строка 1"],
            "fill": BLUE_FILL, "border": BLUE_BORDER, "badge": None, "dashed": False,
        },
        {
            "hash": "94d6e26",
            "date": "20.10.2026  12:19:07",
            "msg": "Добавлена вторая строка",
            "file": ["Строка 1", "+ Строка 2"],
            "fill": BLUE_FILL, "border": BLUE_BORDER, "badge": None, "dashed": False,
        },
        {
            "hash": "1824927",
            "date": "22.11.2026  22:25:11",
            "msg": "Добавлена третья строка",
            "file": ["Строка 1", "Строка 2", "+ Строка 3"],
            "fill": GREEN_FILL, "border": GREEN_BORDER, "badge": "HEAD -> master", "dashed": False,
        },
        {
            "hash": "рабочий каталог",
            "date": "изменение без коммита",
            "msg": "modified: notes.txt",
            "file": ["Строка 1 … Строка 3", "+ Новая строка", "  для проверки"],
            "fill": AMBER_FILL, "border": AMBER_BORDER, "badge": "не в HEAD", "dashed": True,
        },
    ]

    line_y = 92
    draw.line((margin + cw // 2, line_y, W - margin - cw // 2, line_y), fill="#CBD2D9", width=4)

    for i, c in enumerate(commits):
        x1 = margin + i * (cw + gap)
        x2 = x1 + cw
        cx = (x1 + x2) / 2
        box(draw, (x1, top, x2, bottom), c["fill"], c["border"], radius=16, width=3, dashed=c["dashed"])
        draw.ellipse((cx - 15, line_y - 15, cx + 15, line_y + 15), fill=c["border"], outline=WHITE, width=3)
        draw.line((cx, line_y + 15, cx, top), fill=c["border"], width=3)

        if c["badge"]:
            bw_txt, bh_txt = text_size(draw, c["badge"], f_badge)
            bx1 = cx - bw_txt / 2 - 14
            bx2 = cx + bw_txt / 2 + 14
            by1, by2 = line_y - 58, line_y - 20
            draw.rounded_rectangle((bx1, by1, bx2, by2), radius=8, fill=c["border"])
            draw.text((cx - bw_txt / 2, by1 + 4), c["badge"], font=f_badge, fill=WHITE)

        y = draw_centered(draw, cx, top + 20, c["hash"], f_hash, c["border"])
        y = draw_centered(draw, cx, y + 10, c["date"], f_date, MUTED)
        draw.line((x1 + 24, y + 14, x2 - 24, y + 14), fill=c["border"], width=2)
        y = draw_centered(draw, cx, y + 26, c["msg"], f_msg)
        y += 24

        # File snapshot mini-box
        fx1, fx2 = x1 + 22, x2 - 22
        fy1 = y
        fy2 = bottom - 58
        draw.rounded_rectangle((fx1, fy1, fx2, fy2), radius=8, fill=WHITE, outline="#CBD2D9", width=2)
        draw.text((fx1 + 14, fy1 + 8), "notes.txt", font=get_font("mono_bold", 22), fill=MUTED)
        ly = fy1 + 42
        for ln in c["file"]:
            color = GREEN_BORDER if ln.startswith("+") else INK
            draw.text((fx1 + 14, ly), ln, font=f_mono, fill=color)
            ly += 32

        draw_centered(
            draw, cx, bottom - 46,
            "1 insertion(+)" if not c["dashed"] else "git status: not staged",
            f_date, MUTED,
        )

        if i < 3:
            draw_arrow(draw, (x2 + 6, (top + bottom) / 2), (x2 + gap - 6, (top + bottom) / 2),
                       color=c["border"] if not commits[i + 1]["dashed"] else AMBER_BORDER,
                       width=4, dashed=commits[i + 1]["dashed"])

    draw_centered(
        draw, W / 2, 695,
        "Линейная история ветки master:  fa82fd5  →  94d6e26  →  1824927 (HEAD).  Каждый коммит добавляет одну строку в notes.txt.",
        f_body, INK,
    )
    draw_centered(
        draw, W / 2, 738,
        "Четвёртая строка сохранена только в рабочем каталоге, поэтому type notes.txt выводит 4 строки, а git log — 3 коммита.",
        f_body, MUTED,
    )

    out = FIG_DIR / "Рисунок_2_1_Граф_коммитов.png"
    img.convert("RGB").save(out, dpi=(300, 300))
    return out


if __name__ == "__main__":
    for path in (make_git_states_diagram(), make_commit_graph_diagram()):
        print("Saved", path)
