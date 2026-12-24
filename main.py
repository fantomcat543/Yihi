import io
import os
import tempfile
from datetime import datetime

import flet as ft
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

MAX_QUESTIONS = 2500
CHUNK_SIZE = 50


def build_excel_bytes(num_questions, answers, question_texts):
    wb = Workbook()
    ws = wb.active
    ws.title = "پاسخنامه"
    ws.sheet_view.rightToLeft = True

    NAVY, BLUE = "1E3A8A", "3B82F6"
    GREEN_D, GREEN_L = "065F46", "D1FAE5"
    SLATE, GRAY = "F8FAFC", "475569"
    BORDER, BLACK = "CBD5E1", "000000"

    title_font = Font(name="Tahoma", size=20, bold=True, color="FFFFFF")
    title_fill = PatternFill("solid", fgColor=NAVY)
    header_font = Font(name="Tahoma", size=12, bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor=BLUE)
    cell_font = Font(name="Tahoma", size=11, color="1E293B")
    num_font = Font(name="Tahoma", size=11, bold=True, color=NAVY)
    even_fill = PatternFill("solid", fgColor="FFFFFF")
    odd_fill = PatternFill("solid", fgColor=SLATE)
    black_fill = PatternFill("solid", fgColor=BLACK)
    green_light_fill = PatternFill("solid", fgColor=GREEN_L)

    thin = Side(style="thin", color=BORDER)
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    right = Alignment(horizontal="right", vertical="center", wrap_text=True)

    ws.merge_cells("A1:G1")
    c = ws["A1"]
    c.value = "📋 پاسخنامه آزمون"
    c.font, c.fill, c.alignment = title_font, title_fill, center
    ws.row_dimensions[1].height = 50

    ws.merge_cells("A2:G2")
    c = ws["A2"]
    c.value = (
        f"تاریخ: {datetime.now().strftime('%Y/%m/%d')}"
        f"  |  ساعت: {datetime.now().strftime('%H:%M')}"
    )
    c.font = Font(name="Tahoma", size=11, italic=True, color=GRAY)
    c.alignment = center
    c.fill = PatternFill("solid", fgColor="EFF6FF")
    ws.row_dimensions[2].height = 28

    headers = [
        "شماره سوال", "متن سوال",
        "گزینه ۱", "گزینه ۲", "گزینه ۳", "گزینه ۴", "گزینه ۵",
    ]
    for col, h in enumerate(headers, start=1):
        c = ws.cell(row=3, column=col, value=h)
        c.font, c.fill, c.alignment, c.border = (
            header_font, header_fill, center, border
        )
    ws.row_dimensions[3].height = 38

    data = []
    for i in range(1, num_questions + 1):
        ans = answers.get(i, 0)
        txt = question_texts.get(i, "").strip()
        data.append((i, txt, ans))

    for idx, (num, text, answer) in enumerate(data, start=4):
        fill = even_fill if idx % 2 == 0 else odd_fill

        c = ws.cell(row=idx, column=1, value=num)
        c.font, c.alignment, c.border, c.fill = num_font, center, border, fill

        c = ws.cell(row=idx, column=2, value=text if text else "—")
        c.font, c.alignment, c.border, c.fill = cell_font, right, border, fill

        for opt in range(1, 6):
            col = opt + 2
            selected = answer > 0 and opt == answer
            c = ws.cell(row=idx, column=col, value="")
            c.alignment, c.border = center, border
            if selected:
                c.fill = black_fill
                c.font = Font(name="Tahoma", size=11, color=BLACK)
            else:
                c.fill = fill
                c.font = cell_font

        ws.row_dimensions[idx].height = 30

    for i, w in enumerate([12, 45, 10, 10, 10, 10, 10], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("📊 خلاصه")
    ws2.sheet_view.rightToLeft = True

    ws2.merge_cells("A1:B1")
    c = ws2["A1"]
    c.value = "📊 خلاصه پاسخنامه"
    c.font, c.fill, c.alignment = title_font, title_fill, center
    ws2.row_dimensions[1].height = 45

    total = len(data)
    answered = sum(1 for _, _, a in data if a > 0)
    stats = [
        ("تعداد کل سوالات", total),
        ("تعداد پاسخ‌های ثبت‌شده", answered),
        ("تعداد بی‌پاسخ", total - answered),
    ]

    row = 3
    for label, val in stats:
        c1 = ws2.cell(row=row, column=1, value=label)
        c1.font = Font(name="Tahoma", size=11, bold=True)
        c1.alignment, c1.border = right, border
        c1.fill = PatternFill("solid", fgColor="EFF6FF")

        c2 = ws2.cell(row=row, column=2, value=val)
        c2.font = Font(name="Tahoma", size=12, bold=True, color=NAVY)
        c2.alignment, c2.border = center, border
        row += 1

    row += 1
    ws2.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
    c = ws2.cell(row=row, column=1, value="توزیع پاسخ‌ها بر اساس گزینه")
    c.font = Font(name="Tahoma", size=13, bold=True, color=NAVY)
    c.alignment = center
    c.fill = PatternFill("solid", fgColor="DBEAFE")
    ws2.row_dimensions[row].height = 30
    row += 1

    for col, h in enumerate(["گزینه", "تعداد"], start=1):
        c = ws2.cell(row=row, column=col, value=h)
        c.font, c.fill, c.alignment, c.border = (
            header_font, header_fill, center, border
        )
    row += 1

    for opt in range(1, 6):
        count = sum(1 for _, _, a in data if a == opt)
        c1 = ws2.cell(row=row, column=1, value=f"گزینه {opt}")
        c1.font, c1.alignment, c1.border = cell_font, center, border
        c1.fill = even_fill if row % 2 == 0 else odd_fill

        c2 = ws2.cell(row=row, column=2, value=count)
        c2.font = Font(name="Tahoma", size=12, bold=True, color=GREEN_D)
        c2.alignment, c2.border, c2.fill = center, border, green_light_fill
        row += 1

    ws2.column_dimensions["A"].width = 28
    ws2.column_dimensions["B"].width = 15

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


async def main(page: ft.Page):
    page.title = "📝 ثبت پاسخنامه آزمون"
    page.rtl = True
    page.theme_mode = ft.ThemeMode.LIGHT
    page.padding = 12

    state = {
        "num_questions": 20,
        "answers": {},
        "question_texts": {},
        "dark": False,
        "rendered": 0,
    }

    file_picker = ft.FilePicker()
    page.services.append(file_picker)

    status_text = ft.Text("", size=13, color=ft.Colors.GREY_700)
    items_column = ft.Column(spacing=6)
    option_refs = {}
    text_refs = {}

    def update_status():
        answered = sum(
            1 for i in range(1, state["num_questions"] + 1)
            if state["answers"].get(i, 0) > 0
        )
        shown = state["rendered"]
        extra = ""
        if shown < state["num_questions"]:
            extra = f" | نمایش {shown} از {state['num_questions']}"
        status_text.value = (
            f"📊 {answered} از {state['num_questions']} سوال پاسخ داده شده "
            f"| 💡 کلیک دوباره = برداشتن انتخاب{extra}"
        )
        page.update()

    def style_option(container, selected, dark):
        if selected:
            container.bgcolor = ft.Colors.BLACK
            container.content.color = ft.Colors.WHITE
            container.border = ft.Border.all(2, ft.Colors.BLUE_400)
        else:
            container.bgcolor = (
                ft.Colors.SURFACE_CONTAINER_HIGHEST if dark else ft.Colors.WHITE
            )
            container.content.color = (
                ft.Colors.WHITE if dark else ft.Colors.BLACK_87
            )
            container.border = ft.Border.all(
                1, ft.Colors.BLUE_GREY_700 if dark else ft.Colors.BLUE_GREY_200
            )

    def toggle_answer(q_num, opt):
        current = state["answers"].get(q_num, 0)
        state["answers"][q_num] = 0 if current == opt else opt
        dark = state["dark"]
        chosen = state["answers"][q_num]
        for o in range(1, 6):
            cont = option_refs.get((q_num, o))
            if cont:
                style_option(cont, chosen == o, dark)
        update_status()

    def make_card(q):
        dark = state["dark"]
        row_bg = (
            ft.Colors.SURFACE_CONTAINER_HIGHEST if dark else ft.Colors.BLUE_GREY_50
        )
        tf = ft.TextField(
            value=state["question_texts"].get(q, ""),
            hint_text="متن سوال (اختیاری)",
            dense=True,
            border_radius=8,
            text_size=13,
            expand=True,
            on_change=lambda e, qn=q: state["question_texts"].__setitem__(
                qn, e.control.value
            ),
        )
        text_refs[q] = tf

        num_badge = ft.Container(
            width=40,
            height=38,
            alignment=ft.Alignment.CENTER,
            bgcolor=ft.Colors.BLUE_800,
            border_radius=10,
            content=ft.Text(
                str(q), color=ft.Colors.WHITE, weight=ft.FontWeight.BOLD
            ),
        )

        opts_row = ft.Row(spacing=6, alignment=ft.MainAxisAlignment.CENTER)
        chosen = state["answers"].get(q, 0)

        for opt in range(1, 6):
            txt = ft.Text(str(opt), weight=ft.FontWeight.BOLD, size=14)
            box = ft.Container(
                width=42,
                height=42,
                alignment=ft.Alignment.CENTER,
                border_radius=10,
                content=txt,
                on_click=lambda e, qn=q, o=opt: toggle_answer(qn, o),
            )
            style_option(box, chosen == opt, dark)
            option_refs[(q, opt)] = box
            opts_row.controls.append(box)

        return ft.Container(
            bgcolor=row_bg,
            border_radius=12,
            padding=10,
            content=ft.Column(
                spacing=8,
                controls=[
                    ft.Row(
                        spacing=8,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                        controls=[num_badge, tf],
                    ),
                    opts_row,
                ],
            ),
        )

    def load_more_chunk():
        if state["rendered"] >= state["num_questions"]:
            return
        start = state["rendered"] + 1
        end = min(state["rendered"] + CHUNK_SIZE, state["num_questions"])
        for q in range(start, end + 1):
            items_column.controls.append(make_card(q))
        state["rendered"] = end
        update_status()

    def rebuild_questions():
        items_column.controls.clear()
        option_refs.clear()
        text_refs.clear()
        state["rendered"] = 0
        load_more_chunk()
        page.update()

    def apply_count(new_val):
        try:
            n = int(new_val)
        except Exception:
            return
        n = max(1, min(MAX_QUESTIONS, n))
        state["num_questions"] = n
        num_field.value = str(n)
        rebuild_questions()

    def on_num_change(e):
        raw = (num_field.value or "").strip()
        if raw.isdigit():
            val = int(raw)
            if 1 <= val <= MAX_QUESTIONS:
                if val != state["num_questions"]:
                    state["num_questions"] = val
                    rebuild_questions()

    def toggle_theme(e):
        state["dark"] = not state["dark"]
        page.theme_mode = (
            ft.ThemeMode.DARK if state["dark"] else ft.ThemeMode.LIGHT
        )
        theme_btn.icon = (
            ft.Icons.LIGHT_MODE if state["dark"] else ft.Icons.DARK_MODE
        )
        theme_btn.tooltip = "حالت روز" if state["dark"] else "حالت شب"
        rebuild_questions()

    async def export_excel_click(e):
        for q, tf in text_refs.items():
            state["question_texts"][q] = tf.value or ""

        xlsx_bytes = build_excel_bytes(
            state["num_questions"],
            state["answers"],
            state["question_texts"],
        )
        fname = f"پاسخنامه_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"

        try:
            save_path = await file_picker.save_file(
                file_name=fname,
                allowed_extensions=["xlsx"],
                src_bytes=xlsx_bytes,
            )
            if save_path:
                page.snack_bar = ft.SnackBar(
                    ft.Text(f"✅ فایل ذخیره شد:\n{save_path}", size=12)
                )
                page.snack_bar.open = True
                page.update()
                return
        except Exception:
            pass

        tmp_path = os.path.join(tempfile.gettempdir(), fname)
        with open(tmp_path, "wb") as f:
            f.write(xlsx_bytes)
        page.snack_bar = ft.SnackBar(
            ft.Text(f"فایل در مسیر موقت ذخیره شد:\n{tmp_path}", size=12)
        )
        page.snack_bar.open = True
        page.update()

    def clear_all(e):
        state["answers"].clear()
        state["question_texts"].clear()
        state["num_questions"] = 20
        num_field.value = "20"
        rebuild_questions()

    def on_list_scroll(e):
        try:
            if e.pixels >= e.max_scroll_extent - 600:
                if state["rendered"] < state["num_questions"]:
                    load_more_chunk()
        except Exception:
            pass

    theme_btn = ft.IconButton(
        icon=ft.Icons.DARK_MODE,
        tooltip="حالت شب",
        on_click=toggle_theme,
    )

    page.appbar = ft.AppBar(
        title=ft.Text("📝 ثبت پاسخنامه آزمون", weight=ft.FontWeight.BOLD),
        center_title=True,
        bgcolor=ft.Colors.INDIGO_900,
        color=ft.Colors.WHITE,
        actions=[theme_btn],
    )

    num_field = ft.TextField(
        value="20",
        width=90,
        dense=True,
        text_align=ft.TextAlign.CENTER,
        keyboard_type=ft.KeyboardType.NUMBER,
        label="۱ تا ۲۵۰۰",
        on_change=on_num_change,
        on_submit=lambda e: apply_count(num_field.value),
    )

    top_panel = ft.Container(
        padding=10,
        border_radius=12,
        bgcolor=ft.Colors.SURFACE_CONTAINER_HIGHEST,
        content=ft.Column(
            spacing=8,
            controls=[
                ft.Row(
                    spacing=8,
                    wrap=True,
                    run_spacing=8,
                    controls=[
                        ft.Text("تعداد سوالات:", weight=ft.FontWeight.BOLD),
                        num_field,
                        ft.FilledButton(
                            "اعمال",
                            icon=ft.Icons.REFRESH,
                            on_click=lambda e: apply_count(num_field.value),
                        ),
                        ft.FilledTonalButton(
                            "خروجی اکسل",
                            icon=ft.Icons.TABLE_VIEW,
                            on_click=export_excel_click,
                        ),
                        ft.OutlinedButton(
                            "پاک کردن",
                            icon=ft.Icons.DELETE_OUTLINE,
                            on_click=clear_all,
                        ),
                    ],
                ),
                status_text,
            ],
        ),
    )

    list_view = ft.ListView(
        expand=True,
        spacing=6,
        on_scroll=on_list_scroll,
        controls=[items_column],
    )

    page.add(
        ft.SafeArea(
            content=ft.Column(
                spacing=10,
                expand=True,
                controls=[
                    top_panel,
                    ft.Container(
                        expand=True,
                        padding=4,
                        content=list_view,
                    ),
                ],
            ),
            expand=True,
        )
    )

    rebuild_questions()
    page.update()


if __name__ == "__main__":
    ft.run(main)
