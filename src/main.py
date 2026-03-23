# Bu dosya Flet tabanlı bir scouting uygulamasıdır.
# Python ile UI oluşturur, kayıtları JSON ve Excel'e kaydeder.
# Kullanılan sürümler: flet 0.82.2, openpyxl (isteğe bağlı).

import flet as ft
import json
import os
from collections import defaultdict
from io import BytesIO

# Openpyxl yüklüyse Excel export özelliği aktif olur.
try:
    from openpyxl import Workbook
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# Verilerin saklanacağı dosya adları
DATA_FILE = "data.json"
EXCEL_FILE = "scouting.xlsx"

# ═══════════════════════════════════════════════════════════
#  RENK PALETİ
# ═══════════════════════════════════════════════════════════
BG         = "#C50000"   # ana arka plan
SURFACE    = "#271111"   # kart yüzeyi
SURFACE2   = "#1A2235"   # iç kart / vurgu alan
BORDER     = "#1E2D45"   # kenarlık
ACCENT     = "#2563EB"   # mavi vurgu
ACCENT2    = "#3B82F6"   # açık mavi
AMBER      = "#F59E0B"   # sarı vurgu
GREEN      = "#10B981"   # yeşil
RED_C      = "#EF4444"   # kırmızı
PURPLE     = "#8B5CF6"   # mor
TEXT_PRI   = "#F1F5F9"   # birincil metin
TEXT_SEC   = "#94A3B8"   # ikincil metin
TEXT_DIM   = "#475569"   # soluk metin


def main(page: ft.Page):
    # Ana uygulama fonksiyonu: page objesi burada hazırlanır.
    # Bu fonksiyon flet.app(target=main) ile başlatılır.

    # ─── SAYFA KONFİGÜRASYONU ──────────────────────────────────────────────
    page.title       = "LANCE 10203 PRO Scouting"
    page.theme_mode  = ft.ThemeMode.DARK
    page.bgcolor     = BG
    page.scroll      = ft.ScrollMode.AUTO
    page.padding     = ft.padding.symmetric(horizontal=16, vertical=20)
    page.window_width  = 480
    page.window_height = 920

    # ─── VERİ YÜKLEME ──────────────────────────────────────────────────────
    all_data: list[dict] = []
    if os.path.exists(DATA_FILE):
        with open(DATA_FILE, "r", encoding="utf-8") as f:
            for line in f:
                try:
                    all_data.append(json.loads(line.strip()))
                except Exception:
                    pass

    checkboxes: list[ft.Checkbox] = []
    edit_index = None  # düzenleme modu için

    # Her platformda (Android, desktop) doğrudan indirme sağlayacak şekilde
    # dosya seçiciden vazgeçiliyor. Uygulama standart dosya sistemine kaydeder.

    # ═══════════════════════════════════════════════════════
    #  YARDIMCI BİLEŞENLER
    # ═══════════════════════════════════════════════════════

    def divider():
        return ft.Container(height=1, bgcolor=BORDER, margin=ft.margin.symmetric(vertical=10))

    def section_label(text: str, icon, color: str = ACCENT2):
        return ft.Row([
            ft.Container(
                ft.Icon(icon, size=14, color=color),
                bgcolor=color + "22",
                border_radius=6,
                padding=5,
            ),
            ft.Text(text, size=13, weight=ft.FontWeight.BOLD,
                    color=color, style=ft.TextStyle(letter_spacing=1.2)),
        ], spacing=8)

    def card(content: ft.Control, border_color: str = BORDER):
        return ft.Container(
            content=content,
            bgcolor=SURFACE,
            border_radius=16,
            padding=ft.padding.all(18),
            border=ft.border.all(1, border_color),
            margin=ft.margin.only(bottom=12),
            shadow=ft.BoxShadow(
                spread_radius=0, blur_radius=12,
                color="#00000033", offset=ft.Offset(0, 4)
            ),
        )

    def styled_tf(label: str, icon, kbd=ft.KeyboardType.TEXT, hint: str = ""):
        return ft.TextField(
            label=label,
            hint_text=hint,
            keyboard_type=kbd,
            prefix_icon=icon,
            border_color=BORDER,
            focused_border_color=ACCENT,
            label_style=ft.TextStyle(color=TEXT_SEC, size=13),
            text_style=ft.TextStyle(color=TEXT_PRI, size=14),
            cursor_color=ACCENT2,
            bgcolor=SURFACE2,
            border_radius=10,
        )

    def styled_dd(label: str, options: list[str]):
        return ft.Dropdown(
            label=label,
            options=[ft.dropdown.Option(o) for o in options],
            border_color=BORDER,
            focused_border_color=ACCENT,
            label_style=ft.TextStyle(color=TEXT_SEC, size=13),
            text_style=ft.TextStyle(color=TEXT_PRI, size=14),
            bgcolor=SURFACE2,
            border_radius=10,
        )

    def make_counter(label: str, accent: str = ACCENT2):
        display = ft.Text("0", size=36, weight=ft.FontWeight.W_900, color=accent)
        lbl_txt = ft.Text(label, size=11, color=TEXT_DIM, weight=ft.FontWeight.W_500)

        def change(d):
            v = int(display.value) + d
            if v >= 0:
                display.value = str(v)
                display.update()

        minus_btn = ft.Container(
            ft.Icon(ft.Icons.REMOVE, size=18, color=RED_C),
            bgcolor=RED_C + "22",
            border_radius=8,
            padding=8,
            on_click=lambda _: change(-1),
            ink=True,
        )
        plus_btn = ft.Container(
            ft.Icon(ft.Icons.ADD, size=18, color=GREEN),
            bgcolor=GREEN + "22",
            border_radius=8,
            padding=8,
            on_click=lambda _: change(1),
            ink=True,
        )

        widget = ft.Row([
            minus_btn,
            ft.Column([display, lbl_txt],
                      horizontal_alignment=ft.CrossAxisAlignment.CENTER,
                      spacing=0),
            plus_btn,
        ], alignment=ft.MainAxisAlignment.CENTER, spacing=12)

        return widget, display

    def cb(label: str):
        c = ft.Checkbox(
            label=label,
            value=False,
            active_color=ACCENT,
            check_color=TEXT_PRI,
            label_style=ft.TextStyle(color=TEXT_SEC, size=13),
        )
        checkboxes.append(c)
        return c

    def action_btn(text: str, icon, color: str, on_click):
        return ft.Container(
            content=ft.Row([
                ft.Icon(icon, size=16, color=color),
                ft.Text(text, size=13, weight=ft.FontWeight.BOLD, color=color),
            ], alignment=ft.MainAxisAlignment.CENTER, spacing=8),
            bgcolor=color + "18",
            border=ft.border.all(1, color + "44"),
            border_radius=10,
            padding=ft.padding.symmetric(horizontal=16, vertical=12),
            on_click=on_click,
            ink=True,
            expand=True,
        )

    # ═══════════════════════════════════════════════════════
    #  GİRİŞ ALANLARI
    # ═══════════════════════════════════════════════════════
    tf_team  = styled_tf("Takım No", ft.Icons.TAG, ft.KeyboardType.NUMBER)
    tf_match = styled_tf("Maç No",   ft.Icons.SPORTS_SCORE, ft.KeyboardType.NUMBER)

    dd_status = styled_dd("Robot Durumu", [
        "Normal",
        "Robot bozuldu",
        "Maça çıkmadı",
    ])

    # ═══════════════════════════════════════════════════════
    #  SAYAÇLAR
    # ═══════════════════════════════════════════════════════
    auto_widget, auto_cnt   = make_counter("OTONOM",   AMBER)
    tele_widget, tele_cnt   = make_counter("TELEOP",    ACCENT2)
    pen_widget,  pen_cnt    = make_counter("PENALTI",   RED_C)

    # ═══════════════════════════════════════════════════════
    #  NOTLAR
    # ═══════════════════════════════════════════════════════
    notes_tf = ft.TextField(
        label="Notlar",
        hint_text="Gözlemler, özel durumlar...",
        multiline=True,
        min_lines=3,
        max_lines=5,
        border_color=BORDER,
        focused_border_color=ACCENT,
        label_style=ft.TextStyle(color=TEXT_SEC, size=13),
        text_style=ft.TextStyle(color=TEXT_PRI, size=14),
        bgcolor=SURFACE2,
        border_radius=10,
    )

    # ═══════════════════════════════════════════════════════
    #  TAKIMLAR LİSTESİ
    # ═══════════════════════════════════════════════════════
    team_list = ft.Column(spacing=6)

    def refresh_teams(e=None):
        team_list.controls.clear()
        if not all_data:
            team_list.controls.append(
                ft.Text("Henüz kayıt yok.", color=TEXT_DIM, size=13,
                        text_align=ft.TextAlign.CENTER)
            )
        else:
            for idx, d in enumerate(reversed(all_data[-20:])):   # son 20 kayıt
                score = safe_int(d.get("auto", 0)) + safe_int(d.get("tele", 0)) - safe_int(d.get("penalty", 0))
                real_index = len(all_data) - 1 - idx
                team_list.controls.append(
                    ft.Container(
                        content=ft.Row([
                            ft.Column([
                                ft.Text(f"Takım {d.get('team','?')}",
                                        size=14, weight=ft.FontWeight.BOLD, color=TEXT_PRI),
                                ft.Text(f"Maç {d.get('match','?')}  •  {d.get('status','')}",
                                        size=12, color=TEXT_SEC),
                            ], spacing=2, expand=True),
                            ft.Container(
                                ft.Text(f"+{score}", size=16,
                                        weight=ft.FontWeight.W_900,
                                        color=GREEN if score >= 0 else RED_C),
                                bgcolor=(GREEN if score >= 0 else RED_C) + "22",
                                border_radius=8,
                                padding=ft.padding.symmetric(horizontal=10, vertical=4),
                            ),
                        ], alignment=ft.MainAxisAlignment.SPACE_BETWEEN),
                        bgcolor=SURFACE2,
                        border_radius=10,
                        padding=ft.padding.symmetric(horizontal=14, vertical=10),
                        border=ft.border.all(1, BORDER),
                        on_click=lambda e, idx=real_index: edit_record(idx),
                        ink=True,
                    )
                )
        page.update()

    # ═══════════════════════════════════════════════════════
    #  TAKIM DETAYI
    # ═══════════════════════════════════════════════════════
    # Güvenli sayıya çevirme fonksiyonu.
    # Farklı tiplerden (str, list, tuple, None) sayı alır, hata yoksa int döndürür.
    def safe_int(value):
        if isinstance(value, bool):
            return int(value)
        if isinstance(value, (int, float)):
            return int(value)
        if isinstance(value, str):
            try:
                return int(float(value.strip()))
            except Exception:
                return 0
        if isinstance(value, (list, tuple, set)):
            total = 0
            for item in value:
                try:
                    total += int(float(item))
                except Exception:
                    continue
            return total
        return 0

    def edit_record(index):
        nonlocal edit_index
        if index < 0 or index >= len(all_data):
            return
        data = all_data[index]
        tf_team.value = str(data.get("team", ""))
        tf_match.value = str(data.get("match", ""))
        auto_cnt.value = str(data.get("auto", 0))
        tele_cnt.value = str(data.get("tele", 0))
        pen_cnt.value = str(data.get("penalty", 0))
        dd_status.value = data.get("status", "Normal")
        notes_tf.value = str(data.get("notes", ""))

        checkbox_values = data.get("checkboxes", {})
        for c in checkboxes:
            c.value = checkbox_values.get(c.label, False)

        edit_index = index
        page.snack_bar = ft.SnackBar(
            ft.Text(f"✍️ Düzenleme modu: Takım {data.get('team', '?')} Maç {data.get('match', '?')}", color=TEXT_PRI),
            bgcolor="#1E3A5F", open=True,
        )
        page.update()

    def show_team_detail(team_id):
        matches = [d for d in all_data if d.get("team") == team_id]
        if not matches:
            rows = [ft.Text("Veri yok.", color=TEXT_SEC)]
        else:
            rows = []
            for m in matches:
                score = safe_int(m.get("auto", 0)) + safe_int(m.get("tele", 0)) - safe_int(m.get("penalty", 0))
                rows.append(ft.Container(
                    content=ft.Row([
                        ft.Text(f"Maç {m.get('match','?')}", size=13,
                                color=TEXT_PRI, weight=ft.FontWeight.BOLD, expand=True),
                        ft.Text(
                            f"A:{m.get('auto',0)}  T:{m.get('tele',0)}  P:{m.get('penalty',0)}  ={score}",
                            size=12, color=TEXT_SEC),
                    ]),
                    bgcolor=SURFACE2, border_radius=8,
                    padding=ft.padding.symmetric(horizontal=12, vertical=8),
                ))

        dlg = ft.AlertDialog(
            title=ft.Text(f"Takım {team_id}", color=TEXT_PRI,
                          weight=ft.FontWeight.BOLD),
            content=ft.Column(rows, spacing=6, scroll=ft.ScrollMode.AUTO,
                              height=300),
            bgcolor=SURFACE,
            shape=ft.RoundedRectangleBorder(radius=14),
        )
        page.dialog = dlg
        dlg.open = True
        page.update()

    # Takımlar bazında genel bakış görüntüleme fonksiyonu.
    # Bu fonksiyon 'TAKIMLARI GÖRÜNTÜLE' butonuna basılınca tetiklenir.
    def show_team_overview(e=None):
        teams: dict[str, list] = defaultdict(list)
        for d in all_data:
            teams[str(d.get("team", "?"))].append(d)

        if not teams:
            page.snack_bar = ft.SnackBar(
                ft.Text("Veri yok: önce kayıt ekleyin.", color=TEXT_PRI),
                bgcolor="#7C2D12", open=True,
            )
            page.update()
            return

        page.snack_bar = ft.SnackBar(
            ft.Text(f"Takım genel bakış açılıyor ({len(teams)} takım).", color=TEXT_PRI),
            bgcolor="#1E3A5F", open=True,
        )
        page.update()

        rows = []

        def team_sort_key(item):
            team_id = item[0]
            if str(team_id).isdigit():
                return (0, int(team_id))
            return (1, str(team_id))

        for team, entries in sorted(teams.items(), key=team_sort_key):
            entries_sorted = sorted(entries, key=lambda x: safe_int(x.get("match", 0)))
            scores = [safe_int(x.get("auto", 0)) + safe_int(x.get("tele", 0)) - safe_int(x.get("penalty", 0)) for x in entries_sorted]
            avg_score = round(sum(scores) / len(scores), 2) if scores else 0
            max_score = max(scores) if scores else 0
            min_score = min(scores) if scores else 0

            detail_text = " | ".join([f"M{safe_int(x.get('match',0))}: A{safe_int(x.get('auto',0))} T{safe_int(x.get('tele',0))} P{safe_int(x.get('penalty',0))} ({safe_int(x.get('auto',0))+safe_int(x.get('tele',0))-safe_int(x.get('penalty',0))})" for x in entries_sorted])
            if len(detail_text) > 380:
                detail_text = detail_text[:380] + "..."

            rows.append(ft.Container(
                content=ft.Column([
                    ft.Row([
                        ft.Text(f"Takım {team}", size=14, weight=ft.FontWeight.BOLD, color=TEXT_PRI),
                        ft.Text(f"Maç: {len(entries_sorted)}  Ortalama: {avg_score}  En yüksek: {max_score}  En düşük: {min_score}", size=11, color=TEXT_SEC),
                    ], alignment=ft.MainAxisAlignment.SPACE_BETWEEN),
                    ft.Text(detail_text, size=11, color=TEXT_DIM),
                ], spacing=4),
                bgcolor=SURFACE2,
                padding=ft.padding.symmetric(vertical=10, horizontal=10),
                border=ft.border.all(1, BORDER),
                border_radius=10,
                margin=ft.margin.only(bottom=8),
            ))

        teams_view = ft.Container(
            content=ft.Column([
                ft.Row([
                    ft.Text("Takım Genel Bakış", size=18, weight=ft.FontWeight.BOLD, color=TEXT_PRI),
                    ft.ElevatedButton("Geri", on_click=lambda e: show_main_screen(), style=ft.ButtonStyle(bgcolor=ACCENT2)),
                ], alignment=ft.MainAxisAlignment.SPACE_BETWEEN),
                ft.Container(height=10),
                ft.Column(rows, spacing=8),
            ], spacing=10),
            bgcolor=BG,
        )

        # View zaten varsa sil ve tekrar ekle (güncel veri için)
        page.controls.clear()
        page.add(teams_view)
        page.update()

    def show_main_screen():
        page.controls.clear()
        page.add(main_container)
        refresh_teams()
        page.update()

    # ═══════════════════════════════════════════════════════
    #  EN İYİ ROBOTLAR
    # ═══════════════════════════════════════════════════════
    def best_robot(e):
        scores: dict[str, list] = defaultdict(list)
        for d in all_data:
            s = safe_int(d.get("auto", 0)) + safe_int(d.get("tele", 0)) - safe_int(d.get("penalty", 0))
            scores[d.get("team", "?")].append(s)

        avg = sorted(
            {t: sum(v) / len(v) for t, v in scores.items()}.items(),
            key=lambda x: x[1], reverse=True
        )[:5]

        if not avg:
            rows = [ft.Text("Veri yok.", color=TEXT_SEC)]
        else:
            rows = []
            medals = ["🥇", "🥈", "🥉", "4.", "5."]
            for i, (team, score) in enumerate(avg):
                rows.append(ft.Container(
                    content=ft.Row([
                        ft.Text(medals[i], size=20),
                        ft.Text(f"Takım {team}", size=14,
                                color=TEXT_PRI, weight=ft.FontWeight.BOLD, expand=True),
                        ft.Text(f"{round(score, 1)} ort.", size=13, color=AMBER),
                    ], spacing=10),
                    bgcolor=SURFACE2, border_radius=10,
                    padding=ft.padding.symmetric(horizontal=14, vertical=10),
                ))

        dlg = ft.AlertDialog(
            title=ft.Text("En İyi 5 Robot", color=AMBER,
                          weight=ft.FontWeight.BOLD),
            content=ft.Column(rows, spacing=6),
            bgcolor=SURFACE,
            shape=ft.RoundedRectangleBorder(radius=14),
        )
        page.dialog = dlg
        dlg.open = True
        page.update()

    # ═══════════════════════════════════════════════════════
    #  KAYDET
    # ═══════════════════════════════════════════════════════
    def save(e):
        nonlocal edit_index
        if not tf_team.value or not tf_match.value:
            page.snack_bar = ft.SnackBar(
                ft.Text("⚠  Takım ve maç numarası zorunlu!", color=TEXT_PRI),
                bgcolor="#7C2D12", open=True,
            )
            page.update()
            return

        data = {
            "team":      tf_team.value.strip(),
            "match":     tf_match.value.strip(),
            "auto":      safe_int(auto_cnt.value),
            "tele":      safe_int(tele_cnt.value),
            "penalty":   safe_int(pen_cnt.value),
            "status":    dd_status.value or "Normal",
            "notes":     notes_tf.value,
            "checkboxes": {c.label: c.value for c in checkboxes},
        }

        if edit_index is None:
            all_data.append(data)
        else:
            all_data[edit_index] = data

        with open(DATA_FILE, "w", encoding="utf-8") as f:
            for d in all_data:
                f.write(json.dumps(d, ensure_ascii=False) + "\n")

        # Formu temizle
        tf_team.value  = ""
        tf_match.value = ""
        auto_cnt.value = "0"
        tele_cnt.value = "0"
        pen_cnt.value  = "0"
        notes_tf.value = ""
        dd_status.value = None
        for c in checkboxes:
            c.value = False

        edit_index = None

        page.snack_bar = ft.SnackBar(
            ft.Text("✓  Veri kaydedildi!", color=TEXT_PRI),
            bgcolor="#064E3B", open=True,
        )
        page.update()

        # Kayıtları tazeleyelim (otomatik güncelleme)
        refresh_teams()

        # Formu temizle
        tf_team.value  = ""
        tf_match.value = ""
        auto_cnt.value = "0"
        tele_cnt.value = "0"
        pen_cnt.value  = "0"
        notes_tf.value = ""
        dd_status.value = None
        for c in checkboxes:
            c.value = False

        edit_index = None
        page.snack_bar = ft.SnackBar(
            ft.Text("✓  Veri kaydedildi!", color=TEXT_PRI),
            bgcolor="#064E3B", open=True,
        )
        page.update()

    # ═══════════════════════════════════════════════════════
    #  EXCEL EXPORT
    # ═══════════════════════════════════════════════════════
    def export_excel(e):
        if not all_data:
            page.snack_bar = ft.SnackBar(
                ft.Text("⚠  Önce veri kaydedin, sonra Excel/CSV dışa aktarın.", color=TEXT_PRI),
                bgcolor="#7C2D12", open=True,
            )
            page.update()
            return

        headers = ["Takım", "Maç", "Otonom", "Teleop", "Penaltı", "Toplam", "Durum", "Notlar"]

        def save_bytes(path, data_bytes):
            try:
                os.makedirs(os.path.dirname(path), exist_ok=True)
                with open(path, "wb") as f:
                    f.write(data_bytes)
                return True
            except Exception as ex:
                print(f"save_bytes hatası: {path} -> {ex}")
                return False

        def save_csv(path):
            try:
                os.makedirs(os.path.dirname(path), exist_ok=True)
                with open(path, "w", encoding="utf-8", newline="") as f:
                    f.write(";".join(headers) + "\n")
                    for d in all_data:
                        auto = safe_int(d.get("auto", 0))
                        tele = safe_int(d.get("tele", 0))
                        penalty = safe_int(d.get("penalty", 0))
                        total = auto + tele - penalty
                        row = [
                            str(d.get("team", "")),
                            str(d.get("match", "")),
                            str(auto),
                            str(tele),
                            str(penalty),
                            str(total),
                            str(d.get("status", "")),
                            str(d.get("notes", "")),
                        ]
                        f.write(";".join(row) + "\n")
                return True
            except Exception as ex:
                print(f"save_csv hatası: {path} -> {ex}")
                return False

        home_dir = os.path.expanduser("~") or os.getcwd()
        download_dirs = [
            os.getcwd(),
            os.path.join(home_dir, "Downloads"),
            os.path.join(home_dir, "Download"),
            os.path.join(home_dir, "Desktop"),
            os.path.join(home_dir, "storage", "emulated", "0", "Download"),
            os.path.join(os.path.sep, "sdcard", "Download"),
        ]

        target_path = None
        xlsx_bytes = None

        if HAS_OPENPYXL:
            try:
                wb = Workbook()
                ws = wb.active
                ws.title = "Scouting Data"
                ws.append(headers)
                for d in all_data:
                    auto = safe_int(d.get("auto", 0))
                    tele = safe_int(d.get("tele", 0))
                    penalty = safe_int(d.get("penalty", 0))
                    total = auto + tele - penalty
                    ws.append([
                        d.get("team"),
                        d.get("match"),
                        auto,
                        tele,
                        penalty,
                        total,
                        d.get("status"),
                        d.get("notes"),
                    ])
                buffer = BytesIO()
                wb.save(buffer)
                xlsx_bytes = buffer.getvalue()
            except Exception as ex:
                print(f"openpyxl oluşturma hatası: {ex}")
                xlsx_bytes = None

        if xlsx_bytes is not None:
            for d in download_dirs:
                try_path = os.path.join(d, EXCEL_FILE)
                if save_bytes(try_path, xlsx_bytes):
                    target_path = try_path
                    break

        if target_path:
            page.snack_bar = ft.SnackBar(
                ft.Text(f"✓  Excel olarak kaydedildi: {target_path}", color=TEXT_PRI),
                bgcolor="#1E3A5F", open=True,
            )
            page.update()
            return

        csv_path = None
        for d in download_dirs:
            try_path = os.path.join(d, "scouting.csv")
            if save_csv(try_path):
                csv_path = try_path
                break

        if csv_path:
            page.snack_bar = ft.SnackBar(
                ft.Text(f"✓  CSV olarak kaydedildi: {csv_path}", color=TEXT_PRI),
                bgcolor="#1E3A5F", open=True,
            )
            page.update()
            return

        page.snack_bar = ft.SnackBar(
            ft.Text("✗  Dosya kaydedilemedi. Yazma izinlerini kontrol edin ve tekrar deneyin.", color=TEXT_PRI),
            bgcolor="#7C2D12", open=True,
        )
        page.update()

    # ═══════════════════════════════════════════════════════
    #  SAYFA YAPISI
    # ═══════════════════════════════════════════════════════

    # 1. BAŞLIK
    header = ft.Container(
        content=ft.Row([
            ft.Column([
                ft.Text("LANCE  10203", size=24, weight=ft.FontWeight.W_900,
                        color=TEXT_PRI, style=ft.TextStyle(letter_spacing=2)),
                ft.Text("PRO SCOUTING  ·  2026", size=11, color=TEXT_DIM,
                        style=ft.TextStyle(letter_spacing=1.5)),
            ], spacing=2),
            ft.Container(
                ft.Icon(ft.Icons.PRECISION_MANUFACTURING, size=32, color=ACCENT2),
                bgcolor=ACCENT + "22", border_radius=12, padding=10,
            ),
        ], alignment=ft.MainAxisAlignment.SPACE_BETWEEN),
        bgcolor=SURFACE,
        border_radius=16,
        padding=ft.padding.symmetric(horizontal=20, vertical=16),
        border=ft.border.all(1, ACCENT + "44"),
        margin=ft.margin.only(bottom=16),
    )

    # 2. MAÇA GİRİŞ KARTI
    info_card = card(ft.Column([
        section_label("MAÇA GİRİŞ", ft.Icons.INFO_OUTLINE, ACCENT2),
        divider(),
        ft.Row([tf_team, tf_match], spacing=10),
        ft.Container(height=6),
        dd_status,
    ], spacing=8), border_color=ACCENT + "33")

    # 3. PUANLAMA KARTI
    scoring_card = card(ft.Column([
        section_label("PUANLAMA", ft.Icons.SCOREBOARD_OUTLINED, AMBER),
        divider(),
        ft.Row([
            ft.Container(auto_widget, expand=1),
            ft.Container(width=1, bgcolor=BORDER, height=60),
            ft.Container(tele_widget, expand=1),
            ft.Container(width=1, bgcolor=BORDER, height=60),
            ft.Container(pen_widget,  expand=1),
        ], alignment=ft.MainAxisAlignment.SPACE_AROUND),
    ], spacing=4), border_color=AMBER + "33")

    # 4. GÖREVLER KARTI
    tasks_card = card(ft.Column([
        section_label("GÖREVLER", ft.Icons.CHECK_BOX_OUTLINED, GREEN),
        divider(),
        ft.Row([
            ft.Column([cb("Savunma yaptı"), cb("Hızlı robot")], spacing=4, expand=1),
            ft.Column([cb("Dengeli robot"), cb("İstikrarlıydı")], spacing=4, expand=1),
        ]),
    ], spacing=4), border_color=GREEN + "33")

    # 5. NOTLAR KARTI
    notes_card = card(ft.Column([
        section_label("NOTLAR", ft.Icons.NOTES_OUTLINED, PURPLE),
        divider(),
        notes_tf,
    ], spacing=4), border_color=PURPLE + "33")

    # 6. AKSİYON BUTONLARI
    btn_row1 = ft.Row([
        action_btn("KAYDET",       ft.Icons.SAVE_ALT,       GREEN,  save),
        action_btn("EXCEL EXPORT", ft.Icons.TABLE_CHART,    ACCENT2, export_excel),
    ], spacing=10)

    btn_row2 = ft.Row([
        action_btn("TAKIMLARI GÖRÜNTÜLE", ft.Icons.GROUP, ACCENT2, show_team_overview),
    ], spacing=10)

    # 7. KAYIT LİSTESİ KARTI
    list_card = card(ft.Column([
        section_label("SON KAYITLAR", ft.Icons.HISTORY, TEXT_SEC),
        divider(),
        team_list,
    ], spacing=4))

    # ─── ANA EKRAN KONTEYNERİ ─────────────────────────────────────────────
    main_container = ft.Column([
        header,
        info_card,
        scoring_card,
        tasks_card,
        notes_card,
        ft.Container(
            content=ft.Column([btn_row1, ft.Container(height=6), btn_row2], spacing=0),
            margin=ft.margin.only(bottom=12),
        ),
        list_card,
        ft.Container(height=24),
    ], spacing=12)

    def show_main_screen():
        page.controls.clear()
        page.add(main_container)
        refresh_teams()
        page.update()

    # Başlangıçta ana ekranı göster
    show_main_screen()


ft.app(target=main)

# Flet 0.82.2 — Python 3.13.2 — Windows 11 (AMD64)