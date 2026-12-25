"""Streamlit UI: Tushum DOCX reports (Kalendar bilan)."""

from __future__ import annotations

import logging
import tempfile
from datetime import date, datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import streamlit as st

from app.tushum import Inspector, TushumInputs, generate_tushum_report
from app.tushum.assignments import PERSONAL_INSPECTORS, default_selected_names
from app.tushum.parsers import parse_kuzatuv_xlsx, parse_osago_xlsx

logger = logging.getLogger(__name__)

ROOT = Path(__file__).resolve().parent
TEMPLATES_DIR = ROOT / "templates"

DOCX_MIME = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
)

UZ_MONTHS = {
    1: "yanvar", 2: "fevral", 3: "mart", 4: "aprel",
    5: "may", 6: "iyun", 7: "iyul", 8: "avgust",
    9: "sentabr", 10: "oktabr", 11: "noyabr", 12: "dekabr",
}


def _today_tashkent() -> date:
    return datetime.now(ZoneInfo("Asia/Tashkent")).date()


def _format_period(d_start: date, d_end: date) -> str:
    d_start, d_end = sorted([d_start, d_end])
    if d_start == d_end:
        return f"{d_start.day}-{UZ_MONTHS[d_start.month]}"
    if d_start.month == d_end.month:
        return f"{d_start.day}-{d_end.day}-{UZ_MONTHS[d_end.month]}"
    return (
        f"{d_start.day}-{UZ_MONTHS[d_start.month]}-"
        f"{d_end.day}-{UZ_MONTHS[d_end.month]}"
    )


def _file_key(uploaded) -> str:
    """Yuklangan fayl uchun barqaror kalit (yangi fayl -> yangi kalit)."""
    import hashlib
    return hashlib.sha256(uploaded.getvalue()).hexdigest()


def _save_upload(uploaded, folder: Path, preferred_name: str) -> Path | None:
    if uploaded is None:
        return None
    suffix = Path(uploaded.name).suffix or Path(preferred_name).suffix
    path = folder / f"{Path(preferred_name).stem}{suffix}"
    path.write_bytes(uploaded.getvalue())
    return path


@st.cache_data(show_spinner=False, max_entries=10)
def _get_company_names_cached(file_bytes: bytes, filename: str, kind: str) -> list[str]:
    with tempfile.NamedTemporaryFile(suffix=Path(filename).suffix, delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = Path(tmp.name)
    try:
        data = parse_kuzatuv_xlsx(tmp_path) if kind == "kuzatuv" else parse_osago_xlsx(tmp_path)
        return [row.name for row in data.rows]
    finally:
        if tmp_path.exists():
            tmp_path.unlink()


def _generate_tushum(
    inspectors: list[Inspector],
    period: str,
    files: dict,
    kuz_assign: dict,
    osa_assign: dict,
) -> list[tuple[str, bytes]] | None:
    with st.spinner("Формирование отчёта…"):
        try:
            with tempfile.TemporaryDirectory(prefix="tushum_out_") as tmp:
                folder = Path(tmp)
                out_dir = folder / "output"
                out_dir.mkdir(exist_ok=True)
                inputs = TushumInputs(
                    kuzatuv_pdf=_save_upload(files["kuz_pdf"], folder, "KUZATUV.pdf"),
                    kuzatuv_xlsx=_save_upload(files["kuz_xlsx"], folder, "KUZATUV.xlsx"),
                    osago_pdf=_save_upload(files["osa_pdf"], folder, "OSAGO.pdf"),
                    osago_xlsx=_save_upload(files["osa_xlsx"], folder, "OSAGO.xlsx"),
                    period_text=period,
                    templates_dir=TEMPLATES_DIR,
                    output_dir=out_dir,
                    kuzatuv_assignments=kuz_assign if files["kuz_xlsx"] else None,
                    osago_assignments=osa_assign if files["osa_xlsx"] else None,
                )
                results: list[tuple[str, bytes]] = []
                for item in inspectors:
                    path = generate_tushum_report(item, inputs)
                    results.append((path.name, path.read_bytes()))
                return results
        except Exception as exc:  # noqa: BLE001
            logger.exception("Tushum report generation failed")
            st.error(f"Ошибка: {exc}")
            return None


def _show_tushum_results(current_period: str | None) -> None:
    saved = st.session_state.get("tushum_results")
    if not saved:
        return
    if saved["period"] != current_period:
        st.info(
            f"Ранее сформированные файлы относятся к периоду «{saved['period']}». "
            "Нажмите «Сформировать отчёт» ещё раз для нового периода."
        )
        return
    results = saved["files"]
    st.success(f"Готово: {len(results)} файл(ов) — период: {saved['period']}")
    for name, data in results:
        st.download_button(
            label=f"Скачать {name}",
            data=data,
            file_name=name,
            mime=DOCX_MIME,
            key=f"dl_{name}",
        )


def _daily_upload(f, osago):
    from io import BytesIO
    from decimal import Decimal
    from openpyxl import load_workbook, Workbook
    if f is None:
        return None
    b = load_workbook(BytesIO(f.getvalue()), data_only=True, read_only=True)
    try:
        s = b["Kunlik"] if "Kunlik" in b.sheetnames else b.worksheets[0]
        grid = list(s.iter_rows(max_row=23, max_col=19, values_only=True))
        def cell(c, r):
            return grid[r-1][ord(c)-65]
        def jami(c):
            return str(cell(c,9)).strip().lower().startswith("jami")
        if not jami("B") and not jami("C"):
            if cell("A1") is None and cell("A2") is None:
                raise ValueError("Excel shakli tanilmadi. Kunlik yoki 5 ustunli jadvalni tanlang.")
            return f
        if not jami("C" if osago else "B"):
            raise ValueError("OSAGO va KUZATUV fayllari joyini tekshiring.")
        cols = "MQRS" if osago else "JKLM"
        out = Workbook()
        w = out.active
        w.append(["Kompaniya","Polis","Mukofot","Tashkilot","MBL"])
        def number(c,r):
            try:
                n = Decimal(str(cell(c,r)).replace(" ","").replace(",","."))
                if not n.is_finite() or n<0:
                    raise ValueError
                return n
            except Exception:
                raise ValueError(f"{c}{r} soni o‘qilmadi. Excelda qayta hisoblab saqlang.")
        count = 0
        for r in range(10,13 if osago else 23):
            name = str(cell("C",r) or "").strip()
            if not name:
                raise ValueError(f"C{r} da kompaniya nomi yo‘q.")
            if all(str(cell(c,r)).strip() in ("-","–","—") for c in cols):
                continue
            n,*amounts = [number(c,r) for c in cols]
            if n!=int(n):
                raise ValueError("Polis soni butun bo‘lishi kerak.")
            count += int(n)
            w.append([name,int(n),*[float((v*1000000).quantize(Decimal("0.01"))) for v in amounts]])
        if count!=number(cols[0],9) or not count:
            raise ValueError("Kunlik polislar jami mos emas yoki nol.")
        if osago:
            st.warning("OSAGO kunlik summalari Excelda yaxlitlangan bo‘lishi mumkin. Ulushlarni asl ma’lumot bilan solishtiring.")
        st.caption(("OSAGO" if osago else "KUZATUV") + f" • Kunlik ustunlar olindi. Jami {count} ta polis. Davrni tekshiring.")
        data = BytesIO()
        out.save(data)
        data.name = f.name
        data.size = len(data.getvalue())
        data.seek(0)
        return data
    finally:
        b.close()


def _move_company(current, other):
    state = st.session_state
    chosen = set(state[current])
    state[other] = [n for n in state[other] if n not in chosen]
    state.pop("tushum_results", None)


def render_tushum_tab() -> None:
    st.subheader("Отчёты Тушум (DOCX)")
    st.caption(
        "PDF/Excel необязательны по отдельности — нужен хотя бы один файл. "
        "Без файла соответствующий абзац останется из шаблона."
    )

    # MINI KALENDAR
    today = _today_tashkent()
    selected_dates = st.date_input(
        "Davrni tanlang (boshlanish va tugash sanasi):",
        value=(today, today),
        format="DD.MM.YYYY",
        help="Kalendardan oraliqni tanlang (masalan, 24-avgustdan 31-avgustgacha)",
    )

    period: str | None = None
    if isinstance(selected_dates, (list, tuple)):
        if len(selected_dates) == 2:
            period = _format_period(*selected_dates)
    else:
        period = _format_period(selected_dates, selected_dates)

    if period:
        st.caption(f"Tanlangan davr matni: **{period}**")
    else:
        st.caption(
            "⚠️ Davrning tugash sanasini ham tanlang "
            "(bir kun bo'lsa, shu sanani ikki marta bosing)."
        )

    c1, c2 = st.columns(2)
    with c1:
        kuz_pdf = st.file_uploader("KUZATUV PDF (абз. 4)", type=["pdf"], key="kuz_pdf")
        kuz_xlsx = st.file_uploader("KUZATUV Excel (абз. 5)", type=["xlsx"], key="kuz_xlsx")
    with c2:
        osa_pdf = st.file_uploader("OSAGO PDF (абз. 8)", type=["pdf"], key="osa_pdf")
        osa_xlsx = st.file_uploader("OSAGO Excel (абз. 9)", type=["xlsx"], key="osa_xlsx")

    try:
        keys = tuple(_file_key(f) if f is not None else "" for f in (kuz_xlsx,osa_xlsx,kuz_pdf,osa_pdf))
        kuz_xlsx = _daily_upload(kuz_xlsx, False)
        osa_xlsx = _daily_upload(osa_xlsx, True)
    except Exception as exc:
        st.error(f"Excelni tekshiring. {exc}")
        return

    inspector_labels = {item.label_ru: item for item in Inspector}
    selected_label = st.radio(
        "Тип отчёта",
        list(inspector_labels.keys()),
        horizontal=True,
    )
    selected_inspector = inspector_labels[selected_label]

    kuz_assign: dict[Inspector, list[str]] = {}
    osa_assign: dict[Inspector, list[str]] = {}
    kuz_names: list[str] = []
    osa_names: list[str] = []

    try:
        if kuz_xlsx is not None:
            kuz_names = _get_company_names_cached(kuz_xlsx.getvalue(), kuz_xlsx.name, "kuzatuv")
        if osa_xlsx is not None:
            osa_names = _get_company_names_cached(osa_xlsx.getvalue(), osa_xlsx.name, "osago")
    except Exception as exc:  # noqa: BLE001
        logger.exception("Excel parse failed")
        st.error(f"Не удалось прочитать Excel: {exc}")
        return

    if (kuz_xlsx and not kuz_names) or (osa_xlsx and not osa_names):
        st.error("Excelda kompaniyalar topilmadi. Fayl shaklini tekshiring.")
        return
    files = dict(kuz_pdf=kuz_pdf, osa_pdf=osa_pdf, kuz_xlsx=kuz_xlsx, osa_xlsx=osa_xlsx)
    signature = (tuple(selected_dates) if isinstance(selected_dates,(tuple,list)) else selected_dates, keys)
    state = st.session_state
    if state.get("tush_inputs") != signature:
        state["tush_inputs"] = signature
        state.pop("tushum_results", None)
        state.pop("tush_all_doc", None)
    general = next(i for i in Inspector if i not in PERSONAL_INSPECTORS)
    if kuz_names or osa_names:
        st.markdown("#### Kompaniyalarni taqsimlash")
        st.caption("Kompaniyani boshqa xodimga tanlasangiz, avvalgi xodimdan olinadi. × bilan tanlovni bekor qiling.")
        for index, source, names, assign in [(0,"kuzatuv",kuz_names,kuz_assign),(1,"osago",osa_names,osa_assign)]:
            if not names:
                continue
            if len(set(names)) != len(names):
                st.error("Takroriy kompaniya nomi bor. Excelni tekshiring.")
                return
            st.markdown("**"+source.upper()+"**")
            pair = ("tush_"+source+keys[index]+"_a","tush_"+source+keys[index]+"_b")
            for j,item in enumerate(PERSONAL_INSPECTORS):
                if pair[j] not in state:
                    defaults = default_selected_names(names,item,source=source)
                    state[pair[j]] = [n for n in defaults if n not in state.get(pair[1-j],[])]
            for j,col in enumerate(st.columns(2)):
                item = PERSONAL_INSPECTORS[j]
                assign[item] = col.multiselect(item.label_ru,names,key=pair[j],
                    on_change=_move_company,args=(pair[j],pair[1-j]))
            assign[general] = list(names)
            free = [n for n in names if not any(n in assign[i] for i in PERSONAL_INSPECTORS)]
            if free:
                st.caption("Faqat B. Xamraqulov jamisida: "+", ".join(free))

    if period and any(files.values()) and TEMPLATES_DIR.exists():
        st.markdown("**B. Xamraqulov · Barcha kompaniyalar**")
        st.caption(f"KUZATUV: {len(kuz_names)} ta • OSAGO: {len(osa_names)} ta")
        if not state.get("tush_all_doc"):
            state["tush_all_doc"] = _generate_tushum([general],period,files,
                {general:list(kuz_names)}, {general:list(osa_names)})
        for name,data in state.get("tush_all_doc") or []:
            st.download_button("B. Xamraqulov · Word faylini yuklash",data,file_name=name,
                               mime=DOCX_MIME,key="tush_general_doc")
    gen_one, gen_all = st.columns(2)
    do_one = gen_one.button("Сформировать отчёт", type="primary", use_container_width=True)
    do_all = gen_all.button(
        f"Сформировать все {len(Inspector)}", use_container_width=True
    )

    if do_one or do_all:
        st.session_state.pop("tushum_results", None)

        inspectors = list(Inspector) if do_all else [selected_inspector]
        error: str | None = None

        if period is None:
            error = "Выберите период полностью (даты начала и конца)."
        elif not any([kuz_pdf, kuz_xlsx, osa_pdf, osa_xlsx]):
            error = "Загрузите хотя бы один файл."
        elif not TEMPLATES_DIR.exists():
            error = f"Не найдена папка шаблонов: {TEMPLATES_DIR}"
        else:
            for item in inspectors:
                if item not in PERSONAL_INSPECTORS:
                    continue
                if kuz_xlsx and not kuz_assign.get(item):
                    error = f"{item.label_ru}: выберите хотя бы одну компанию KUZATUV."
                    break
                if osa_xlsx and not osa_assign.get(item):
                    error = f"{item.label_ru}: выберите хотя бы одну компанию OSAGO."
                    break

        if error:
            st.warning(error)
        else:
            results = _generate_tushum(
                inspectors,
                period,
                {
                    "kuz_pdf": kuz_pdf,
                    "kuz_xlsx": kuz_xlsx,
                    "osa_pdf": osa_pdf,
                    "osa_xlsx": osa_xlsx,
                },
                kuz_assign,
                osa_assign,
            )
            if results:
                st.session_state["tushum_results"] = {
                    "period": period,
                    "files": results,
                }

    _show_tushum_results(period)


def run() -> None:
    render_tushum_tab()


if __name__ == "__main__":
    run()
