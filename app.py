def _highlight_notes_all(df_disp, uuid, col="Примечание", color="#ffcccc"):
    """Подсветка ячеек в колонке col для всех строк (включая пустые примечания).

    Возвращает pandas Styler: ячейки, где в значении есть текст — с фоном color.
    uuid — идентификатор для data_editor, чтобы не сбрасывались правки.
    """
    if col not in df_disp.columns:
        return df_disp
    try:
        sty = df_disp.style
        sty.set_uuid(uuid)

        def _hl(v):
            return f"background-color: {color}" if isinstance(v, str) and v.strip() else ""

        try:
            sty = sty.map(_hl, subset=[col])       # pandas >= 2.1
        except AttributeError:
            sty = sty.applymap(_hl, subset=[col])  # pandas < 2.1
        return sty
    except Exception:
        return df_disp# --- ДОПОЛНИТЕЛЬНЫЕ ИМПОРТЫ ДЛЯ ОТПРАВКИ ПОЧТЫ (Добавить в начало файла) ---
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders

# --- ИМПОРТЫ ДЛЯ БЕЗОПАСНОЙ АВТОРИЗАЦИИ ---
import bcrypt
import base64

import streamlit as st
import pandas as pd
import datetime
from io import BytesIO
from replenishment import show_replenishment_page
from excel_import import (parse_excel_1c, import_invoices_to_db, import_db_export,
                          import_cars_export, classify_almaty_upload)
from database import (
    init_db, save_car_to_db, get_all_cars_from_db,
    save_invoice_to_db, get_all_invoices, get_invoices_by_filters,
    update_invoices_batch, delete_invoices_by_status,
    update_invoice_status, get_active_cars, mark_car_arrived,
    delete_car_by_id, update_car, delete_invoice_by_id,
    link_auto_to_invoices_by_rkz, link_auto_to_invoices_by_pkcb,
    get_car_invoices_count, get_invoices_for_email, get_car_invoice_doc_numbers,
    get_arrived_cars, sync_db_to_github, check_github_token,
    get_email_recipients, remember_email_recipients,
    get_car_extra_items, save_car_extra_items,
    save_car_goods_file, get_car_goods_file, delete_car_goods_file,
    get_goods_files_summary, mark_car_goods_emailed,
    sync_all_car_delays, set_car_delay_status, is_car_delayed,
    get_archive_candidates, archive_old_invoices, restore_from_archive,
    delete_archive_rows, get_archive_invoices, get_archive_stats,
    get_invoices_by_auto_id
)

# Инициализируем базу данных при старте
init_db()
# Авто, у которых плановая дата прибытия уже прошла, → счета «Задержка поставки»
sync_all_car_delays()

# --- НАСТРОЙКА СТРАНИЦЫ И СТИЛЕЙ КНОПОК ---
st.set_page_config(page_title="Система мониторинга", layout="wide")
st.title("📦 Система мониторинга статуса счетов")

# Названия кнопок переносятся на несколько строк (удобно в мобильной версии)
st.markdown(
    """
    <style>
      .stButton > button, [data-testid="stButton"] button,
      .stDownloadButton > button, [data-testid="stDownloadButton"] button {
          white-space: normal !important;
          height: auto !important;
          min-height: 2.4rem;
          line-height: 1.25;
      }
    </style>
    """,
    unsafe_allow_html=True,
)

# --- 1. ЗАЩИТА ПАРОЛЕМ (БЕЗ ХАРДКОДА: хэши в st.secrets) ---
# Пароли хранятся в st.secrets в виде bcrypt-хэшей. Сгенерировать хэш:
#   python -c "import bcrypt; print(bcrypt.hashpw('вашпароль'.encode(), bcrypt.gensalt()).decode())"

def _verify_password(password: str, password_hash: str) -> bool:
    """Проверка пароля через bcrypt."""
    if not password or not password_hash:
        return False
    try:
        return bcrypt.checkpw(password.encode("utf-8"), password_hash.encode("utf-8"))
    except (ValueError, TypeError):
        return False


def _authenticate_user(password: str) -> bool:
    """Сопоставляет пароль с хэшами в st.secrets, выставляет admin_status."""
    try:
        user_hash = st.secrets["auth"]["user_password_hash"]
        admin_hash = st.secrets["auth"]["admin_password_hash"]
    except (KeyError, FileNotFoundError):
        st.error(
            "❌ Конфигурация авторизации не найдена. "
            "В Settings → Secrets на Streamlit Cloud добавьте раздел [auth] "
            "с полями user_password_hash и admin_password_hash."
        )
        st.stop()
    if _verify_password(password, admin_hash):
        st.session_state.authenticated = True
        st.session_state.admin_status = "admin"
        return True
    if _verify_password(password, user_hash):
        st.session_state.authenticated = True
        st.session_state.admin_status = "user"
        return True
    return False


if "authenticated" not in st.session_state:
    st.session_state.authenticated = False
if "admin_status" not in st.session_state:
    st.session_state.admin_status = "guest"

if not st.session_state.authenticated:
    st.subheader("🔒 Вход в систему")
    user_password = st.text_input("Введите пароль для доступа к отчетам:", type="password")
    if st.button("Войти 🔑"):
        if _authenticate_user(user_password):
            st.rerun()
        else:
            st.error("❌ Неверный пароль! Доступ заблокирован.")
            st.stop()
    st.stop()

# --- ОПРЕДЕЛЕНИЕ АДМИН-СТАТУСА (ТОЛЬКО ЧЕРЕЗ session_state) ---
# Раньше админ определялся по ?admin=yes в URL — это позволяло любому пользователю
# дописать параметр и открыть админ-панель. Теперь используем только
# значение, выставленное при авторизации.
is_admin = st.session_state.get("admin_status") == "admin"

list_all_statuses = [
    "Создан", "В сборке", "В сборке, ожидает разрешения", "В пути",
    "Задержка поставки", "Прибыл на склад Алматы",
    "Готов к отгрузке клиенту", "Отгружено клиенту", "Отказ"
]

# --- 3. ИНИЦИАЛИЗАЦИЯ ПАМЯТИ СОСТОЯНИЯ ---
if 'current_report' not in st.session_state: st.session_state.current_report = None
if 'report_name' not in st.session_state: st.session_state.report_name = ""
if 'show_email_modal' not in st.session_state: st.session_state.show_email_modal = False

# --- 5. ИНТЕРФЕЙС ПАРАМЕТРОВ ПОИСКА + АВТО В ПУТИ (справа) ---
# Отложенная очистка полей фильтров: выполняется в начале прогона, ДО
# создания виджетов, поэтому после Enter в окошках ничего не остаётся.
if st.session_state.get("_filters_pending_clear"):
    for _k in ("client_input", "invoice_input", "advert_input"):
        st.session_state[_k] = ""
    st.session_state["_filters_pending_clear"] = False

_applied_filters = st.session_state.get("_applied_filters") or {}

col_main, col_cars = st.columns([2.35, 1])
with col_main:
    st.subheader("🔍 Параметры поиска")
    col_client, col_date = st.columns(2)

    with col_client:
        client_input = st.text_input("Фильтр по Клиенту (можно через запятую):", "",
                                     key="client_input")
        invoice_input = st.text_input("Фильтр по Номеру счета (можно через запятую):", "",
                                      key="invoice_input")
        advert_input = st.text_input("Фильтр по Рекламе (первые цифры или фамилия):", "",
                                      key="advert_input",
                                      help="Например: 0830 или Свинцова — найдёт ваши счета из файла 1С")
        _do_search = st.button("🔍 Поиск", key="btn_filters_search",
                               help="Применить фильтры и показать найденные счета")
        if _do_search:
            if client_input or invoice_input or advert_input:
                st.session_state["_applied_filters"] = {
                    "client": client_input, "invoice": invoice_input, "advert": advert_input,
                }
                st.session_state["_filters_pending_clear"] = True
            # Результат показывается сразу, без нажатия «Поиск по Клиенту»
            st.session_state["active_report_mode"] = "Поиск по Клиенту"
            st.rerun()
        # Фильтр срабатывает при нажатии Enter (или любого действия): применяется
        # и сохраняется, а окошки очищаются на следующем прогоне.
        if client_input or invoice_input or advert_input:
            st.session_state["_applied_filters"] = {
                "client": client_input, "invoice": invoice_input, "advert": advert_input,
            }
            st.session_state["_filters_pending_clear"] = True
            # Результат поиска открывается сразу (режим «Поиск по Клиенту» включается сам)
            st.session_state["active_report_mode"] = "Поиск по Клиенту"
            st.rerun()

        # Отчёт собирается по СОХРАНЁННЫМ фильтрам, а не по очищенным окошкам
        client_input = _applied_filters.get("client", "")
        invoice_input = _applied_filters.get("invoice", "")
        advert_input = _applied_filters.get("advert", "")

        if _applied_filters:
            _chips = [
                f"Клиент: «{v}»" for k, v in _applied_filters.items()
                if k == "client" and v
            ] + [
                f"№ счета: «{v}»" for k, v in _applied_filters.items()
                if k == "invoice" and v
            ] + [
                f"Реклама: «{v}»" for k, v in _applied_filters.items()
                if k == "advert" and v
            ]
            st.caption("🔍 Фильтр применён: " + " · ".join(_chips))
            if st.button("✖ Сбросить фильтры", key="btn_reset_filters"):
                st.session_state["_applied_filters"] = {}
                st.session_state["_filters_pending_clear"] = False
                st.rerun()

    with col_date:
        today_dt = datetime.date.today()
        default_start_dt = today_dt - datetime.timedelta(days=90)
        date_range = st.date_input("Период поиска (по Дате счета):", value=(default_start_dt, today_dt))
        # После переименования статуса в session_state мог остаться старый
        # вариант — убираем его, иначе фильтр молча ничего не находит.
        _sel_statuses = st.session_state.get('selected_dropdown_statuses')
        if _sel_statuses:
            _valid_sel = [s for s in _sel_statuses if s in list_all_statuses]
            if _valid_sel != _sel_statuses:
                st.session_state['selected_dropdown_statuses'] = _valid_sel
        selected_dropdown_statuses = st.multiselect("📊 Отфильтровать по статусу счетов:", list_all_statuses, key='selected_dropdown_statuses')

# Клик по авто в мини-таблице = выгрузка Excel-накладной (детали на главной не выводим)
def _car_docs_xlsx(_car_row, _car_id):
    """Excel-файл авто: краткие данные, документы и счета в авто."""
    _doc_pkcb = [d for d in str(_car_row.get("doc_number", "")).split("\n") if d.strip()]
    _doc_rkz = [d for d in str(_car_row.get("rkz_number", "")).split("\n") if d.strip()]
    _doc_linked = get_car_invoice_doc_numbers(_car_id)
    _all_docs = sorted(set(_doc_pkcb + _doc_rkz + _doc_linked))
    _inv_car = get_invoices_by_auto_id(_car_id)
    # В файле должны быть ВСЕ счета и ПкЦБ авто: добавляем счета, привязанные
    # по ПкЦБ (даже если у них не заполнен auto_id), без дубликатов.
    try:
        _all_inv = get_all_invoices()
        if not _all_inv.empty and _all_docs:
            _pkcb_s = _all_inv["pkcb"].fillna("").astype(str).str.strip()
            _doc_s = _all_inv["doc_number"].fillna("").astype(str).str.strip()
            # Счета по ПкЦБ авто И по № СЧКЗ/РКЗ из документов авто
            _mask = (_pkcb_s.isin(_all_docs) | _doc_s.isin(_all_docs)) & _all_inv["status"].isin(["В пути", "Задержка поставки", "В сборке"])
            _extra = _all_inv.loc[_mask]
            if not _extra.empty:
                _have_ids = set(_inv_car["id"].astype(int)) if (
                    not _inv_car.empty and "id" in _inv_car.columns) else set()
                _extra = _extra[~_extra["id"].astype(int).isin(_have_ids)]
                if not _extra.empty:
                    _inv_car = _extra if _inv_car.empty else pd.concat(
                        [_inv_car, _extra], ignore_index=True)
    except Exception:
        pass
    _inv_cols = {
        'doc_number': '№ документа', 'client': 'Клиент', 'warehouse': 'Склад',
        'pkcb': 'ПкЦБ', 'status': 'Статус', 'plan_arrival': 'План прибытия',
        'fact_ship_date': 'Дата отгрузки',
    }
    _inv_disp = _inv_car.rename(columns={k: v for k, v in _inv_cols.items() if k in _inv_car.columns})
    _inv_final = [c for c in _inv_cols.values() if c in _inv_disp.columns]
    if not _inv_disp.empty and _inv_final:
        for _c in _inv_final:
            _inv_disp[_c] = _inv_disp[_c].fillna("").astype(str)
        _sheet_inv = _inv_disp[_inv_final]
    else:
        _sheet_inv = pd.DataFrame(columns=[
            "№ документа", "Клиент", "Склад", "ПкЦБ", "Статус",
            "План прибытия", "Дата отгрузки",
        ])
    _buf = BytesIO()
    with pd.ExcelWriter(_buf, engine="xlsxwriter") as _writer:
        _info = pd.DataFrame({
            "Параметр": ["Авто №", "Тип", "Дата отгрузки", "Текущая локация",
                         "План прибытия", "Страна"],
            "Значение": [
                f"#{_car_id}",
                "📦 Пополнение склада (без счетов)" if int(_car_row.get("is_replenishment", 0) or 0) else "С счетами СЧКЗ",
                str(_car_row.get("dispatch_date", "") or "—"),
                str(_car_row.get("location", "") or "—"),
                str(_car_row.get("estimated_arrival", "") or "—"),
                str(_car_row.get("country", "") or "—"),
            ],
        })
        _info.to_excel(_writer, index=False, sheet_name="Авто")
        # Лист «Документы»: каждый документ авто + привязанные к нему СЧКЗ
        _doc_rows = []
        for _d in _all_docs:
            if not _inv_car.empty:
                _sub = _inv_car[
                    (_inv_car["pkcb"].fillna("").astype(str).str.strip() == _d)
                    | (_inv_car["doc_number"].fillna("").astype(str).str.strip() == _d)
                ]
            else:
                _sub = pd.DataFrame()
            _inv_list = sorted(set(_sub["doc_number"].dropna().astype(str).str.strip()) - {""}) \
                if not _sub.empty else []
            if _d in _doc_pkcb:
                _dtype = "ПкЦБ"
            elif _d in _doc_rkz:
                _dtype = "РКЗ/СЧКЗ"
            else:
                _dtype = "привязан к авто"
            _doc_rows.append({
                "№ документа": _d,
                "Тип": _dtype,
                "СЧКЗ (№ счетов)": ", ".join(_inv_list) or "—",
                "Кол-во счетов": len(_inv_list),
            })
        _docs_sheet = pd.DataFrame(_doc_rows) if _doc_rows else pd.DataFrame(
            {"№ документа": ["—"], "Тип": ["—"], "СЧКЗ (№ счетов)": ["—"], "Кол-во счетов": [0]})
        _docs_sheet.to_excel(_writer, index=False, sheet_name="Документы")
        _sheet_inv.to_excel(_writer, index=False, sheet_name="Счёта в авто")
        for _sh in _writer.sheets.values():
            _sh.set_column(0, 0, 30)
    return _buf.getvalue()

# Компонент автоскачивания: клик по галочке строки авто сразу скачивает XLS
# (CCv2 выполняется в теневом DOM самой страницы — скачивание разрешено)
_CAR_DL_COMPONENT = st.components.v2.component(
    "auto_download_xlsx",
    html="<span></span>",
    js="""
export default function (component) {
  const { data, parentElement } = component
  if (!data || !data.b64) return
  const bin = atob(data.b64)
  const arr = new Uint8Array(bin.length)
  for (let i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i)
  const url = URL.createObjectURL(new Blob([arr], { type: data.mime }))
  const a = document.createElement('a')
  a.href = url
  a.download = data.name || 'file.xlsx'
  parentElement.appendChild(a)
  a.click()
  a.remove()
  setTimeout(() => URL.revokeObjectURL(url), 10000)
}
""",
)


def _auto_download_xlsx(_data, _name, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"):
    import urllib.parse
    _CAR_DL_COMPONENT(data={
        "b64": base64.b64encode(_data).decode(),
        "mime": mime,
        "name": _name,
    })


def _export_admin_table_xlsx(edited_df, group_name, key_prefix):
    """Выгрузка таблицы вкладки админа в Excel: всё, что видно в редакторе,
    без служебных колонок «✅ Отметка» и «🗑️ Удалить»."""
    export_df = edited_df.drop(
        columns=[c for c in ('✅ Отметка', '🗑️ Удалить') if c in edited_df.columns]
    ).copy()
    if export_df.empty:
        st.warning("Таблица пуста — нечего выгружать.")
        return
    _safe_name = "".join(ch if (ch.isalnum() or ch in "-_ .()") else "_" for ch in str(group_name).replace('/', '-'))
    _sheet = _safe_name[:31]
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter") as w:
        export_df.to_excel(w, index=False, sheet_name=_sheet)
        for sh in w.sheets.values():
            sh.set_column(0, max(0, len(export_df.columns) - 1), 22)
    st.download_button(
        label="🟠 Выгрузить таблицу в Excel",
        data=buf.getvalue(),
        file_name=f"{_safe_name}_{datetime.date.today()}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=f"btn_export_{key_prefix}",
    )


# ========== ФАЙЛ «ТОВАР ПРИБЫЛ НА СКЛАД АЛМАТЫ» ==========

def goods_mime_for(filename):
    """MIME-тип XLS-файла по расширению (.xls или .xlsx)."""
    return ("application/vnd.ms-excel"
            if str(filename or "").lower().endswith(".xls")
            else "application/vnd.openxmlformats-officedocument."
                 "spreadsheetml.sheet")


def read_goods_xls_rows(content, filename):
    """Считает позиции товара в XLS «Товар прибыл на склад Алматы».

    Возвращает число непустых строк первого листа (0, если не прочиталось).
    """
    try:
        engine = "xlrd" if str(filename or "").lower().endswith(".xls") \
            else "openpyxl"
        df = pd.read_excel(BytesIO(content or b""), engine=engine)
        return int(df.dropna(how="all").shape[0])
    except Exception:
        return 0


def build_goods_email_body(car_id, arrival_date, rows_count):
    """Текст письма с файлом «Товар прибыл на склад Алматы»."""
    return (f"Добрый день!\n\n"
            f"Авто #{car_id} прибыл на склад Алматы ({arrival_date}).\n"
            f"Во вложении — «Товар прибыл на склад Алматы» "
            f"({rows_count} позиций).\n")


def send_goods_arrival_email(car_id, arrival_date, goods, notify_emails=None):
    """Отправляет файл «Товар прибыл на склад Алматы» при прибытии авто.

    Получатели — st.secrets['email']['notify_emails'] или аргумент
    notify_emails (адреса через запятую). При успехе ставит отметку
    emailed_at у файла. Возвращает True/False.
    """
    try:
        sender_email = st.secrets["email"]["sender_email"]
        sender_password = st.secrets["email"]["sender_password"]
    except (KeyError, FileNotFoundError):
        st.error("❌ Не настроены параметры почты в st.secrets (раздел [email]).")
        return False
    if not notify_emails:
        try:
            notify_emails = st.secrets["email"]["notify_emails"]
        except (KeyError, FileNotFoundError):
            st.error("❌ Не задан список адресов (st.secrets['email']['notify_emails']).")
            return False
    recipients = _split_emails(notify_emails)
    if not recipients:
        st.error("❌ Пустой список адресов для письма о товаре.")
        return False

    filename = str((goods or {}).get("filename") or
                   f"Товар_прибыл_авто_{car_id}.xlsx")
    content = (goods or {}).get("content") or b""
    rows_count = int((goods or {}).get("rows_count") or 0)

    msg = MIMEMultipart()
    msg['From'] = sender_email
    msg['To'] = ", ".join(recipients)
    msg['Subject'] = (f"Транзит — товар прибыл на склад Алматы — "
                      f"авто #{car_id} ({arrival_date})")
    msg.attach(MIMEText(build_goods_email_body(car_id, arrival_date, rows_count),
                        'plain', 'utf-8'))
    _attach_files(msg, [{"name": filename, "data": content,
                         "mime": goods_mime_for(filename)}])

    try:
        server = smtplib.SMTP_SSL("smtp.gmail.com", 465)
        server.login(sender_email, sender_password)
        server.sendmail(sender_email, recipients, msg.as_string())
        try:
            server.quit()
        except Exception:
            pass
    except Exception as e:
        st.error(f"Не удалось отправить письмо с файлом товара. Ошибка: {e}")
        return False

    try:
        mark_car_goods_emailed(car_id)
    except Exception:
        pass
    return True


def _parse_dmY_date(value):
    """Дата из строки «ДД.ММ.ГГГГ» / «ДД.ММ.ГГ» / ISO. None, если не дата."""
    if value is None:
        return None
    text = str(value).strip()
    if not text:
        return None
    for fmt in ('%d.%m.%Y', '%d.%m.%y', '%Y-%m-%d'):
        try:
            return datetime.datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def split_arrived_by_freshness(cars_df, days=14, today=None):
    """Делит прибывшие авто на «свежие» и архив (старше days дней).

    Дата прибытия — fact_arrival_date. Авто без даты считается архивным.
    Возвращает (fresh_df, old_df) — с теми же колонками, что cars_df.
    """
    today = today or datetime.date.today()
    src = cars_df if cars_df is not None else pd.DataFrame()
    fresh_rows, old_rows = [], []
    for _, c in src.iterrows():
        d = _parse_dmY_date(c.get("fact_arrival_date"))
        if d is None or (today - d).days > days:
            old_rows.append(c)
        else:
            fresh_rows.append(c)
    empty = src.iloc[0:0]
    fresh_df = pd.DataFrame(fresh_rows) if fresh_rows else empty
    old_df = pd.DataFrame(old_rows) if old_rows else empty
    return fresh_df, old_df


def build_corner_car_rows(cars_df, goods_counts):
    """Строки мини-таблицы «Авто в пути» и список задержанных авто.

    goods_counts — {car_id: количество позиций товара} из файлов
    «Товар прибыл на склад Алматы»; без файла в колонке «📦 Товары» — «—».
    Возвращает (rows, delayed_ids).
    """
    rows, delayed = [], []
    for _, r in (cars_df if cars_df is not None else pd.DataFrame()).iterrows():
        repl = " 📦" if int(r.get("is_replenishment", 0) or 0) else ""
        if is_car_delayed(r):
            delayed.append(int(r["id"]))
        try:
            cid = int(r["id"])
        except (TypeError, ValueError):
            cid = None
        goods = goods_counts.get(cid) if cid is not None else None
        rows.append({
            "Авто": f"#{int(r['id'])}{repl}",
            "🌐": str(r.get("country", "") or "") or "—",
            "📍": str(r.get("location", "") or "") or "—",
            "📅": str(r.get("estimated_arrival", "") or "") or "—",
            "📦 Товары": goods if goods is not None else "—",
        })
    return rows, delayed


with col_cars:
    st.markdown("#### 🚛 Авто в пути")
    _cars_df = get_active_cars()
    if _cars_df.empty:
        st.caption("📭 Нет активных авто.")
    else:
        # Кол-во позиций товара по файлам «Товар прибыл на склад Алматы»
        _goods_counts = {}
        try:
            _goods_summ = get_goods_files_summary()
            if not _goods_summ.empty:
                _goods_counts = {
                    int(_r["car_id"]): int(_r["rows_count"] or 0)
                    for _, _r in _goods_summ.iterrows()
                }
        except Exception:
            _goods_counts = {}
        _car_rows, _delayed_cars = build_corner_car_rows(_cars_df, _goods_counts)
        _car_disp = pd.DataFrame(_car_rows)
        # Версия ключа: после скачивания меняется — галочка сбрасывается
        _cars_key = f"cars_corner_df_{st.session_state.get('_cars_df_v', 0)}"
        _car_event = st.dataframe(
            _car_disp, hide_index=True, use_container_width=True,
            on_select="rerun", selection_mode="single-row", key=_cars_key,
            column_config={
                "Авто": st.column_config.TextColumn(width="small", help="Отметьте строку галочкой — скачается файл «Товар прибыл на склад Алматы» (если загружен) или Excel со всеми счетами и ПкЦБ. 📦 = пополнение склада (ПкЦБ без счетов)"),
                "🌐": st.column_config.TextColumn(width="small", help="Страна"),
                "📍": st.column_config.TextColumn(width="small", help="Текущая локация"),
                "📅": st.column_config.TextColumn(width="small", help="Плановая дата прибытия в Алматы"),
                "📦 Товары": st.column_config.TextColumn(width="small", help="Позиций товара в файле «Товар прибыл на склад Алматы» («—» = файл не загружен). Скачивание — галочкой строки"),
            }
        )
        if _delayed_cars:
            st.warning("⚠️ Задержка поставки: " + ", ".join(
                f"Авто #{cid}" for cid in _delayed_cars))

        # Нажатие по авто внутри таблицы (галочка строки) = скачивание XLS:
        # файла «Товар прибыл на склад Алматы», если он загружен,
        # иначе — Excel с документами авто
        st.caption("☑ Нажмите галочку у авто — скачается «Товар прибыл на склад Алматы» "
                   "(если загружен) или Excel с документами:")
        if _car_event.selection.rows:
            try:
                _sel_row = int(_car_event.selection.rows[0])
                _r = _cars_df.iloc[_sel_row]
                _cid = int(_r["id"])
                _goods_file = get_car_goods_file(_cid)
                if _goods_file is not None:
                    _dl_data = _goods_file["content"] or b""
                    _dl_name = _goods_file["filename"] or f"Товар_прибыл_авто_{_cid}.xlsx"
                    _dl_mime = goods_mime_for(_dl_name)
                else:
                    _dl_data = _car_docs_xlsx(_r, _cid)
                    _dl_name = f"Авто_{_cid}_документы_{datetime.date.today()}.xlsx"
                    _dl_mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                st.session_state["_cars_dl"] = {"data": _dl_data, "name": _dl_name, "mime": _dl_mime}
                # Мгновенное скачивание через компонент. БЕЗ st.rerun() здесь:
                # мгновенный перегон уничтожал компонент до запуска скачивания
                # в браузере — файл не скачивался.
                _auto_download_xlsx(_dl_data, _dl_name, mime=_dl_mime)
                # Сброс галочки: новый ключ таблицы применится на следующем прогоне
                st.session_state["_cars_df_v"] = st.session_state.get("_cars_df_v", 0) + 1
            except Exception as _e:
                st.error(f"Не удалось подготовить файл: {_e}")

        # Резервная кнопка скачивания: остается видимой, пока файл не скачан
        _dl_pending = st.session_state.get("_cars_dl")
        if _dl_pending:
            if st.download_button(
                f"⬇️ Скачать {_dl_pending['name']}",
                data=_dl_pending["data"],
                file_name=_dl_pending["name"],
                mime=_dl_pending.get("mime") or "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"car_dl_btn_{st.session_state.get('_cars_df_v', 0)}",
            ):
                st.session_state.pop("_cars_dl", None)

db_all_invoices = get_all_invoices()
total_rows = len(db_all_invoices)
st.write(f"📊 Всего счетов в базе: {total_rows}")

if isinstance(date_range, (list, tuple)) and len(date_range) == 2:
    start_filter, end_filter = date_range[0], date_range[1]
elif isinstance(date_range, (list, tuple)) and len(date_range) == 1:
    start_filter, end_filter = date_range[0], today_dt
else:
    start_filter, end_filter = default_start_dt, today_dt

# --- 6. УНИВЕРСАЛЬНАЯ ФУНКЦИЯ СБОРКИ И СТРОГОЙ ФИЛЬТРАЦИИ ---
def _highlight_notes(df_disp, uuid, col="Примечание", color="#ffcccc"):
    """Подсветка заполненных примечаний бледно-красным — для наглядности.

    Возвращает pandas Styler (ячейки колонки col с непустым текстом —
    с фоном color) или исходный DataFrame, если стиль построить нельзя.
    uuid — стабильный идентификатор: без него data_editor со Styler
    сбрасывает правки между перегонами.
    """
    if col not in df_disp.columns:
        return df_disp
    try:
        sty = df_disp.style
        sty.set_uuid(uuid)

        def _hl(v):
            return f"background-color: {color}" if isinstance(v, str) and v.strip() else ""

        try:
            sty = sty.map(_hl, subset=[col])       # pandas >= 2.1
        except AttributeError:
            sty = sty.applymap(_hl, subset=[col])  # pandas < 2.1
        return sty
    except Exception:
        return df_disp


def build_report(required_columns, status_list=None, source_sheet_list=None, warehouse_list=None,
                 filter_by_invoice=True, invoice_text="", client_text="",
                 start_dt=None, end_dt=None, sort_by=None, sort_ascending=True,
                 advert_text="", include_archive=False):
    df_all = get_all_invoices()
    if include_archive:
        # В поиск включаем и архивированные счета (только «Отгружено клиенту»/«Отказ»),
        # с отметкой об архиве — находятся по тем же фильтрам.
        df_arch = get_archive_invoices()
        if not df_arch.empty:
            df_arch = df_arch[df_arch['status'].isin(["Отгружено клиенту", "Отказ"])].copy()
        if not df_arch.empty:
            if not df_all.empty:
                df_all = df_all.copy()
                df_all['_is_archive'] = False
                df_arch['_is_archive'] = True
                df_all = pd.concat([df_all, df_arch], ignore_index=True)
            else:
                df_arch['_is_archive'] = True
                df_all = df_arch
    if df_all.empty:
        return pd.DataFrame()

    if status_list:
        df_all = df_all[df_all['status'].isin(status_list)]

    if source_sheet_list and 'source_sheet' in df_all.columns:
        df_all = df_all[df_all['source_sheet'].isin(source_sheet_list)]

    dropdown_statuses = st.session_state.get('selected_dropdown_statuses', [])
    if dropdown_statuses and 'status' in df_all.columns:
        df_all = df_all[df_all['status'].isin(dropdown_statuses)]

    if warehouse_list:
        df_all = df_all[df_all['warehouse'].isin(warehouse_list)]

    is_invoice_empty = not invoice_text or not str(invoice_text).strip()

    if 'invoice_date' in df_all.columns and is_invoice_empty:
        df_all['_tmp_date'] = pd.to_datetime(df_all['invoice_date'], format='%d.%m.%Y', errors='coerce')
        mask_na = df_all['_tmp_date'].isna()
        df_all.loc[mask_na, '_tmp_date'] = pd.to_datetime(df_all.loc[mask_na, 'invoice_date'], format='%d.%m.%y', errors='coerce')
        mask_na2 = df_all['_tmp_date'].isna()
        df_all.loc[mask_na2, '_tmp_date'] = pd.to_datetime(df_all.loc[mask_na2, 'invoice_date'], format='%Y-%m-%d', errors='coerce')
        if start_dt is not None and end_dt is not None and not pd.isna(start_dt) and not pd.isna(end_dt):
            start_ts = pd.Timestamp(start_dt)
            end_ts = pd.Timestamp(end_dt)
            df_all = df_all[(df_all['_tmp_date'] >= start_ts) & (df_all['_tmp_date'] <= end_ts)]
        df_all.drop(columns=['_tmp_date'], inplace=True, errors='ignore')

    if filter_by_invoice and invoice_text:
        search_invoices = [inv.strip().lower() for inv in invoice_text.split(',') if inv.strip()]
        if search_invoices and 'doc_number' in df_all.columns:
            clean_series = df_all['doc_number'].fillna("").astype(str).str.lower().str.strip()
            df_all = df_all[clean_series.apply(lambda x: any(inv in x for inv in search_invoices))]

    if client_text and 'client' in df_all.columns:
        clean_text = lambda v: str(v).lower().replace(" ", "").replace(".", "").replace(",", "").replace('"', '').replace("'", "")
        search_words = [clean_text(w) for w in client_text.split(",") if w.strip()]
        if search_words:
            client_mask = df_all['client'].apply(lambda x: any(word in clean_text(x) for word in search_words))
            df_all = df_all[client_mask]

    # Фильтр по Рекламе: достаточно ввести первые цифры (например, 0830) или фамилию
    if advert_text and 'advert' in df_all.columns:
        adv_words = [w.strip().lower() for w in advert_text.split(",") if w.strip()]
        if adv_words:
            adv_mask = df_all['advert'].fillna("").astype(str).str.lower().apply(
                lambda x: any(word in x for word in adv_words)
            )
            df_all = df_all[adv_mask]

    rename = {
        'doc_number': '№ счета', 'invoice_date': 'Дата счета', 'client': 'Клиент',
        'warehouse': 'Склад', 'pkcb': 'ПкЦБ', 'status': 'Статус',
        'plan_ship_date': 'Плановая дата отгрузки', 'fact_ship_date': 'Дата отгрузки (факт)',
        'plan_arrival': 'Плановая дата прибытия', 'fact_arrival': 'Прибыл (факт)',
        'transit_days': 'Транзит (дней)', 'perm_send_date': 'Дата отправки на разрешение',
        'rated_date': 'Расценен',
        'note': 'Примечание', 'final_trip_name': 'Рейс', 'final_trip_date': 'Дата рейса',
        'delivery_date_to_client': 'Дата отгрузки клиенту', 'reject_date': 'Дата отказа',
        'advert': 'Реклама',
    }
    df_all = df_all.rename(columns={k: v for k, v in rename.items() if k in df_all.columns})

    if '_is_archive' in df_all.columns:
        df_all['Архив'] = df_all['_is_archive'].map(lambda v: '🗄️ архив' if v else '')
        df_all.drop(columns=['_is_archive'], inplace=True)

    if sort_by and sort_by in df_all.columns and not df_all.empty:
        df_all['_sort_key'] = pd.to_datetime(df_all[sort_by], format='%d.%m.%Y', errors='coerce')
        mask_na = df_all['_sort_key'].isna()
        df_all.loc[mask_na, '_sort_key'] = pd.to_datetime(df_all.loc[mask_na, sort_by], format='%d.%m.%y', errors='coerce')
        mask_na2 = df_all['_sort_key'].isna()
        df_all.loc[mask_na2, '_sort_key'] = pd.to_datetime(df_all.loc[mask_na2, sort_by], errors='coerce')
        df_all = df_all.sort_values('_sort_key', ascending=sort_ascending, na_position='last')
        df_all.drop(columns=['_sort_key'], inplace=True)

    final_cols = [c for c in required_columns if c in df_all.columns]
    if 'Архив' in df_all.columns and 'Архив' not in final_cols:
        final_cols.append('Архив')
    return df_all[final_cols].reset_index(drop=True) if not df_all.empty else pd.DataFrame()

# --- ФУНКЦИЯ ДЛЯ ФИЛЬТРАЦИИ И ОТПРАВКИ СВОДКИ НА EMAIL ---
def send_today_report_email(recipient_emails):
    try:
        sender_email = st.secrets["email"]["sender_email"]
        sender_password = st.secrets["email"]["sender_password"]
    except (KeyError, FileNotFoundError):
        st.error("❌ Не настроены параметры почты в st.secrets (раздел [email]).")
        return False

    today_str_1 = datetime.date.today().strftime('%d.%m.%Y')
    today_str_2 = datetime.date.today().strftime('%Y-%m-%d')

    df_all = get_all_invoices()
    if df_all.empty:
        st.warning("Нет данных в базе. Письмо не отправлено.")
        return False

    mask = df_all.astype(str).apply(
        lambda row: row.str.contains(today_str_1, na=False) | row.str.contains(today_str_2, na=False),
        axis=1
    ).any(axis=1)
    df_today = df_all[mask]

    if df_today.empty:
        st.warning("За сегодняшнее число записей не найдено. Письмо не отправлено.")
        return False

    excel_buffer = BytesIO()
    with pd.ExcelWriter(excel_buffer, engine='xlsxwriter') as writer:
        df_today.to_excel(writer, index=False, sheet_name='Сводка_Сегодня')
    excel_data = excel_buffer.getvalue()

    today_formatted = datetime.date.today().strftime('%d.%m.%Y')
    msg = MIMEMultipart()
    msg['From'] = sender_email
    msg['To'] = recipient_emails
    msg['Subject'] = f"Мониторинг счетов — Сводка за {today_formatted}"

    # Запоминаем адресатов для выпадающего списка в следующий раз
    try:
        remember_email_recipients(recipient_emails)
    except Exception:
        pass

    body = f"""Добрый день!

Информируем Вас о смене статуса транзитных счетов на сегодня ({today_formatted}).
Файл во вложении.
"""
    msg.attach(MIMEText(body, 'plain', 'utf-8'))

    filename = f"Svodka_tranzitnyh_schetov_{today_formatted}.xlsx"
    part = MIMEBase('application', 'vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    part.set_payload(excel_data)
    encoders.encode_base64(part)
    part.add_header('Content-Disposition', 'attachment', filename=filename)
    msg.attach(part)

    try:
        smtp_server = "smtp.gmail.com"
        smtp_port = 465
        if int(smtp_port) == 465:
            server = smtplib.SMTP_SSL(smtp_server, int(smtp_port))
        else:
            server = smtplib.SMTP(smtp_server, int(smtp_port))
            server.starttls()
        server.login(sender_email, sender_password)
        recipients_list = [email.strip() for email in recipient_emails.split(',') if email.strip()]
        server.sendmail(sender_email, recipients_list, msg.as_string())
        server.quit()
        return True
    except Exception as e:
        st.error(f"Не удалось отправить письмо. Ошибка: {e}")
        return False


STATUS_EMAIL_XLS_COLUMNS = [
    "№ счета", "Дата счета", "Клиент", "Склад", "Статус",
    "Дата прибытия / расценки", "№ ПкЦБ",
]


def build_status_email_xls(df, status, status_label=None):
    """Excel-вложение письма о прибытии/расценке.

    Колонки: № счета, дата счета, клиент, склад, статус,
    дата прибытия или расценки, номер ПкЦБ.
    """
    status_label = status_label or (
        "Прибыл на склад Алматы" if "Прибыл" in status
        else "Готов к отгрузке клиенту")

    def _cell(row, key):
        v = row.get(key)
        if v is None:
            return ""
        try:
            if pd.isna(v):
                return ""
        except (TypeError, ValueError):
            pass
        return str(v).strip()

    is_arrival = "Прибыл" in status
    rows = []
    for _, r in df.iterrows():
        if is_arrival:
            date_val = _cell(r, "fact_arrival") or _cell(r, "rated_date")
        else:
            date_val = _cell(r, "rated_date") or _cell(r, "fact_arrival")
        rows.append({
            "№ счета": _cell(r, "doc_number"),
            "Дата счета": _cell(r, "invoice_date"),
            "Клиент": _cell(r, "client"),
            "Склад": _cell(r, "warehouse"),
            "Статус": _cell(r, "status") or status_label,
            "Дата прибытия / расценки": date_val,
            "№ ПкЦБ": _cell(r, "pkcb"),
        })
    xls_df = pd.DataFrame(rows, columns=STATUS_EMAIL_XLS_COLUMNS)
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        xls_df.to_excel(writer, index=False, sheet_name=str(status_label)[:31])
    return buffer.getvalue()


def _email_cell(value):
    """Текст для письма: None/NaN → «-», иначе строка без лишних пробелов."""
    if value is None:
        return "-"
    try:
        if pd.isna(value):
            return "-"
    except (TypeError, ValueError):
        pass
    text = str(value).strip()
    return text or "-"


def build_status_email_rows_text(df):
    """Список счетов в письме: № счета, клиент и ПкЦБ."""
    lines = []
    for _, r in df.iterrows():
        lines.append(
            f"  • № счета: {_email_cell(r.get('doc_number'))} "
            f"| Клиент: {_email_cell(r.get('client'))} "
            f"| ПкЦБ: {_email_cell(r.get('pkcb'))}"
        )
    return "\n".join(lines) + ("\n" if lines else "")


def build_pkcb_in_auto_text(auto_ids, cars_rows):
    """Документы ПкЦБ авто — как в карточке авто, слова-пометки сохраняются.

    cars_rows — строки get_all_cars_from_db():
    (id, dispatch_date, country, location, doc_number, ...).
    """
    text = ""
    for aid in auto_ids or []:
        try:
            aid_int = int(aid)
        except (TypeError, ValueError):
            continue
        car_row = next(
            (c for c in (cars_rows or []) if int(c[0]) == aid_int), None)
        if car_row is None:
            continue
        docs = [d.strip() for d in str(car_row[4] or "").split("\n") if d.strip()]
        text += "".join(f"  • {d}\n" for d in docs)
    return text


def send_status_email(status, recipient_emails, invoices_df=None):
    """
    Email-рассылка по счетам определённого статуса.
    Используется для «Прибыл на склад Алматы» и «Готов к отгрузке клиенту».
    Список адресов берётся из st.secrets['email']['notify_emails'] (если есть)
    или из аргумента recipient_emails.
    Если передан invoices_df — письмо и файл строятся только по этим счетам
    (например, счета одного авто), и выгружаются только «№ счета» и «ПкЦБ».
    """
    try:
        sender_email = st.secrets["email"]["sender_email"]
        sender_password = st.secrets["email"]["sender_password"]
    except (KeyError, FileNotFoundError):
        st.error("❌ Не настроены параметры почты в st.secrets (раздел [email]).")
        return False

    # Список адресов: приоритет из аргумента, затем из secrets
    if not recipient_emails:
        try:
            recipient_emails = st.secrets["email"]["notify_emails"]
        except (KeyError, FileNotFoundError):
            st.error("❌ Не задан список адресов для рассылки (st.secrets['email']['notify_emails']).")
            return False

    # Запоминаем адресатов для выпадающего списка в следующий раз
    try:
        remember_email_recipients(recipient_emails)
    except Exception:
        pass

    # Счета: либо переданный список (одно авто), либо все счета со статусом
    if invoices_df is None:
        df = get_invoices_for_email(status)
    else:
        df = invoices_df.copy()
    if df.empty:
        st.warning("Нет счетов для отправки по выбранному авто/статусу.")
        return False

    today_formatted = datetime.date.today().strftime('%d.%m.%Y')
    status_label = "Прибыл на склад Алматы" if "Прибыл" in status else "Готов к отгрузке клиенту"

    # Формируем тело письма: № счета, клиент и ПкЦБ
    rows_text = build_status_email_rows_text(df)

    # Данные ПкЦБ в авто: документы авто из auto_in_transit (по auto_id счетов)
    pkcb_in_auto_text = ""
    try:
        _aid_series = df.get("auto_id")
        if _aid_series is not None:
            _auto_ids = sorted({int(a) for a in pd.to_numeric(_aid_series, errors="coerce").dropna().unique()})
        else:
            _auto_ids = []
    except Exception:
        _auto_ids = []
    if _auto_ids:
        try:
            # get_all_cars_from_db() возвращает кортежи: (id, dispatch_date, country,
            # location, doc_number, rkz_number, estimated_arrival, fact_arrival_date, is_arrived)
            pkcb_in_auto_text = build_pkcb_in_auto_text(
                _auto_ids, get_all_cars_from_db())
        except Exception:
            pkcb_in_auto_text = ""

    msg = MIMEMultipart()
    msg['From'] = sender_email
    msg['To'] = recipient_emails
    msg['Subject'] = f"Транзит — {status_label} ({len(df)} шт.) — {today_formatted}"

    body = f"""Добрый день!

Информируем о счетах со статусом «{status_label}» на {today_formatted}.
Всего счетов: {len(df)}.

Список:
{rows_text}
"""
    if pkcb_in_auto_text:
        body += f"""
ПкЦБ в авто:
{pkcb_in_auto_text}"""
    body += """
С уважением,
Система мониторинга транзита.
"""
    msg.attach(MIMEText(body, 'plain', 'utf-8'))

    # Прикрепляем Excel-вложение: счёт, дата, клиент, склад, статус,
    # дата прибытия/расценки и номер ПкЦБ.
    xls_bytes = build_status_email_xls(df, status, status_label)
    part = MIMEBase('application', 'vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    part.set_payload(xls_bytes)
    encoders.encode_base64(part)
    part.add_header('Content-Disposition', 'attachment',
                    filename=f"{status_label}_{today_formatted}.xlsx".replace(' ', '_'))
    msg.attach(part)

    try:
        smtp_server = "smtp.gmail.com"
        smtp_port = 465
        if int(smtp_port) == 465:
            server = smtplib.SMTP_SSL(smtp_server, int(smtp_port))
        else:
            server = smtplib.SMTP(smtp_server, int(smtp_port))
            server.starttls()
        server.login(sender_email, sender_password)
        recipients_list = [e.strip() for e in str(recipient_emails).split(',') if e.strip()]
        server.sendmail(sender_email, recipients_list, msg.as_string())
        server.quit()
        return True
    except Exception as e:
        st.error(f"Не удалось отправить письмо. Ошибка: {e}")
        return False


# --- ИНФОРМАЦИОННОЕ ПИСЬМО: ПЕРЕДАННЫЙ ТОВАР / ДОКУМЕНТЫ ---

def _is_valid_email(value):
    """Простая проверка адреса: есть текст до @, домен и точка в домене."""
    s = str(value or "").strip()
    if s.count("@") != 1:
        return False
    local, domain = s.split("@")
    return bool(local) and "." in domain and not domain.startswith(".") \
        and not domain.endswith(".") and " " not in s


def _split_emails(value):
    """Разбивает строку с адресами: «a@b.ru, c@d.ru; e@f.ru» → список адресов."""
    raw = str(value or "").replace(";", ",").replace("\n", ",")
    result = []
    for chunk in raw.split(","):
        for part in chunk.split():
            part = part.strip()
            if part:
                result.append(part)
    return result


def group_extra_items_by_recipients(items):
    """Группирует пункты переданного товара по наборам адресатов.

    items — список {'item': ..., 'email': ...} (как в таблице авто).
    В поле email можно указать несколько адресов через запятую, точку
    с запятой или пробел: на все адреса строки уйдёт ОДНО письмо.
    Строки с одинаковым набором адресов объединяются — пункты складываются.

    Возвращает (grouped, invalid):
      grouped — {key: {'emails': [адреса], 'items': [пункты]}}
      invalid — строки без пункта или с пустым/некорректным e-mail.
    """
    grouped = {}
    invalid = []
    for it in items or []:
        item = str(it.get("item") or "").strip() if isinstance(it, dict) else ""
        raw_emails = str(it.get("email") or "").strip() if isinstance(it, dict) else ""
        addresses = []
        seen = set()
        invalid_before = len(invalid)
        for email in _split_emails(raw_emails):
            if not _is_valid_email(email):
                invalid.append({"item": item, "email": email})
                continue
            key = email.lower()
            if key in seen:
                continue
            seen.add(key)
            addresses.append(email)
        if not item or not addresses:
            # Строка без пункта или без валидного адреса: сообщаем один раз,
            # если ошибка ещё не была записана выше.
            if len(invalid) == invalid_before:
                invalid.append({"item": item, "email": raw_emails})
            continue
        set_key = tuple(sorted(a.lower() for a in addresses))
        group = grouped.setdefault(set_key, {"emails": addresses, "items": []})
        if item not in group["items"]:
            group["items"].append(item)
    return grouped, invalid


def build_extra_items_email_body(items, date_str=None):
    """Текст письма о прибытии авто с переданными пунктами."""
    date_str = date_str or datetime.date.today().strftime('%d.%m.%Y')
    lines = "\n".join(f"  • {i}" for i in items)
    return (f"Добрый день!\n\n"
            f"Информируем о прибытии авто сегодня ({date_str}).\n"
            f"Для Вас дополнительно передали:\n{lines}\n")


OSP_KZ_EMAIL = "osp_kz@tools.by"


def _osp_copy_list(to_emails):
    """Адреса для копии osp_kz@tools.by (если его нет среди получателей)."""
    normalized = {str(e).strip().lower() for e in (to_emails or [])}
    if OSP_KZ_EMAIL.lower() in normalized:
        return []
    return [OSP_KZ_EMAIL]


def _attach_files(msg, attachments):
    """Прикрепляет файлы [{'name', 'data', 'mime'}] к письму."""
    for att in attachments or []:
        data = att.get("data") or b""
        filename = att.get("name") or "file"
        mime = str(att.get("mime") or "application/octet-stream")
        maintype, _, subtype = mime.partition("/")
        part = MIMEBase(maintype or "application", subtype or "octet-stream")
        part.set_payload(data)
        encoders.encode_base64(part)
        part.add_header("Content-Disposition", "attachment", filename=filename)
        msg.attach(part)


def send_extra_items_email(car_id, items, attachments=None):
    """Отправляет информационные письма о прибытии авто.

    Одно письмо на каждый набор адресатов: все адреса строки идут в To,
    пункты объединяются по набору адресов. Копия — osp_kz@tools.by.
    attachments — список {'name', 'data', 'mime'} (pdf/jpg и т.п.).
    Возвращает {'sent': int, 'failed': [адреса], 'invalid': [строки]}.
    """
    result = {"sent": 0, "failed": [], "invalid": []}
    grouped, invalid = group_extra_items_by_recipients(items)
    result["invalid"] = invalid
    if not grouped:
        return result

    try:
        sender_email = st.secrets["email"]["sender_email"]
        sender_password = st.secrets["email"]["sender_password"]
    except (KeyError, FileNotFoundError):
        st.error("❌ Не настроены параметры почты в st.secrets (раздел [email]).")
        result["failed"] = [", ".join(d["emails"]) for d in grouped.values()]
        return result

    date_str = datetime.date.today().strftime('%d.%m.%Y')

    try:
        server = smtplib.SMTP_SSL("smtp.gmail.com", 465)
        server.login(sender_email, sender_password)
    except Exception as e:
        st.error(f"Не удалось подключиться к почтовому серверу. Ошибка: {e}")
        result["failed"] = [", ".join(d["emails"]) for d in grouped.values()]
        return result

    for data in grouped.values():
        to_list = list(data["emails"])
        cc_list = _osp_copy_list(to_list)
        msg = MIMEMultipart()
        msg['From'] = sender_email
        msg['To'] = ", ".join(to_list)
        if cc_list:
            msg['Cc'] = ", ".join(cc_list)
        msg['Subject'] = f"Транзит — прибытие авто #{car_id} — {date_str}"
        msg.attach(MIMEText(build_extra_items_email_body(data["items"], date_str),
                           'plain', 'utf-8'))
        _attach_files(msg, attachments)
        try:
            server.sendmail(sender_email, to_list + cc_list, msg.as_string())
            result["sent"] += 1
        except Exception:
            result["failed"].append(", ".join(to_list))

    try:
        server.quit()
    except Exception:
        pass

    try:
        remember_email_recipients(
            ", ".join(e for d in grouped.values() for e in d["emails"]))
    except Exception:
        pass

    return result


# --- ФУНКЦИЯ ПРОСМОТРА АРХИВА (ДОСТУПНА ВСЕМ ПОЛЬЗОВАТЕЛЯМ) ---
def show_archive_browser(allow_actions=False):
    """
    Просмотр архива «Отгружено клиенту» / «Отказ».
    allow_actions=False — только поиск и выгрузка (обычный пользователь).
    Действия (восстановление/удаление) есть только в админ-вкладке «Архив».
    """
    st.markdown("### 🗄️ Архив отгруженных счетов и отказов")
    st.caption("Счета со статусами «Отгружено клиенту» и «Отказ» после архивации хранятся здесь. "
               "Поиск, фильтр по статусу и выгрузка в Excel.")

    br_col1, br_col2 = st.columns(2)
    with br_col1:
        br_search = st.text_input("🔍 № счета или клиент (можно часть слова):", key="br_search")
    with br_col2:
        br_status = st.multiselect("Статус:", ["Отгружено клиенту", "Отказ"], key="br_status")

    br_df = get_archive_invoices(search=br_search, status_filter=br_status or None)

    st.write(f"🗂️ Найдено записей: **{len(br_df)}**")

    if br_df.empty:
        st.info("📭 В архиве ничего не найдено по заданным фильтрам.")
        return

    br_rename = {
        "id": "ID", "doc_number": "№ счета", "invoice_date": "Дата счета",
        "client": "Клиент", "warehouse": "Склад", "pkcb": "ПкЦБ", "status": "Статус",
        "delivery_date_to_client": "Дата отгрузки клиенту",
        "reject_date": "Дата отказа",
        "final_trip_name": "Рейс (отгрузка)", "final_trip_date": "Дата рейса",
        "archived_at": "Архивирован",
        "advert": "Реклама",
    }
    br_disp = br_df.copy()
    br_disp["archived_at"] = pd.to_datetime(br_disp["archived_at"], errors="coerce").dt.strftime("%d.%m.%Y")
    br_disp = br_disp.rename(columns={k: v for k, v in br_rename.items() if k in br_disp.columns})
    for _c in ["№ счета", "Дата счета", "Клиент", "Склад", "ПкЦБ", "Статус",
               "Дата отгрузки клиенту", "Дата отказа", "Рейс (отгрузка)",
               "Дата рейса", "Реклама", "Архивирован"]:
        if _c in br_disp.columns:
            br_disp[_c] = br_disp[_c].fillna("").astype(str)

    br_cols = [c for c in ["ID", "№ счета", "Дата счета", "Клиент", "Склад", "ПкЦБ", "Статус", "Реклама",
                            "Дата отгрузки клиенту", "Дата отказа", "Рейс (отгрузка)",
                            "Дата рейса", "Архивирован"] if c in br_disp.columns]
    st.dataframe(br_disp[br_cols], use_container_width=True, hide_index=True)

    br_output = BytesIO()
    with pd.ExcelWriter(br_output, engine="xlsxwriter") as br_writer:
        br_disp[br_cols].to_excel(br_writer, index=False, sheet_name="Архив")
    st.download_button(
        label="🟠 Выгрузить архив в Excel",
        data=br_output.getvalue(),
        file_name=f"Архив_счетов_{datetime.date.today()}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="btn_br_excel"
    )


# --- 7. ПАНЕЛЬ С КНОПКАМИ ОТЧЕТОВ ---
st.subheader("📋 Формирование отчетов")

if is_admin:
    c1, c2, c3_asm, c4_ship, c5_arr, c6_auto, c7_alm, c8b_urgent, c8_ar, c9_admin, c10_note = st.columns(11)
else:
    c1, c2, c3_asm, c4_ship, c5_arr, c6_auto, c7_alm, c8b_urgent, c8_ar = st.columns(9)

if "active_report_mode" not in st.session_state:
    st.session_state.active_report_mode = "Поиск по Клиенту"

with c1:
    if st.button("🔵 Поиск по Клиенту"):
        st.session_state.active_report_mode = "Поиск по Клиенту"
        st.rerun()
with c2:
    if st.button("📄 Разрешения"):
        st.session_state.active_report_mode = "Разрешения"
        st.rerun()
with c3_asm:
    if st.button("🔧 В сборке"):
        st.session_state.active_report_mode = "В сборке"
        st.rerun()
with c4_ship:
    if st.button("🚚 Отгружено"):
        st.session_state.active_report_mode = "Отгружено"
        st.rerun()
with c5_arr:
    if st.button("🏢 Прибытие"):
        st.session_state.active_report_mode = "Прибытие"
        st.rerun()
with c6_auto:
    if st.button("🚀 Авто"):
        st.session_state.active_report_mode = "Авто в пути"
        st.rerun()
with c7_alm:
    if st.button("🚛 Отгрузки Алматы"):
        st.session_state.active_report_mode = "Отгрузки Алматы"
        st.rerun()
with c8b_urgent:
    if st.button("❗ Срочно отгрузить"):
        st.session_state.active_report_mode = "Срочно отгрузить"
        st.rerun()
with c8_ar:
    if st.button("🗄️ Архив"):
        st.session_state.active_report_mode = "Архив"
        st.rerun()

if is_admin:
    with c9_admin:
        if st.button("⚙️ Админ-панель"):
            st.session_state.active_report_mode = "Админ-панель"
            st.rerun()
    with c10_note:
        if st.button("📝 Примечание"):
            st.session_state.active_report_mode = "Примечание"
            st.rerun()

# --- 8. ВЫВОД РЕЗУЛЬТАТОВ ---
cols_all = ['№ счета', 'Дата счета', 'Клиент', 'ПкЦБ', 'Реклама', 'Дата отгрузки (факт)', 'Плановая дата прибытия', 'Прибыл (факт)', 'Статус']
cols_no_finance = ['№ счета', 'Дата счета', 'Клиент', 'ПкЦБ', 'Реклама', 'Плановая дата отгрузки', 'Плановая дата прибытия', 'Статус']

current_mode = st.session_state.get("active_report_mode", "Поиск по Клиенту")

if current_mode == "Архив":
    show_archive_browser()
    st.stop()

# ==================== ПРИМЕЧАНИЯ (просмотр + редактирование + выгрузка) ====================
# Поиск идёт по ВСЕМ счетам базы — и с примечанием, и без. Без поиска таблица
# показывает только счета с примечанием. Найденному счёту без примечания можно
# сразу вписать примечание и сохранить его в БД (с автосинхронизацией в GitHub).
if current_mode == "Примечание" and is_admin:
    st.subheader("📝 Примечания к счетам")
    st.caption("Поиск по номеру счёта или клиенту ищет среди всех счетов — и с примечанием, и без. "
               "Без поиска показываются только счета, у которых примечание уже есть.")

    def _note_text(v):
        """None / NaN / пробелы -> '', иначе строка без крайних пробелов."""
        if v is None:
            return ""
        try:
            if pd.isna(v):
                return ""
        except Exception:
            pass
        return str(v).strip()

    def _norm_q(v):
        """Нормализация для поиска: без регистра, пробелов и разделителей."""
        s = str(v).lower()
        return "".join(ch for ch in s if ch not in " \t-–—_/\\.,")

    notes_df = get_invoices_by_filters()
    if "note" in notes_df.columns:
        notes_df["_has_note"] = notes_df["note"].apply(lambda v: _note_text(v) != "")
    else:
        notes_df["_has_note"] = False

    n_search = st.text_input("🔍 № счета или клиент:", key="note_search").strip()

    n_status_sel = []
    if n_search:
        # Поиск — среди всех счетов (и с примечанием, и без). Статусный фильтр
        # при поиске не применяем, чтобы найденный счёт не пропадал из таблицы.
        _base_df = notes_df
        notes_df = notes_df[notes_df.apply(
            lambda row: row.astype(str).str.contains(
                n_search, case=False, na=False, regex=False).any(),
            axis=1)]
        if notes_df.empty:
            # Запасной вариант: игнорируем регистр, пробелы, дефисы и прочие
            # разделители — «СЧКЗ-00298619», «счкз 00298619» и т.п. находят одно и то же.
            _q = _norm_q(n_search)
            if _q:
                _norm_df = _base_df.astype(str).apply(
                    lambda col: col.map(_norm_q))
                notes_df = _base_df[_norm_df.apply(
                    lambda row: any(_q in v for v in row), axis=1)]
    else:
        # Без поиска — только счета, у которых примечание уже заполнено
        notes_df = notes_df[notes_df["_has_note"]].copy()
        n_status_opts = (sorted(notes_df["status"].dropna().unique().tolist())
                         if "status" in notes_df.columns else [])
        n_status_sel = st.multiselect("Статус (пусто = все):", n_status_opts,
                                     key="note_status_sel")
        if n_status_sel:
            notes_df = notes_df[notes_df["status"].isin(n_status_sel)]

    notes_show = notes_df.rename(columns={
        'id': 'ID', 'doc_number': '№ счета', 'invoice_date': 'Дата счета',
        'client': 'Клиент', 'warehouse': 'Склад', 'status': 'Статус',
        'note': 'Примечание', 'advert': 'Реклама',
    })
    note_cols = [c for c in ['ID', '№ счета', 'Дата счета', 'Клиент', 'Склад',
                             'Статус', 'Примечание', 'Реклама'] if c in notes_show.columns]
    notes_show = notes_show[note_cols]

    if notes_show.empty:
        if n_search:
            st.warning(f"🔍 По запросу «{n_search}» ничего не найдено.")
        else:
            st.info("📭 Нет счетов с заполненным примечанием. "
                    "Введите номер счёта в поиске, чтобы добавить примечание.")
    else:
        if n_search:
            st.markdown(f"**Найдено счетов: {len(notes_show)}** "
                        f"(с примечанием: {int(notes_show['Примечание'].apply(lambda v: _note_text(v) != '').sum())}). "
                        "Можно вписать примечание и сохранить.")
        else:
            st.markdown(f"**Счетов с примечанием: {len(notes_show)}**")

        # Ключ редактора и uuid стилера зависят от фильтра: при смене поиска
        # редактор пересоздаётся, поэтому старые правки не «прилипают» к чужим строкам.
        _filter_sig = n_search + "|" + ",".join(n_status_sel)
        _editor_key = "notes_editor_df::" + _filter_sig
        _sty_uuid = "notes_editor::" + _filter_sig

        _editable_cols = {'Примечание'}
        _col_cfg = {}
        for _c in notes_show.columns:
            if _c == 'Примечание':
                _col_cfg[_c] = st.column_config.TextColumn(width="large",
                                                           help="Введите примечание и нажмите «Сохранить»")
            elif _c == 'ID':
                _col_cfg[_c] = st.column_config.NumberColumn(disabled=True)
            else:
                _col_cfg[_c] = st.column_config.TextColumn(disabled=_c not in _editable_cols)

        edited_notes = st.data_editor(
            _highlight_notes(notes_show, _sty_uuid),
            hide_index=True,
            use_container_width=True,
            column_config=_col_cfg,
            key=_editor_key,
        )

        if st.button("💾 Сохранить примечания", type="primary"):
            # Собираем только реально изменённые строки и пишем их через
            # update_invoices_batch (пустая строка → NULL, т.е. примечание удаляется).
            upd_rows = []
            for idx, row in edited_notes.iterrows():
                if idx not in notes_show.index:
                    continue
                old_row = notes_show.loc[idx]
                if isinstance(old_row, pd.DataFrame):  # защита от дублей индекса
                    old_row = old_row.iloc[0]
                new_note = _note_text(row.get('Примечание'))
                old_note = _note_text(old_row.get('Примечание'))
                if new_note == old_note:
                    continue
                inv_id = old_row.get('ID')
                if pd.isna(inv_id):
                    continue
                upd_rows.append({"id": int(inv_id), "note": new_note})

            if upd_rows:
                update_invoices_batch(pd.DataFrame(upd_rows))
                saved_ok = False
                try:
                    saved_ok = sync_db_to_github()
                except Exception:
                    saved_ok = False
                st.toast("✅ Примечания сохранены в БД" + (" и в GitHub." if saved_ok
                         else ". Синхронизация с GitHub не удалась."), icon="💾")
            else:
                st.info("ℹ️ Изменений не было.")
            st.rerun()

        # Экспорт в Excel — ровно то, что видно в таблице
        notes_buf = BytesIO()
        with pd.ExcelWriter(notes_buf, engine='xlsxwriter') as writer:
            notes_show.to_excel(writer, index=False, sheet_name='Примечания')
        st.download_button(
            f"⬇️ Скачать Excel ({len(notes_show)} счетов)",
            data=notes_buf.getvalue(),
            file_name=f"Примечания_{datetime.date.today().strftime('%d.%m.%Y')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="btn_notes_xlsx",
        )
    st.stop()

# ==================== АДМИН-ПАНЕЛЬ (НОВАЯ ВЕРСИЯ) ====================
if current_mode == "Админ-панель" and is_admin:
    st.subheader("⚙️ Панель администратора")

    col_sync1, col_sync2, col_sync3 = st.columns([1, 1, 2])
    with col_sync1:
        if st.button("💾 Сохранить БД в GitHub", type="primary", key="btn_sync_db"):
            with st.spinner("Сохранение..."):
                ok = sync_db_to_github()
            if ok:
                st.success("✅ БД сохранена в GitHub.")
            else:
                st.error("❌ Не удалось сохранить. Проверьте токен GitHub в Secrets.")
    with col_sync2:
        import os as _os
        import database as _dbmod
        if _os.path.exists(_dbmod.DB_NAME):
            with open(_dbmod.DB_NAME, "rb") as f:
                db_bytes = f.read()
            today_str_dl = datetime.date.today().strftime('%d.%m.%Y')
            st.download_button(
                label="📥 Скачать БД на компьютер",
                data=db_bytes,
                file_name=f"transit_system_backup_{today_str_dl}.db",
                mime="application/octet-stream",
                key="btn_download_db",
                help="Сделайте это ПЕРЕД загрузкой новых отчётов — файл можно будет загрузить обратно (откат)."
            )
        else:
            st.warning("БД не найдена.")
    with col_sync3:
        gh_status, gh_msg = check_github_token()
        if gh_status == "ok":
            st.caption(f"✅ {gh_msg}")
        elif gh_status == "missing":
            st.caption(f"⚠️ {gh_msg}")
        elif gh_status == "invalid":
            st.caption(f"🚨 {gh_msg}")
        else:
            st.caption(f"⚠️ {gh_msg}")

    # Вкладки по этапам логистики
    tab_import, tab_created, tab_permission, tab_assembly, tab_transit, tab_almaty, tab_shipped, tab_reject, tab_db, tab_archive = st.tabs([
        "📥 Импорт из 1С",
        "📋 Создан",
        "🛡️ Разрешения (ожидание)",
        "🔧 В сборке",
        "🚛 В пути (авто)",
        "🏢 Прибыл на склад Алматы",
        "📦 Отгружено клиенту",
        "❌ Отказ",
        "🗄️ Редактор БД",
        "♻️ Архив",
    ])

    # ---------------- ВКЛАДКА: ИМПОРТ ----------------
    with tab_import:
        st.markdown("### 📥 Загрузка ежедневного отчёта из 1С")
        st.caption("Файл Excel (.xlsx, .xls) из 1С. Строки склада «Алматы» игнорируются автоматически.")

        uploaded_excel = st.file_uploader("Перетащите файл:", type=["xlsx", "xls"], key="uploader_1c")

        if uploaded_excel is not None:
            try:
                parsed_df, stats = parse_excel_1c(uploaded_excel)

                if "error" in stats:
                    st.error(stats["error"])
                else:
                    st.success(
                        f"✅ Файл обработан. Всего строк: {stats['total_rows']}, "
                        f"игнорировано (Алматы): {stats['ignored_almaty']}, "
                        f"целевых: {stats['valid_rows']}"
                    )
                    # Распределение по складам
                    st.markdown("**Распределение по складам:**")
                    wh_col1, wh_col2, wh_col3 = st.columns(3)
                    with wh_col1:
                        st.metric("🇷🇺 Внуково", stats["by_warehouse"].get("Внуково", 0))
                    with wh_col2:
                        st.metric("🇧🇾 Брикета", stats["by_warehouse"].get("Брикета", 0))
                    with wh_col3:
                        st.metric("🇧🇾 Дроздово", stats["by_warehouse"].get("Дроздово", 0))

                    # Распределение по статусам 1С
                    st.markdown("**Статусы из 1С:**")
                    for status_1c, count in stats.get("by_status_1c", {}).items():
                        st.caption(f"▪️ {status_1c}: {count} шт.")

                    # Кнопка импорта в БД
                    st.markdown("---")
                    col_imp1, col_imp2 = st.columns([1, 3])
                    with col_imp1:
                        if st.button("💾 Импортировать в базу", type="primary", key="btn_import"):
                            with st.spinner("Импорт в базу..."):
                                saved, updated, skipped = import_invoices_to_db(parsed_df)
                            st.success(
                                f"✅ Импорт завершён! Новых: {saved}, обновлено: {updated}, пропущено: {skipped}"
                            )
                            st.balloons()
                    with col_imp2:
                        st.caption("💡 Новые счета добавляются. Существующие обновляются, если их статус ещё не «В пути» / «Прибыл на склад Алматы» / «Готов к отгрузке» / «Отгружено клиенту».")

                    # Предпросмотр
                    with st.expander("👁️ Предпросмотр распознанных счетов", expanded=False):
                        preview_cols = ["doc_number", "invoice_date", "client", "warehouse", "status_1c", "status", "trip_name", "advert"]
                        st.dataframe(parsed_df[preview_cols], use_container_width=True, hide_index=True)
            except Exception as e:
                st.error(f"Не удалось обработать файл. Ошибка: {e}")

        st.markdown("---")
        st.markdown("#### 🗄️ Восстановление из резервной копии БД (.db)")
        st.caption("Загрузите файл transit_system_backup_ДД.ММ.ГГГГ.db (резервная копия). Текущая БД будет заменена — так можно откатить изменения после импорта.")
        uploaded_backup = st.file_uploader("Перетащите .db файл:", type=["db"], key="uploader_backup_db")
        if uploaded_backup is not None:
            try:
                db_bytes = uploaded_backup.read()
                if db_bytes[:16] != b"SQLite format 3\x00":
                    st.error("Файл не является валидной SQLite БД.")
                else:
                    import os as _os
                    import database as _dbmod
                    with open(_dbmod.DB_NAME, "wb") as f:
                        f.write(db_bytes)
                    init_db()  # применяем миграции к старым бэкапам (например is_replenishment)
                    st.success(f"✅ БД восстановлена из резервной копии ({len(db_bytes)} байт).")
                    sync_db_to_github()
                    st.rerun()
            except Exception as e:
                st.error(f"Не удалось восстановить БД. Ошибка: {e}")

        st.markdown("---")
        st.markdown("#### 📦 Импорт из файла экспорта БД (db_export.xlsx)")
        st.caption("Загрузите файл db_export.xlsx со всеми счетами и их данными (статусы, даты, ПкЦБ и т.д.). Существующие счета обновляются, новые — добавляются.")
        uploaded_db = st.file_uploader("Перетащите db_export.xlsx:", type=["xlsx", "xls"], key="uploader_db_export")
        if uploaded_db is not None:
            try:
                with st.spinner("Импорт..."):
                    saved, updated, skipped = import_db_export(uploaded_db)
                st.success(f"✅ Импорт завершён! Новых: {saved}, обновлено: {updated}, пропущено: {skipped}")
                st.balloons()
            except Exception as e:
                st.error(f"Не удалось импортировать файл. Ошибка: {e}")

        st.markdown("---")
        st.markdown("#### 🚛 Импорт авто из файла экспорта (cars_export.xlsx)")
        st.caption("Загрузите файл cars_export.xlsx с авто (дата отгрузки, страна, ПкЦБ, РКЗ, статус прибытия). Счета привязываются по РКЗ/ПкЦБ автоматически.")
        uploaded_cars = st.file_uploader("Перетащите cars_export.xlsx:", type=["xlsx", "xls"], key="uploader_cars_export")
        if uploaded_cars is not None:
            try:
                with st.spinner("Импорт авто..."):
                    saved, updated, skipped = import_cars_export(uploaded_cars)
                st.success(f"✅ Импорт авто завершён! Новых: {saved}, обновлено: {updated}, пропущено: {skipped}")
                st.balloons()
            except Exception as e:
                st.error(f"Не удалось импортировать файл авто. Ошибка: {e}")

    # ---------------- ВКЛАДКА: СОЗДАН ----------------
    with tab_created:
        st.markdown("### 📋 Счета со статусом «Создан»")
        st.caption("Отметьте нужно ли разрешение РБ и/или КЗ, проставьте плановую дату отгрузки. При сохранении счета перейдут в «В сборке» или «В сборке, ожидает разрешения».")

        created_invoices = get_invoices_by_filters(status_list=["Создан"])

        if created_invoices.empty:
            st.info("📭 Нет счетов. Загрузите новый файл из 1С.")
        else:
            rename_map_created = {
                'id': 'ID', 'doc_number': '№ счета', 'invoice_date': 'Дата счета',
                'client': 'Клиент', 'warehouse': 'Склад', 'perm_rb': 'Разрешение РБ',
                'perm_kz': 'Разрешение КЗ', 'plan_ship_date': 'Плановая дата отгрузки',
                'status': 'Статус', 'note': 'Примечание', 'advert': 'Реклама',
            }

            vnu_df = created_invoices[created_invoices["warehouse"] == "Внуково"].copy()
            bridr_df = created_invoices[created_invoices["warehouse"].isin(["Брикета", "Дроздово"])].copy()

            st.markdown("#### 📝 Массовые параметры (применяются к отмеченным счетам)")
            col_mp1, col_mp2 = st.columns(2)
            with col_mp1:
                mass_plan_ship = st.date_input("Плановая дата отгрузки", value=None, key="mass_plan_ship_created")
            with col_mp2:
                st.write("")
            st.markdown("---")

            def _render_created_table(df, group_name, group_flag, key_suffix):
                if df.empty:
                    st.info(f"📭 {group_name}: нет счетов.")
                    return
                st.markdown(f"#### {group_flag} {group_name} ({len(df)} шт.)")
                # Отметить/снять все счета таблицы одним флажком
                sel_all_created = st.checkbox(
                    "☑️ Отметить все счета этой таблицы", value=False,
                    key=f"sel_all_created_{key_suffix}",
                )
                disp = df.rename(columns={k: v for k, v in rename_map_created.items() if k in df.columns})
                for col in ['№ счета', 'Дата счета', 'Клиент', 'Склад', 'Статус',
                             'Плановая дата отгрузки', 'Примечание', 'Реклама']:
                    if col in disp.columns:
                        disp[col] = disp[col].fillna('').astype(str)
                # «Отметить все» → галочки видны во всех строках (можно снять любую)
                disp.insert(0, '✅ Отметка', bool(sel_all_created))
                disp.insert(1, '🗑️ Удалить', False)
                available = ['✅ Отметка', '🗑️ Удалить', 'ID', '№ счета', 'Дата счета', 'Клиент', 'Склад',
                             'Статус', 'Разрешение РБ', 'Разрешение КЗ', 'Плановая дата отгрузки', 'Реклама', 'Примечание']
                disp = disp[[c for c in available if c in disp.columns]]

                edited = st.data_editor(
                    _highlight_notes(disp, f"created_{key_suffix}"),
                    column_config={
                        '✅ Отметка': st.column_config.CheckboxColumn(),
                        '🗑️ Удалить': st.column_config.CheckboxColumn(help="Отметьте для удаления"),
                        'ID': st.column_config.NumberColumn(disabled=True),
                        '№ счета': st.column_config.TextColumn(disabled=True),
                        'Дата счета': st.column_config.TextColumn(disabled=True),
                        'Клиент': st.column_config.TextColumn(disabled=True),
                        'Склад': st.column_config.TextColumn(disabled=True),
                        'Статус': st.column_config.TextColumn(disabled=True),
                        'Разрешение РБ': st.column_config.CheckboxColumn(),
                        'Разрешение КЗ': st.column_config.CheckboxColumn(),
                        'Плановая дата отгрузки': st.column_config.TextColumn(help="ДД.ММ.ГГГГ"),
                        'Реклама': st.column_config.TextColumn(disabled=True),
                        'Примечание': st.column_config.TextColumn(),
                    },
                    use_container_width=True, hide_index=True,
                    num_rows="fixed", key=f"editor_created_{key_suffix}"
                )

                col_c1, col_c2, col_c3, col_c4 = st.columns([1, 1, 2, 2])
                with col_c1:
                    if st.button(f"🗑️ Удалить", key=f"btn_del_created_{key_suffix}"):
                        to_delete = edited[edited['🗑️ Удалить'] == True]
                        if to_delete.empty:
                            st.warning("Отметьте счета галочкой «🗑️ Удалить».")
                        else:
                            for _, row in to_delete.iterrows():
                                delete_invoice_by_id(int(row['ID']))
                            st.success(f"✅ Удалено: {len(to_delete)}")
                            sync_db_to_github()
                            st.rerun()
                with col_c2:
                    editor_state = st.session_state.get(f"editor_created_{key_suffix}", {})
                    edited_rows = editor_state.get("edited_rows", {}) if isinstance(editor_state, dict) else {}
                    selected_ids = []
                    for pos in range(len(df)):
                        changes = edited_rows.get(pos, {})
                        if sel_all_created or changes.get('✅ Отметка') is True:
                            selected_ids.append(int(df.iloc[pos]['id']))
                    if st.button(f"📝 Применить дату ({len(selected_ids)} шт.)", key=f"btn_plan_ship_{key_suffix}"):
                        if not selected_ids:
                            st.warning("Отметьте счета галочкой «✅ Отметка».")
                        elif not mass_plan_ship:
                            st.warning("Укажите «Плановая дата отгрузки» в массовых параметрах.")
                        else:
                            ship_str = mass_plan_ship.strftime('%d.%m.%Y')
                            rows = [{'id': i, 'plan_ship_date': ship_str} for i in selected_ids]
                            update_invoices_batch(pd.DataFrame(rows))
                            st.success(f"✅ Плановая дата отгрузки ({ship_str}) применена к {len(rows)} счетам.")
                            sync_db_to_github()
                            st.rerun()
                with col_c3:
                    if st.button(f"💾 Сохранить и распределить", type="primary", key=f"btn_created_{key_suffix}"):
                        try:
                            editor_state = st.session_state.get(f"editor_created_{key_suffix}", {})
                            edited_rows = editor_state.get("edited_rows", {}) if isinstance(editor_state, dict) else {}

                            to_delete_ids = []
                            for row_pos, changes in edited_rows.items():
                                if changes.get('🗑️ Удалить') is True:
                                    rid = int(row_pos)
                                    if rid < len(df):
                                        to_delete_ids.append(int(df.iloc[rid]['id']))
                            for inv_id in to_delete_ids:
                                delete_invoice_by_id(inv_id)

                            row_to_id = {pos: int(df.iloc[pos]['id']) for pos in range(len(df))}

                            # Распределяем ТОЛЬКО отмеченные счета: галочка «✅ Отметка»
                            # в строке или общий чекбокс «☑️ Отметить все счета этой таблицы».
                            # Снятая галочка у строки исключает её даже при «Отметить все».
                            rows_to_update = []
                            count_to_permission = 0
                            count_to_assembly = 0
                            for pos in range(len(df)):
                                changes = edited_rows.get(pos, {})
                                if changes.get('✅ Отметка') is False:
                                    continue
                                if not (sel_all_created or changes.get('✅ Отметка') is True):
                                    continue
                                inv_id = row_to_id.get(pos)
                                if inv_id is None or inv_id in to_delete_ids:
                                    continue

                                perm_rb = int(df.iloc[pos].get('perm_rb', 0) or 0)
                                perm_kz = int(df.iloc[pos].get('perm_kz', 0) or 0)

                                if 'Разрешение РБ' in changes:
                                    perm_rb = 1 if bool(changes['Разрешение РБ']) else 0
                                if 'Разрешение КЗ' in changes:
                                    perm_kz = 1 if bool(changes['Разрешение КЗ']) else 0

                                plan_ship = changes.get('Плановая дата отгрузки')
                                note = changes.get('Примечание')

                                if perm_rb or perm_kz:
                                    new_status = 'В сборке, ожидает разрешения'
                                    count_to_permission += 1
                                else:
                                    new_status = 'В сборке'
                                    count_to_assembly += 1

                                upd_row = {'id': inv_id, 'status': new_status,
                                           'perm_rb': perm_rb, 'perm_kz': perm_kz}
                                if plan_ship is not None:
                                    upd_row['plan_ship_date'] = plan_ship
                                if note is not None:
                                    upd_row['note'] = note
                                rows_to_update.append(upd_row)

                            if rows_to_update:
                                upd_df = pd.DataFrame(rows_to_update)
                                update_invoices_batch(upd_df)

                            parts = []
                            if count_to_permission:
                                parts.append(f"{count_to_permission} → «Разрешения»")
                            if count_to_assembly:
                                parts.append(f"{count_to_assembly} → «В сборке»")
                            if to_delete_ids:
                                parts.append(f"удалено: {len(to_delete_ids)}")
                            if parts:
                                st.success(f"✅ Распределено: {', '.join(parts)}.")
                            elif not to_delete_ids:
                                st.warning("Отметьте счета галочкой «✅ Отметка» "
                                           "(или включите «☑️ Отметить все счета этой таблицы»).")
                            # Сбрасываем «Отметить все», чтобы не применить случайно к новым счетам
                            st.session_state[f"sel_all_created_{key_suffix}"] = False
                            # Синхронизация ДО перегона: после st.rerun() скрипт
                            # прерывается и sync не выполнялся — изменения терялись
                            # при пересборке контейнера.
                            sync_db_to_github()
                            st.rerun()
                        except Exception as e:
                            st.error(f"Ошибка при сохранении: {e}")
                with col_c4:
                    # Выгрузка видимой таблицы в Excel (без служебных галочек)
                    _export_admin_table_xlsx(edited, f"Создан_{group_name}", f"created_{key_suffix}")
                st.markdown("---")

            _render_created_table(vnu_df, "Внуково (РФ)", "🇷🇺", "vnu")
            _render_created_table(bridr_df, "Брикета + Дроздово (Беларусь)", "🇧🇾", "bridr")

    # ---------------- ВКЛАДКА: РАЗРЕШЕНИЯ ----------------
    with tab_permission:
        st.markdown("### 🛡️ Счета, ожидающие разрешения РБ / КЗ")
        st.caption("Проставьте даты прямо в таблице (раздельно) или массово блоком. Отметьте счета → «Отправить в сборку».")

        perm_invoices = get_invoices_by_filters(status_list=["В сборке, ожидает разрешения"])

        if perm_invoices.empty:
            st.info("📭 Нет счетов, ожидающих разрешения.")
        else:
            rename_map_perm = {
                'id': 'ID', 'doc_number': '№ счета', 'invoice_date': 'Дата счета',
                'client': 'Клиент', 'warehouse': 'Склад', 'perm_rb': 'Разрешение РБ',
                'perm_kz': 'Разрешение КЗ', 'perm_send_date': 'Дата отправки на разрешение',
                'plan_ship_date': 'Плановая дата отгрузки', 'note': 'Примечание',
                'advert': 'Реклама',
            }

            # Блок массовых дат (общий для всех таблиц)
            st.markdown("#### 📝 Массовые даты (применяются к отмеченным счетам)")
            col_md1, col_md2 = st.columns(2)
            with col_md1:
                mass_perm_send = st.date_input("Дата отправки на разрешение", value=None, key="mass_perm_send")
            with col_md2:
                mass_plan_ship = st.date_input("Плановая дата отгрузки", value=None, key="mass_plan_ship_perm")
            st.markdown("---")

            # 4 группы: Внуково РБ, Внуково КЗ, Брикета+Дроздово РБ, Брикета+Дроздово КЗ
            vnu_df = perm_invoices[perm_invoices["warehouse"] == "Внуково"].copy()
            bridr_df = perm_invoices[perm_invoices["warehouse"].isin(["Брикета", "Дроздово"])].copy()

            groups = [
                (vnu_df[vnu_df["perm_rb"] == 1].copy(), "🇷🇺 Внуково — разрешение РБ", "vnu_rb"),
                (vnu_df[vnu_df["perm_kz"] == 1].copy(), "🇷🇺 Внуково — разрешение КЗ", "vnu_kz"),
                (bridr_df[bridr_df["perm_rb"] == 1].copy(), "🇧🇾 Брикета+Дроздово — разрешение РБ", "bridr_rb"),
                (bridr_df[bridr_df["perm_kz"] == 1].copy(), "🇧🇾 Брикета+Дроздово — разрешение КЗ", "bridr_kz"),
            ]

            def _render_perm_table(df, group_name, key_suffix):
                if df.empty:
                    st.info(f"📭 {group_name}: нет счетов.")
                    return
                st.markdown(f"#### {group_name} ({len(df)} шт.)")
                # Отметить/снять все счета таблицы одним флажком
                sel_all_perm = st.checkbox(
                    "☑️ Отметить все счета этой таблицы", value=False,
                    key=f"sel_all_perm_{key_suffix}",
                )
                disp = df.rename(columns={k: v for k, v in rename_map_perm.items() if k in df.columns})
                for col in ['№ счета', 'Дата счета', 'Клиент', 'Склад',
                             'Дата отправки на разрешение', 'Плановая дата отгрузки', 'Примечание', 'Реклама']:
                    if col in disp.columns:
                        disp[col] = disp[col].fillna('').astype(str)
                disp.insert(0, '✅ Отметка', bool(sel_all_perm))
                disp.insert(1, '🗑️ Удалить', False)
                available = ['✅ Отметка', '🗑️ Удалить', 'ID', '№ счета', 'Дата счета', 'Клиент', 'Склад',
                              'Разрешение РБ', 'Разрешение КЗ', 'Дата отправки на разрешение',
                              'Плановая дата отгрузки', 'Реклама', 'Примечание']
                disp = disp[[c for c in available if c in disp.columns]]

                edited = st.data_editor(
                    _highlight_notes(disp, f"perm_{key_suffix}"),
                    column_config={
                        '✅ Отметка': st.column_config.CheckboxColumn(),
                        '🗑️ Удалить': st.column_config.CheckboxColumn(help="Отметьте для удаления"),
                        'ID': st.column_config.NumberColumn(disabled=True),
                        '№ счета': st.column_config.TextColumn(disabled=True),
                        'Дата счета': st.column_config.TextColumn(disabled=True),
                        'Клиент': st.column_config.TextColumn(disabled=True),
                        'Склад': st.column_config.TextColumn(disabled=True),
                        'Разрешение РБ': st.column_config.CheckboxColumn(disabled=True),
                        'Разрешение КЗ': st.column_config.CheckboxColumn(disabled=True),
                        'Дата отправки на разрешение': st.column_config.TextColumn(help="ДД.ММ.ГГГГ"),
                        'Плановая дата отгрузки': st.column_config.TextColumn(help="ДД.ММ.ГГГГ"),
                        'Реклама': st.column_config.TextColumn(disabled=True),
                        'Примечание': st.column_config.TextColumn(),
                    },
                    use_container_width=True, hide_index=True,
                    num_rows="dynamic", key=f"editor_perm_{key_suffix}"
                )

                selected = edited[edited['✅ Отметка'] == True]
                if sel_all_perm:
                    # Видимые галочки уже проставлены: строки со снятой галочкой исключаем
                    if (edited['✅ Отметка'] == False).sum() == 0:
                        selected = edited
                to_del = edited[edited['🗑️ Удалить'] == True]

                # Кнопка применения массовых дат
                if st.button(f"📝 Применить даты ({len(selected)} шт.)", key=f"btn_dates_{key_suffix}"):
                    if selected.empty:
                        st.warning("Отметьте счета галочками «✅ Отметка».")
                    else:
                        send_str = mass_perm_send.strftime('%d.%m.%Y') if mass_perm_send else ""
                        ship_str = mass_plan_ship.strftime('%d.%m.%Y') if mass_plan_ship else ""
                        for _, row in selected.iterrows():
                            update_data = {'id': int(row['ID'])}
                            if send_str:
                                update_data['perm_send_date'] = send_str
                            if ship_str:
                                update_data['plan_ship_date'] = ship_str
                            update_invoices_batch(pd.DataFrame([update_data]))
                        st.success(f"✅ Даты применены к {len(selected)} счетам.")
                        # Синхронизация до перегона — иначе изменения теряются
                        sync_db_to_github()
                        st.rerun()

                col_p1, col_p2, col_p3 = st.columns([1, 2, 2])
                with col_p1:
                    if st.button(f"🗑️ Удалить ({len(to_del)} шт.)", key=f"btn_del_perm_{key_suffix}"):
                        if to_del.empty:
                            st.warning("Отметьте счета галочкой «🗑️ Удалить».")
                        else:
                            for _, row in to_del.iterrows():
                                delete_invoice_by_id(int(row['ID']))
                            st.success(f"✅ Удалено: {len(to_del)} счетов.")
                            sync_db_to_github()
                            st.rerun()
                with col_p2:
                    # Сохраняем даты, проставленные в таблице + отправляем в сборку
                    if st.button(f"🔧 Отправить в сборку ({len(selected)} шт.)", type="primary", key=f"btn_perm_{key_suffix}"):
                        if selected.empty:
                            st.warning("Отметьте счета галочками «✅ Отметка».")
                        else:
                            # Сохраняем даты из таблицы и меняем статус
                            to_send = selected.drop(columns=['✅ Отметка', '🗑️ Удалить'])
                            reverse = {v: k for k, v in rename_map_perm.items()}
                            upd = to_send.rename(columns=reverse)
                            upd['status'] = "В сборке"
                            upd['perm_rb'] = 0
                            upd['perm_kz'] = 0
                            update_invoices_batch(upd)
                            st.success(f"✅ {len(upd)} счетов отправлены в сборку (даты сохранены).")
                            sync_db_to_github()
                            st.rerun()
                with col_p3:
                    # Выгрузка видимой таблицы в Excel (без служебных галочек)
                    _export_admin_table_xlsx(edited, f"Разрешения_{group_name}", f"perm_{key_suffix}")
                st.markdown("---")

            for df_group, name, suffix in groups:
                _render_perm_table(df_group, name, suffix)

    # ---------------- ВКЛАДКА: В СБОРКЕ ----------------
    with tab_assembly:
        st.markdown("### 🔧 Счета в сборке")
        st.caption("Отметьте счета → заполните массовые параметры → «Применить». Затем назначьте авто и «Отправить в путь».")

        assembly_invoices = get_invoices_by_filters(status_list=["В сборке"])

        if assembly_invoices.empty:
            st.info("📭 Нет счетов в сборке.")
        else:
            rename_map_asm = {
                'id': 'ID', 'doc_number': '№ счета', 'invoice_date': 'Дата счета',
                'client': 'Клиент', 'warehouse': 'Склад', 'pkcb': 'ПкЦБ',
                'fact_ship_date': 'Дата отгрузки (факт)', 'transit_days': 'Транзит (дней)',
                'plan_arrival': 'Плановая дата прибытия', 'plan_ship_date': 'Плановая дата отгрузки',
                'note': 'Примечание', 'advert': 'Реклама',
            }

            vnu_df = assembly_invoices[assembly_invoices["warehouse"] == "Внуково"].copy()
            bridr_df = assembly_invoices[assembly_invoices["warehouse"].isin(["Брикета", "Дроздово"])].copy()

            # Блок массовых параметров (общий)
            st.markdown("#### 📝 Массовые параметры (применяются к отмеченным счетам)")
            col_m1, col_m2, col_m3 = st.columns(3)
            with col_m1:
                mass_fact_ship = st.date_input("Дата отгрузки (факт)", value=None, key="mass_fact_ship")
            with col_m2:
                mass_pkcb = st.text_input("ПкЦБ", key="mass_pkcb")
            with col_m3:
                mass_transit = st.number_input("Транзит (дней)", min_value=0, max_value=30, value=8, step=1, key="mass_transit")
            st.markdown("---")

            def _render_assembly_table(df, group_name, group_flag, key_suffix):
                if df.empty:
                    st.info(f"📭 {group_name}: нет счетов в сборке.")
                    return None
                st.markdown(f"#### {group_flag} {group_name} ({len(df)} шт.)")
                # Мгновенная отметка всех счетов таблицы
                sel_all = st.checkbox(
                    "☑️ Отметить все счета этой таблицы",
                    value=False, key=f"sel_all_{key_suffix}",
                )
                disp = df.rename(columns={k: v for k, v in rename_map_asm.items() if k in df.columns})
                for col in ['№ счета', 'Дата счета', 'Клиент', 'Склад', 'ПкЦБ',
                             'Плановая дата отгрузки', 'Дата отгрузки (факт)',
                             'Плановая дата прибытия', 'Примечание', 'Реклама']:
                    if col in disp.columns:
                        disp[col] = disp[col].fillna('').astype(str)
                disp.insert(0, '✅ Отметка', bool(sel_all))
                disp.insert(1, '🗑️ Удалить', False)
                available = ['✅ Отметка', '🗑️ Удалить', 'ID', '№ счета', 'Дата счета', 'Клиент', 'Склад', 'ПкЦБ',
                              'Плановая дата отгрузки', 'Дата отгрузки (факт)', 'Транзит (дней)',
                              'Плановая дата прибытия', 'Реклама', 'Примечание']
                disp = disp[[c for c in available if c in disp.columns]]

                edited = st.data_editor(
                    disp,
                    column_config={
                        '✅ Отметка': st.column_config.CheckboxColumn(),
                        '🗑️ Удалить': st.column_config.CheckboxColumn(help="Отметьте для удаления"),
                        'ID': st.column_config.NumberColumn(disabled=True),
                        '№ счета': st.column_config.TextColumn(disabled=True),
                        'Дата счета': st.column_config.TextColumn(disabled=True),
                        'Клиент': st.column_config.TextColumn(disabled=True),
                        'Склад': st.column_config.TextColumn(disabled=True),
                        'ПкЦБ': st.column_config.TextColumn(),
                        'Плановая дата отгрузки': st.column_config.TextColumn(disabled=True),
                        'Дата отгрузки (факт)': st.column_config.TextColumn(help="ДД.ММ.ГГГГ"),
                        'Транзит (дней)': st.column_config.NumberColumn(help="Число"),
                        'Плановая дата прибытия': st.column_config.TextColumn(disabled=True),
                        'Реклама': st.column_config.TextColumn(disabled=True),
                        'Примечание': st.column_config.TextColumn(),
                    },
                    use_container_width=True, hide_index=True,
                    num_rows="fixed", key=f"editor_asm_{key_suffix}"
                )

                editor_state = st.session_state.get(f"editor_asm_{key_suffix}", {})
                edited_rows = editor_state.get("edited_rows", {}) if isinstance(editor_state, dict) else {}
                row_to_id = {pos: int(df.iloc[pos]['id']) for pos in range(len(df))}

                selected_ids = []
                to_del_ids = []
                for pos in range(len(df)):
                    changes = edited_rows.get(pos, {})
                    if changes.get('✅ Отметка') is False:
                        continue  # снятая вручную галочка исключает счет даже при «Отметить все»
                    if sel_all or changes.get('✅ Отметка') is True:
                        selected_ids.append(row_to_id.get(pos))
                    if changes.get('🗑️ Удалить') is True:
                        to_del_ids.append(row_to_id.get(pos))

                if st.button(f"🗑️ Удалить ({len(to_del_ids)} шт.)", key=f"btn_del_asm_{key_suffix}"):
                    if not to_del_ids:
                        st.warning("Отметьте счета галочкой «🗑️ Удалить».")
                    else:
                        for inv_id in to_del_ids:
                            delete_invoice_by_id(inv_id)
                        st.success(f"✅ Удалено: {len(to_del_ids)} счетов.")
                        sync_db_to_github()
                        st.rerun()

                if st.button(f"📝 Применить параметры ({len(selected_ids)} шт.)", key=f"btn_apply_{key_suffix}"):
                    if not selected_ids:
                        st.warning("Отметьте счета галочками «✅ Отметка».")
                    else:
                        ship_str = mass_fact_ship.strftime('%d.%m.%Y') if mass_fact_ship else ""
                        for inv_id in selected_ids:
                            update_data = {'id': inv_id}
                            if ship_str:
                                update_data['fact_ship_date'] = ship_str
                            if mass_pkcb:
                                update_data['pkcb'] = mass_pkcb
                            if mass_transit:
                                update_data['transit_days'] = int(mass_transit)
                            if ship_str and mass_transit:
                                try:
                                    ship_dt = pd.to_datetime(ship_str, format='%d.%m.%Y')
                                    update_data['plan_arrival'] = (ship_dt + pd.Timedelta(days=int(mass_transit))).strftime('%d.%m.%Y')
                                except Exception:
                                    pass
                            update_invoices_batch(pd.DataFrame([update_data]))
                        st.success(f"✅ Параметры применены к {len(selected_ids)} счетам.")
                        sync_db_to_github()
                        st.rerun()

                # Выгрузка видимой таблицы в Excel (без служебных галочек)
                col_ex1, col_ex2 = st.columns([1, 3])
                with col_ex1:
                    _export_admin_table_xlsx(edited, f"В_сборке_{group_name}", f"asm_{key_suffix}")

                st.markdown(f"**🚛 Отправить отмеченные счета в путь:**")
                col_car1, col_car2, col_btn = st.columns([2, 2, 1])
                with col_car1:
                    car_pkcb = st.text_area(
                        "ПкЦБ с счетами (по одному в строке)", key=f"car_pkcb_{key_suffix}",
                        height=90,
                        help="Каждый ПкЦБ = отдельное авто. Счета привяжутся к своему ПкЦБ "
                             "(ПкЦБ каждого счёта задаётся в колонке «ПкЦБ» таблицы).",
                    )
                with col_car2:
                    car_repl = st.text_area(
                        "ПкЦБ пополнения склада (без счетов)", key=f"car_repl_{key_suffix}",
                        height=90,
                        help="Самостоятельные документы «пополнение склада»: авто создаётся "
                             "и помечается, счета не привязываются.",
                    )
                    car_country = st.text_input("Страна", key=f"car_country_{key_suffix}",
                                                 placeholder="РФ / Беларусь")
                with col_btn:
                    st.write("")
                    send_clicked = st.button(f"🚛 Отправить в путь ({len(selected_ids)} шт.)",
                                              type="primary", key=f"btn_send_{key_suffix}")

                if send_clicked:
                    def _parse_pkcb_list(text):
                        # По одному в строке; можно через запятую
                        items = []
                        for chunk in str(text or "").replace(";", "\n").split("\n"):
                            v = chunk.strip()
                            if v and v not in items:
                                items.append(v)
                        return items

                    pkcb_list = _parse_pkcb_list(car_pkcb)
                    repl_list = _parse_pkcb_list(car_repl)
                    if not selected_ids and not repl_list:
                        st.warning("Отметьте счета галочками «✅ Отметка».")
                    elif not pkcb_list and not repl_list:
                        st.warning("Укажите хотя бы один ПкЦБ (с счетами или пополнение склада).")
                    else:
                        try:
                            today_str = datetime.date.today().strftime('%d.%m.%Y')

                            # Собираем данные каждого отмеченного счёта и группируем по его ПкЦБ.
                            # Счёт с пустым ПкЦБ отправляется с первым указанным ПкЦБ (один ПкЦБ = одно авто).
                            rows_by_pkcb = {}
                            unassigned = []
                            empty_pkcb_docs = []
                            first_pkcb = pkcb_list[0] if pkcb_list else ''
                            for pos in range(len(df)):
                                inv_id = row_to_id.get(pos)
                                if inv_id is None or inv_id not in selected_ids:
                                    continue

                                fact_ship = df.iloc[pos].get('fact_ship_date', '')
                                ship_date_str = ''
                                changes = edited_rows.get(pos, {})
                                if 'Дата отгрузки (факт)' in changes:
                                    ship_date_str = str(changes.get('Дата отгрузки (факт)', '') or '').strip()
                                if not ship_date_str and fact_ship:
                                    ship_date_str = str(fact_ship).strip()

                                transit = 0
                                if 'Транзит (дней)' in changes:
                                    try:
                                        transit = int(changes.get('Транзит (дней)') or 0)
                                    except Exception:
                                        transit = 0
                                if not transit:
                                    try:
                                        transit = int(df.iloc[pos].get('transit_days', 0) or 0)
                                    except Exception:
                                        transit = 0

                                pkcb_val = ''
                                if 'ПкЦБ' in changes:
                                    pkcb_val = str(changes.get('ПкЦБ', '') or '').strip()
                                if not pkcb_val:
                                    pkcb_val = str(df.iloc[pos].get('pkcb', '') or '').strip()
                                if not pkcb_val:
                                    # Пустой ПкЦБ у счета — отправляем с первым указанным ПкЦБ
                                    doc_num = str(df.iloc[pos].get('doc_number', '') or '').strip()
                                    empty_pkcb_docs.append(doc_num)
                                    pkcb_val = first_pkcb

                                if pkcb_val not in pkcb_list:
                                    doc_num = str(df.iloc[pos].get('doc_number', '') or '').strip()
                                    unassigned.append(f"{doc_num} (ПкЦБ: {pkcb_val})")
                                    continue

                                note_val = changes.get('Примечание')

                                plan_arrival = None
                                if ship_date_str and transit:
                                    try:
                                        ship_dt = pd.to_datetime(ship_date_str, format='%d.%m.%Y', errors='coerce')
                                        if pd.isna(ship_dt):
                                            ship_dt = pd.to_datetime(ship_date_str, errors='coerce')
                                        if pd.notna(ship_dt):
                                            plan_arrival = (ship_dt + pd.Timedelta(days=int(transit))).strftime('%d.%m.%Y')
                                    except Exception:
                                        pass

                                rows_by_pkcb.setdefault(pkcb_val, []).append({
                                    'id': inv_id, 'ship_date': ship_date_str, 'transit': transit,
                                    'plan_arrival': plan_arrival, 'note': note_val,
                                })

                            if not rows_by_pkcb and not repl_list:
                                st.warning("Отмеченные счета не привязаны: ПкЦБ счетов не совпадает с указанными выше. "
                                           "Очистите колонку «ПкЦБ» у счетов или укажите их ПкЦБ в списке. Авто НЕ созданы.")
                            else:
                                # Поиск активного (не прибывшего) авто, к которому уже привязан ПкЦБ,
                                # чтобы не плодить дубли одного и того же авто.
                                def _find_active_car_by_doc(pkcb):
                                    try:
                                        df_cars = get_active_cars()
                                    except Exception:
                                        return None
                                    for _, c in df_cars.iterrows():
                                        docs = [d.strip() for d in str(c.get('doc_number') or '').split("\n") if d.strip()]
                                        if pkcb in docs:
                                            return int(c['id'])
                                    return None

                                created_cars = []
                                car_id_by_pkcb = {}

                                # Один ПкЦБ с счетами + пополнения склада = ОДНО авто
                                merge_repl = (len(rows_by_pkcb) == 1 and bool(repl_list))
                                merged_repl_into = None

                                # 1) Авто с счетами: один ПкЦБ = одно авто.
                                # Авто создается ТОЛЬКО для ПкЦБ, на которые уходят отмеченные счета.
                                # Если активное авто с таким ПкЦБ уже есть — используем его (без дублей).
                                for p in rows_by_pkcb:
                                    existing_id = _find_active_car_by_doc(p)
                                    if existing_id is not None:
                                        aid = existing_id
                                        linked = link_auto_to_invoices_by_pkcb(aid, [p])
                                        created_cars.append((aid, p, len(rows_by_pkcb.get(p, [])), linked, True))
                                        if merge_repl:
                                            merged_repl_into = (p, list(repl_list))
                                    else:
                                        doc_field = "\n".join([p] + repl_list) if merge_repl else p
                                        if merge_repl:
                                            merged_repl_into = (p, list(repl_list))
                                        aid = save_car_to_db(
                                            dispatch_date=today_str,
                                            country=car_country.strip(),
                                            location="",
                                            doc_number=doc_field,
                                            rkz_number="",
                                            estimated_arrival="",
                                        )
                                        linked = link_auto_to_invoices_by_pkcb(aid, [p])
                                        created_cars.append((aid, p, len(rows_by_pkcb.get(p, [])), linked, False))
                                    car_id_by_pkcb[p] = aid

                                # 2) Авто «пополнение склада» — без счетов.
                                # Если пополнения объединены с единственным авто с счетами — отдельные авто не создаем.
                                merged_repl_docs = set(merged_repl_into[1]) if merged_repl_into else set()
                                # Если авто с счетами переиспользовано — добавляем в его документы ПкЦБ пополнений.
                                if merged_repl_into is not None:
                                    _aid = car_id_by_pkcb[merged_repl_into[0]]
                                    _existing = next((c for c in created_cars if c[0] == _aid and len(c) == 5), None)
                                    if _existing is not None and _existing[4]:  # переиспользованное авто
                                        try:
                                            df_cars = get_active_cars()
                                            _row = df_cars[df_cars['id'] == _aid]
                                            if not _row.empty:
                                                _docs = [d.strip() for d in str(_row.iloc[0].get('doc_number') or '').split("\n") if d.strip()]
                                                _new_docs = _docs + [r for r in repl_list if r not in _docs]
                                                if _new_docs != _docs:
                                                    update_car(_aid, _row.iloc[0].get('dispatch_date', ''),
                                                               _row.iloc[0].get('country', ''),
                                                               _row.iloc[0].get('location', ''),
                                                               "\n".join(_new_docs),
                                                               _row.iloc[0].get('rkz_number', ''),
                                                               _row.iloc[0].get('estimated_arrival', ''))
                                        except Exception:
                                            pass

                                for p in repl_list:
                                    if p in merged_repl_docs or (merged_repl_into and p in merged_repl_into[1]):
                                        continue
                                    existing_id = _find_active_car_by_doc(p)
                                    if existing_id is not None:
                                        created_cars.append((existing_id, p, 0, True))
                                    else:
                                        aid = save_car_to_db(
                                            dispatch_date=today_str,
                                            country=car_country.strip(),
                                            location="",
                                            doc_number=p,
                                            rkz_number="",
                                            estimated_arrival="",
                                            is_replenishment=1,
                                        )
                                        created_cars.append((aid, p, 0, False))

                                # 3) Переводим счета в «В пути» со своим авто
                                rows_to_update = []
                                for p, group in rows_by_pkcb.items():
                                    auto_id = car_id_by_pkcb[p]
                                    for item in group:
                                        upd_row = {'id': item['id'], 'status': 'В пути', 'auto_id': auto_id}
                                        if item['ship_date']:
                                            upd_row['fact_ship_date'] = item['ship_date']
                                        if item['transit']:
                                            upd_row['transit_days'] = int(item['transit'])
                                        upd_row['pkcb'] = p
                                        if item['plan_arrival']:
                                            upd_row['plan_arrival'] = item['plan_arrival']
                                        if item['note'] is not None:
                                            upd_row['note'] = item['note']
                                        rows_to_update.append(upd_row)

                                if rows_to_update:
                                    update_invoices_batch(pd.DataFrame(rows_to_update))

                                parts = []
                                for c in created_cars:
                                    if len(c) == 5:
                                        aid, pkcb, n_inv, linked, reused = c
                                        tag = "использовано существующее" if reused else "создано"
                                        extra = f", привязано по ПкЦБ: {linked}" if linked else ""
                                        parts.append(f"#{aid} ({pkcb} — {n_inv} счетов{extra}, авто {tag})")
                                    else:
                                        aid, pkcb, _n, reused = c
                                        tag = "использовано существующее" if reused else "создано"
                                        parts.append(f"#{aid} ({pkcb} — 📦 пополнение склада, авто {tag})")
                                if parts:
                                    st.success("✅ Авто в пути: " + "; ".join(parts))
                                if rows_to_update:
                                    st.success(f"✅ Отправлено в «В пути»: {len(rows_to_update)} счетов.")
                                if merged_repl_into:
                                    st.info(f"ПкЦБ пополнения склада ({', '.join(merged_repl_into[1])}) "
                                            f"добавлены в документы авто «{merged_repl_into[0]}».")
                                if empty_pkcb_docs:
                                    st.info(f"Счета с пустым ПкЦБ отправлены с авто «{first_pkcb}»: "
                                            + ", ".join(empty_pkcb_docs))
                                if unassigned:
                                    st.warning("Не отправлены (ПкЦБ счёта не входит в список выше): "
                                               + ", ".join(unassigned))
                            # Синхронизация ДО перегона: после st.rerun() скрипт
                            # прерывается и sync не выполнялся — изменения терялись
                            # при пересборке контейнера.
                            sync_db_to_github()
                            st.rerun()
                        except Exception as e:
                            st.error(f"Ошибка при отправке в путь: {e}")
                st.markdown("---")
                return edited

            _render_assembly_table(vnu_df, "Внуково (РФ)", "🇷🇺", "vnu")
            _render_assembly_table(bridr_df, "Брикета + Дроздово (Беларусь)", "🇧🇾", "bridr")

    # ---------------- ВКЛАДКА: В ПУТИ (АВТО) ----------------
    with tab_transit:
        st.markdown("### 🚛 Авто в пути (вкладка «Пополн»)")
        st.caption("Создайте авто, дополните данные, отметьте прибытие — счета автоматически перейдут в «Прибыл на склад Алматы».")

        # Итог отметки прибытия: сообщение живёт через rerun
        _arrive_msg = st.session_state.pop("_arrive_msg", None)
        if _arrive_msg:
            st.success(_arrive_msg)

        # Создание нового авто
        with st.expander("➕ Добавить авто", expanded=False):
            col_a1, col_a2, col_a3 = st.columns(3)
            with col_a1:
                new_dispatch = st.date_input("Дата отгрузки", key="car_dispatch")
                new_country = st.text_input("Страна (РФ/Беларусь)", key="car_country")
            with col_a2:
                new_location = st.text_input("Локация", key="car_location")
                new_est_arrival = st.date_input("Плановая дата прибытия", key="car_est_arrival")
            with col_a3:
                new_doc_numbers = st.text_area("№ документов (ПкЦБ) — по одному в строке", key="car_docs", height=100)
                new_rkz_numbers = st.text_area("№ РКЗ (СЧКЗ) — по одному в строке", key="car_rkz", height=100)
            new_is_repl = st.checkbox(
                "📦 ПкЦБ пополнения склада (без счетов СЧКЗ)", value=False, key="car_is_repl",
                help="Авто будет помечено как «пополнение склада»: документы едут без счетов.",
            )

            if st.button("💾 Сохранить авто", key="btn_save_car"):
                docs = "\n".join([d.strip() for d in new_doc_numbers.split("\n") if d.strip()])
                rkzs = "\n".join([d.strip() for d in new_rkz_numbers.split("\n") if d.strip()])
                auto_id = save_car_to_db(
                    dispatch_date=new_dispatch.strftime('%d.%m.%Y'),
                    country=new_country,
                    location=new_location,
                    doc_number=docs,
                    rkz_number=rkzs,
                    estimated_arrival=new_est_arrival.strftime('%d.%m.%Y'),
                    is_replenishment=1 if new_is_repl else 0,
                )
                # Автоматически привязываем счета по № РКЗ и ПкЦБ (только для обычных авто)
                linked_rkz = link_auto_to_invoices_by_rkz(auto_id, [r for r in rkzs.split("\n") if r.strip()]) if not new_is_repl else 0
                linked_pkcb = link_auto_to_invoices_by_pkcb(auto_id, [d for d in docs.split("\n") if d.strip()]) if not new_is_repl else 0
                msg = f"✅ Авто #{auto_id} добавлено."
                if linked_rkz or linked_pkcb:
                    msg += f" Привязано счетов: {linked_rkz} (по РКЗ) + {linked_pkcb} (по ПкЦБ)."
                st.success(msg)
                sync_db_to_github()
                st.rerun()

        # Список авто в пути
        st.markdown("### 🚛 Активные авто")
        active_cars = get_active_cars()

        if active_cars.empty:
            st.info("📭 Нет активных авто.")
        else:
            for _, car in active_cars.iterrows():
                car_id = car['id']
                flag = "🇷🇺" if "росс" in str(car.get('country', '')).lower() or "рф" in str(car.get('country', '')).lower() else "🇧🇾"
                repl_tag = " | 📦 пополнение склада" if int(car.get('is_replenishment', 0) or 0) else ""
                delay_tag = " | ⚠️ Задержка поставки" if is_car_delayed(car) else ""
                header = f"{flag} Авто #{car_id} | Отгрузка: {car.get('dispatch_date', '-')} | {car.get('location', '-')} | План: {car.get('estimated_arrival', '-')}{repl_tag}{delay_tag}"

                with st.expander(header, expanded=False):
                    docs_list = [d.strip() for d in str(car.get('doc_number', '')).split("\n") if d.strip()]
                    rkz_list = [d.strip() for d in str(car.get('rkz_number', '')).split("\n") if d.strip()]

                    linked_doc_numbers = get_car_invoice_doc_numbers(car_id)
                    auto_rkz_list = [d for d in linked_doc_numbers if d not in rkz_list]
                    combined_rkz = rkz_list + auto_rkz_list

                    st.markdown("**📝 Редактировать данные авто:**")
                    col_e1, col_e2, col_e3 = st.columns(3)
                    with col_e1:
                        edit_dispatch = st.text_input("Дата отгрузки", value=car.get('dispatch_date', ''), key=f"edit_dispatch_{car_id}")
                        edit_country = st.text_input("Страна", value=car.get('country', ''), key=f"edit_country_{car_id}")
                    with col_e2:
                        edit_location = st.text_input("Локация", value=car.get('location', ''), key=f"edit_location_{car_id}")
                        edit_est_arrival = st.text_input("Плановая дата прибытия", value=car.get('estimated_arrival', ''), key=f"edit_est_arrival_{car_id}")
                        _manual_delay = str(car.get('delay_status') or '').strip() != ""
                        edit_delay = st.checkbox(
                            "⚠️ Задержка поставки (вручную)", value=_manual_delay,
                            key=f"edit_delay_{car_id}",
                            help="Счета авто получат статус «Задержка поставки». "
                                 "Также ставится автоматически, если плановая дата уже прошла.")
                    with col_e3:
                        edit_docs = st.text_area("№ документов (ПкЦБ) — по одному в строке",
                                                  value="\n".join(docs_list), key=f"edit_docs_{car_id}", height=80)
                        edit_rkz = st.text_area("№ РКЗ (СЧКЗ) — ручной ввод (по одному в строке)",
                                                  value="\n".join(rkz_list), key=f"edit_rkz_{car_id}", height=80)

                    if st.button("💾 Сохранить изменения авто", key=f"btn_save_edit_car_{car_id}"):
                        edit_docs_clean = "\n".join([d.strip() for d in edit_docs.split("\n") if d.strip()])
                        edit_rkz_clean = "\n".join([d.strip() for d in edit_rkz.split("\n") if d.strip()])
                        update_car(car_id, edit_dispatch, edit_country, edit_location,
                                   edit_docs_clean, edit_rkz_clean, edit_est_arrival)
                        link_statuses = ['В пути', 'Задержка поставки', 'В сборке', 'Прибыл на склад Алматы', 'Готов к отгрузке клиенту']
                        linked_rkz = link_auto_to_invoices_by_rkz(car_id, [r for r in edit_rkz_clean.split("\n") if r.strip()], status_list=link_statuses)
                        linked_pkcb = link_auto_to_invoices_by_pkcb(car_id, [d for d in edit_docs_clean.split("\n") if d.strip()], status_list=link_statuses)
                        # Ручная отметка задержки + пересчёт по плановой дате
                        set_car_delay_status(car_id, edit_delay)
                        msg = f"✅ Данные авто #{car_id} обновлены."
                        if linked_rkz or linked_pkcb:
                            msg += f" Доп. привязано счетов: {linked_rkz} (РКЗ) + {linked_pkcb} (ПкЦБ)."
                        st.success(msg)
                        sync_db_to_github()
                        st.rerun()

                    st.markdown("---")

                    st.markdown("---")

                    col_d1, col_d2 = st.columns(2)
                    with col_d1:
                        st.caption(f"📋 ПкЦБ ({len(docs_list)}):")
                        if docs_list:
                            st.code("\n".join(docs_list), language="")
                    with col_d2:
                        st.caption(f"📑 № РКЗ (СЧКЗ) — всего {len(combined_rkz)} "
                                   f"(ручных: {len(rkz_list)}, из счетов: {len(auto_rkz_list)}):")
                        if combined_rkz:
                            st.code("\n".join(combined_rkz), language="")

                    st.markdown("---")

                    # ---- Переданный товар / документы для клиентов ----
                    st.markdown("**📦 Переданный товар / документы:**")
                    st.caption("Одна строка = пункт + e-mail. Пунктов может быть несколько. "
                               "В поле Email можно указать несколько адресов через запятую — "
                               "все они получат ОДНО письмо со всеми пунктами строки. "
                               "Копия письма всегда уходит на osp_kz@tools.by. "
                               "Кнопка «Отправить письмо» вышлет письма всем адресатам.")

                    _extra_items = get_car_extra_items(car_id)
                    _extra_df = pd.DataFrame(
                        [{"Пункт": _it["item"], "Email": _it["email"]} for _it in _extra_items]
                        or [{"Пункт": "", "Email": ""}]
                    )
                    _edited_extra = st.data_editor(
                        _extra_df, hide_index=True, num_rows="dynamic",
                        use_container_width=True,
                        column_config={
                            "Пункт": st.column_config.TextColumn(
                                "Пункт", width="large",
                                help="Например: коробка для ..., ПкЦБ крюки"),
                            "Email": st.column_config.TextColumn(
                                "Email", help="Один или несколько адресов через запятую"),
                        },
                        key=f"extra_items_editor_{car_id}",
                    )

                    _items_to_save = []
                    if isinstance(_edited_extra, pd.DataFrame) and not _edited_extra.empty:
                        for _, _er in _edited_extra.iterrows():
                            _item = str(_er.get("Пункт") or "").strip()
                            _email = str(_er.get("Email") or "").strip()
                            if _item or _email:
                                _items_to_save.append({"item": _item, "email": _email})

                    st.markdown("**📎 Вложения к письму (PDF/JPG):**")
                    _uploaded_extra = st.file_uploader(
                        "Прикрепить изображения товара/документов",
                        type=["pdf", "jpg", "jpeg"],
                        accept_multiple_files=True,
                        key=f"extra_files_{car_id}",
                        help="Файлы будут прикреплены к каждому письму об этом авто",
                    )
                    _attachments = []
                    for _uf in _uploaded_extra or []:
                        _attachments.append({
                            "name": _uf.name,
                            "data": _uf.getvalue(),
                            "mime": _uf.type or "application/octet-stream",
                        })
                    if _attachments:
                        _total_mb = sum(len(_a["data"]) for _a in _attachments) / (1024 * 1024)
                        st.caption(f"Вложений: {len(_attachments)} — "
                                   + ", ".join(_a["name"] for _a in _attachments)
                                   + f" ({_total_mb:.1f} МБ)")
                        if _total_mb > 20:
                            st.warning("⚠️ Вложения больше 20 МБ — почтовый сервер "
                                       "может отклонить письмо.")

                    _col_x1, _col_x2 = st.columns(2)
                    with _col_x1:
                        if st.button("💾 Сохранить список", key=f"btn_save_extra_{car_id}"):
                            save_car_extra_items(car_id, _items_to_save)
                            st.success("✅ Список переданного сохранён.")
                            sync_db_to_github()
                            st.rerun()
                    with _col_x2:
                        if st.button("📧 Отправить письмо", key=f"btn_send_extra_{car_id}",
                                     type="primary"):
                            save_car_extra_items(car_id, _items_to_save)
                            _res = send_extra_items_email(car_id, _items_to_save,
                                                          attachments=_attachments)
                            if _res["sent"]:
                                st.success(f"✅ Отправлено писем: {_res['sent']}.")
                            if _res["failed"]:
                                st.error("❌ Не удалось отправить: " + ", ".join(_res["failed"]))
                            if _res["invalid"]:
                                _bad = "; ".join(
                                    f"{b['item'] or '—'} → {b['email'] or '—'}"
                                    for b in _res["invalid"])
                                st.warning("⚠️ Пропущены строки без пункта или с некорректным "
                                           f"e-mail: {_bad}")
                            if _res["sent"] or _res["failed"]:
                                sync_db_to_github()

                    st.markdown("---")

                    # ---- Файл «Товар прибыл на склад Алматы» ----
                    st.markdown("**📊 Товар прибыл на склад Алматы (XLS):**")
                    st.caption("Файл отправится на e-mail при отметке прибытия и будет доступен "
                               "для скачивания в мини-таблице «Авто в пути» и на странице «Прибытие».")

                    _goods = get_car_goods_file(car_id)
                    if _goods is not None:
                        _g_kb = len(_goods["content"]) / 1024
                        _g_state = (f", отправлен {_goods['emailed_at']}"
                                    if _goods["emailed_at"] else ", ещё не отправлялся")
                        st.caption(f"📎 {_goods['filename']} — {_goods['rows_count']} поз., "
                                   f"{_g_kb:.0f} КБ (загружен {_goods['added_at']}){_g_state}")
                        _gc1, _gc2 = st.columns(2)
                        with _gc1:
                            st.download_button(
                                "⬇️ Скачать файл",
                                data=_goods["content"],
                                file_name=_goods["filename"] or f"Товар_прибыл_авто_{car_id}.xlsx",
                                mime=goods_mime_for(_goods["filename"]),
                                key=f"goods_dl_{car_id}",
                            )
                        with _gc2:
                            if st.button("🗑️ Удалить файл", key=f"goods_del_{car_id}"):
                                delete_car_goods_file(car_id)
                                st.success(f"Файл товара авто #{car_id} удалён.")
                                sync_db_to_github()
                                st.rerun()
                    else:
                        st.caption("📭 Файл товара не загружен.")

                    _goods_up = st.file_uploader(
                        "Загрузить/заменить XLS «Товар прибыл на склад Алматы»",
                        type=["xlsx", "xls"],
                        key=f"goods_up_{car_id}",
                    )
                    if _goods_up is not None:
                        _g_rows = read_goods_xls_rows(_goods_up.getvalue(), _goods_up.name)
                        if st.button(f"💾 Прикрепить файл ({_g_rows} поз.)",
                                     key=f"goods_save_{car_id}", type="primary"):
                            save_car_goods_file(car_id, _goods_up.name,
                                                _goods_up.getvalue(), _g_rows)
                            st.success(f"✅ Файл «{_goods_up.name}» прикреплён к авто #{car_id} "
                                       f"({_g_rows} позиций).")
                            sync_db_to_github()
                            st.rerun()

                    st.markdown("---")

                    # ---- Отметка прибытия ----
                    st.markdown("**✅ Отметка прибытия:**")
                    col_arr1, col_arr2, col_arr3 = st.columns([2, 1, 1])
                    with col_arr1:
                        fact_arr = st.date_input(f"Фактическая дата прибытия авто #{car_id}", key=f"fact_arr_{car_id}")
                    with col_arr2:
                        if st.button("✅ Отметить прибытие", key=f"btn_arrive_{car_id}", type="primary"):
                            _arr_date = fact_arr.strftime('%d.%m.%Y')
                            affected = mark_car_arrived(car_id, _arr_date)
                            _msg = (f"✅ Авто #{car_id} прибыло на склад Алматы ({_arr_date}). "
                                    f"Перенесено счетов в «Прибыл на склад Алматы»: {affected}.")
                            # Файл «Товар прибыл на склад Алматы» → письмо,
                            # затем авто с файлом доступно на странице «Прибытие»
                            _arr_goods = get_car_goods_file(car_id)
                            if _arr_goods is not None:
                                if send_goods_arrival_email(car_id, _arr_date, _arr_goods):
                                    _msg += (f" 📧 Файл «{_arr_goods['filename']}» "
                                             "отправлен на e-mail.")
                                else:
                                    _msg += (" ⚠️ Письмо с файлом товара не отправлено — "
                                             "файл можно скачать на странице «Прибытие».")
                            st.session_state["_arrive_msg"] = _msg
                            sync_db_to_github()
                            st.rerun()
                    with col_arr3:
                        if st.button("🗑️ Удалить", key=f"btn_del_car_{car_id}"):
                            delete_car_by_id(car_id)
                            sync_db_to_github()
                            st.rerun()

    # ---------------- ВКЛАДКА: АЛМАТЫ ----------------
    with tab_almaty:
        st.markdown("### 🏢 Счета на складе Алматы")
        st.caption("Счета сгруппированы по прибывшим авто. Проставьте дату «Расценен» (можно массово) — статус изменится на «Готов к отгрузке клиенту».")

        almaty_invoices = get_invoices_by_filters(status_list=["Прибыл на склад Алматы", "Готов к отгрузке клиенту"])

        if almaty_invoices.empty:
            st.info("📭 Нет счетов на складе Алматы.")
        else:
            st.markdown(f"**Всего счетов: {len(almaty_invoices)}**")

            arrived_cars = get_arrived_cars()
            invoices_by_car = {}
            no_car_invoices = almaty_invoices[almaty_invoices['auto_id'].isna() | (almaty_invoices['auto_id'] == 0) | (almaty_invoices['auto_id'] == '')]
            for _, inv in almaty_invoices.iterrows():
                aid = inv.get('auto_id')
                try:
                    aid = int(aid) if aid is not None and str(aid).strip() not in ('', 'nan', 'None') else None
                except Exception:
                    aid = None
                if aid is None:
                    continue
                invoices_by_car.setdefault(aid, []).append(inv)

            car_map = {int(c['id']): c for _, c in arrived_cars.iterrows()} if not arrived_cars.empty else {}

            def _render_almaty_car_table(car_id, car_row, df_car, expanded=False):
                flag = "🇷🇺" if "росс" in str(car_row.get('country', '')).lower() or "рф" in str(car_row.get('country', '')).lower() else "🇧🇾"
                fact_arr = car_row.get('fact_arrival_date', '-') or '-'
                header = f"{flag} Авто #{car_id} | Прибытие: {fact_arr} | {car_row.get('location', '-')} | {car_row.get('country', '-')}"

                with st.expander(header, expanded=expanded):
                    docs_list = [d.strip() for d in str(car_row.get('doc_number', '')).split("\n") if d.strip()]
                    rkz_list = [d.strip() for d in str(car_row.get('rkz_number', '')).split("\n") if d.strip()]
                    linked_doc_numbers = get_car_invoice_doc_numbers(car_id)
                    auto_rkz_list = [d for d in linked_doc_numbers if d not in rkz_list]
                    combined_rkz = rkz_list + auto_rkz_list

                    rename_map_alm = {
                        'id': 'ID', 'doc_number': '№ счета', 'invoice_date': 'Дата счета',
                        'client': 'Клиент', 'warehouse': 'Склад', 'fact_arrival': 'Дата прибытия',
                        'rated_date': 'Расценен', 'status': 'Статус', 'note': 'Примечание',
                        'advert': 'Реклама',
                    }
                    disp = df_car.rename(columns={k: v for k, v in rename_map_alm.items() if k in df_car.columns})
                    for col in ['№ счета', 'Дата счета', 'Клиент', 'Склад', 'Дата прибытия', 'Расценен', 'Статус', 'Примечание', 'Реклама']:
                        if col in disp.columns:
                            disp[col] = disp[col].fillna('').astype(str)
                    _sa_ver_key = f"sel_all_alm_ver_{car_id}"

                    def _alm_toggle_all(_cid=car_id):
                        _vk = f"sel_all_alm_ver_{_cid}"
                        st.session_state[_vk] = int(st.session_state.get(_vk, 0)) + 1

                    sel_all_alm = st.checkbox(
                        "☑️ Отметить все счета этого авто", value=False,
                        key=f"sel_all_alm_{car_id}", on_change=_alm_toggle_all,
                        help="Одна галочка отмечает все строки; любую строку можно снять отдельно")

                    disp.insert(0, '✅ Отметка', bool(sel_all_alm))
                    disp.insert(1, '🗑️ Удалить', False)
                    available = [c for c in ['✅ Отметка', '🗑️ Удалить', 'ID', '№ счета', 'Дата счета', 'Клиент', 'Склад',
                                              'Дата прибытия', 'Расценен', 'Статус', 'Реклама', 'Примечание'] if c in disp.columns]
                    disp = disp[available]

                    # Версия в ключе: при переключении «Отметить все» редактор
                    # пересоздаётся и показывает новые галочки.
                    _sa_ver = int(st.session_state.get(_sa_ver_key, 0))
                    editor_key = f"editor_almaty_{car_id}_{_sa_ver}"
                    edited = st.data_editor(
                        disp,
                        column_config={
                            '✅ Отметка': st.column_config.CheckboxColumn(),
                            '🗑️ Удалить': st.column_config.CheckboxColumn(help="Отметьте для удаления"),
                            'ID': st.column_config.NumberColumn(disabled=True),
                            '№ счета': st.column_config.TextColumn(disabled=True),
                            'Дата счета': st.column_config.TextColumn(disabled=True),
                            'Клиент': st.column_config.TextColumn(disabled=True),
                            'Склад': st.column_config.TextColumn(disabled=True),
                            'Дата прибытия': st.column_config.TextColumn(disabled=True),
                            'Реклама': st.column_config.TextColumn(disabled=True),
                            'Расценен': st.column_config.TextColumn(help="ДД.ММ.ГГГГ — при заполнении статус → «Готов к отгрузке клиенту»"),
                            'Статус': st.column_config.SelectboxColumn(
                                options=["Прибыл на склад Алматы", "Готов к отгрузке клиенту"],
                                disabled=True,
                            ),
                            'Примечание': st.column_config.TextColumn(),
                        },
                        use_container_width=True, hide_index=True,
                        num_rows="fixed", key=editor_key
                    )

                    row_to_id = {pos: int(df_car.iloc[pos]['id']) for pos in range(len(df_car))}

                    selected_ids = []
                    to_del_ids = []
                    for pos in range(len(df_car)):
                        row = edited.iloc[pos] if pos < len(edited) else None
                        if row is None:
                            continue
                        if bool(row.get('✅ Отметка', False)):
                            selected_ids.append(row_to_id.get(pos))
                        if bool(row.get('🗑️ Удалить', False)):
                            to_del_ids.append(row_to_id.get(pos))

                    col_r1, col_r2 = st.columns([1, 2])
                    with col_r1:
                        mass_rated = st.date_input("📅 Дата расценки (для отмеченных)", value=None, key=f"mass_rated_{car_id}")
                    with col_r2:
                        st.write("")

                    col_b1, col_b2, col_b3 = st.columns([1, 1, 1])
                    with col_b1:
                        if st.button(f"🗑️ Удалить ({len(to_del_ids)} шт.)", key=f"btn_del_alm_{car_id}"):
                            if not to_del_ids:
                                st.warning("Отметьте счета галочкой «🗑️ Удалить».")
                            else:
                                for inv_id in to_del_ids:
                                    delete_invoice_by_id(inv_id)
                                st.toast(f"✅ Удалено: {len(to_del_ids)} счетов.", icon="🗑️")
                                sync_db_to_github()
                                st.rerun()
                    with col_b2:
                        if st.button(f"📝 Применить дату расценки ({len(selected_ids)} шт.)", key=f"btn_rated_{car_id}"):
                            if not selected_ids:
                                st.warning("Отметьте счета галочкой «✅ Отметка».")
                            elif not mass_rated:
                                st.warning("Укажите дату расценки.")
                            else:
                                rated_str = mass_rated.strftime('%d.%m.%Y')
                                rows = [{'id': i, 'rated_date': rated_str, 'status': 'Готов к отгрузке клиенту'}
                                        for i in selected_ids]
                                update_invoices_batch(pd.DataFrame(rows))
                                st.success(f"✅ {len(rows)} счетов → «Готов к отгрузке клиенту» (расценен: {rated_str}).")
                                sync_db_to_github()
                                st.rerun()
                    with col_b3:
                        if st.button(f"💾 Сохранить ({len(df_car)} шт.)", type="primary", key=f"btn_save_alm_{car_id}"):
                            for inv_id in to_del_ids:
                                delete_invoice_by_id(inv_id)
                            rows = []
                            for pos in range(len(df_car)):
                                inv_id = row_to_id.get(pos)
                                if inv_id is None or inv_id in to_del_ids:
                                    continue
                                changes = edited_rows.get(pos, {})
                                rated_val = changes.get('Расценен')
                                note_val = changes.get('Примечание')
                                new_status = None
                                if rated_val is not None:
                                    rated_str = str(rated_val).strip()
                                    new_status = 'Готов к отгрузке клиенту' if rated_str else 'Прибыл на склад Алматы'
                                upd_row = {'id': inv_id}
                                if rated_val is not None:
                                    upd_row['rated_date'] = str(rated_val)
                                if new_status:
                                    upd_row['status'] = new_status
                                if note_val is not None:
                                    upd_row['note'] = note_val
                                rows.append(upd_row)
                            if rows:
                                update_invoices_batch(pd.DataFrame(rows))
                            deleted_msg = f" Удалено: {len(to_del_ids)}." if to_del_ids else ""
                            st.toast(f"✅ Сохранено!{deleted_msg}", icon="💾")
                            sync_db_to_github()
                            st.rerun()

                    st.markdown("---")
                    col_d1, col_d2 = st.columns(2)
                    with col_d1:
                        st.caption(f"📋 ПкЦБ ({len(docs_list)}):")
                        if docs_list:
                            st.code("\n".join(docs_list), language="")
                    with col_d2:
                        st.caption(f"📑 № РКЗ (СЧКЗ) — всего {len(combined_rkz)} "
                                   f"(ручных: {len(rkz_list)}, из счетов: {len(auto_rkz_list)}):")
                        if combined_rkz:
                            st.code("\n".join(combined_rkz), language="")

                    st.markdown("---")
                    st.markdown(f"**📬 Email-рассылка по авто #{car_id}:**")
                    col_e1, col_e2, col_e3 = st.columns([3, 1, 1])
                    with col_e1:
                        _saved_emails = get_email_recipients()
                        _picked_emails = st.multiselect(
                            "Адресаты (сохранённые):", _saved_emails,
                            default=_saved_emails, key=f"alm_saved_{car_id}",
                            help="Список запоминается после каждой отправки")
                        _new_emails = st.text_input(
                            "Или новые адреса через запятую:", value="",
                            key=f"alm_email_{car_id}",
                            help="Новые адреса запомнятся для следующего раза")
                        notify_eml = ", ".join(
                            list(_picked_emails)
                            + [e.strip() for e in _new_emails.split(",") if e.strip()])
                    with col_e2:
                        if st.button("📬 Прибыл", key=f"btn_em_arr_{car_id}"):
                            # Файл идёт по данному авто: только счета и ПкЦБ
                            df_sub = df_car[df_car['status'] == "Прибыл на склад Алматы"]
                            with st.spinner("Отправка..."):
                                ok = send_status_email("Прибыл на склад Алматы", notify_eml, invoices_df=df_sub)
                            if ok:
                                st.success("✅ Письмо отправлено!")
                                # send_status_email запомнил адресатов в БД —
                                # синхронизируем, чтобы не потерялись
                                sync_db_to_github()
                    with col_e3:
                        if st.button("📬 Готов", key=f"btn_em_ready_{car_id}"):
                            df_sub = df_car[df_car['status'] == "Готов к отгрузке клиенту"]
                            with st.spinner("Отправка..."):
                                ok = send_status_email("Готов к отгрузке клиенту", notify_eml, invoices_df=df_sub)
                            if ok:
                                st.success("✅ Письмо отправлено!")
                                sync_db_to_github()

            # --- Сводная таблица авто (компактно): счета открываются только
            # у выбранного авто — вместо длинного списка expander-ов ---
            _sum_rows = []
            _sum_meta = []  # (car_id, car_row, df_car) по строкам сводной таблицы
            for car_id, car_row in car_map.items():
                df_car = pd.DataFrame(invoices_by_car.get(car_id, []))
                if df_car.empty:
                    continue
                _flag = "🇷🇺" if ("росс" in str(car_row.get('country', '')).lower()
                                  or "рф" in str(car_row.get('country', '')).lower()) else "🇧🇾"
                _ready = int((df_car["status"] == "Готов к отгрузке клиенту").sum()) \
                    if "status" in df_car.columns else 0
                _sum_rows.append({
                    "Авто": f"{_flag} #{car_id}",
                    "📅 Прибытие": str(car_row.get('fact_arrival_date', '') or '—'),
                    "📍 Локация": str(car_row.get('location', '') or '—'),
                    "🌐": str(car_row.get('country', '') or '—'),
                    "📦 Счетов": len(df_car),
                    "✅ Готов": _ready,
                })
                _sum_meta.append((car_id, car_row, df_car))
            other_car_ids = [aid for aid in invoices_by_car.keys() if aid not in car_map]
            for aid in other_car_ids:
                df_car = pd.DataFrame(invoices_by_car.get(aid, []))
                if df_car.empty:
                    continue
                _ready = int((df_car["status"] == "Готов к отгрузке клиенту").sum()) \
                    if "status" in df_car.columns else 0
                _sum_rows.append({
                    "Авто": f"❔ #{aid}",
                    "📅 Прибытие": "—",
                    "📍 Локация": "данные авто удалены",
                    "🌐": "—",
                    "📦 Счетов": len(df_car),
                    "✅ Готов": _ready,
                })
                _sum_meta.append((aid, {'country': '', 'fact_arrival_date': '', 'location': '',
                                        'doc_number': '', 'rkz_number': ''}, df_car))
            if not no_car_invoices.empty:
                _ready = int((no_car_invoices["status"] == "Готов к отгрузке клиенту").sum()) \
                    if "status" in no_car_invoices.columns else 0
                _sum_rows.append({
                    "Авто": "🚫 Без авто",
                    "📅 Прибытие": "—",
                    "📍 Локация": "—",
                    "🌐": "—",
                    "📦 Счетов": len(no_car_invoices),
                    "✅ Готов": _ready,
                })
                _sum_meta.append((0, {'country': '', 'fact_arrival_date': '', 'location': '',
                                      'doc_number': '', 'rkz_number': ''},
                                  no_car_invoices.reset_index(drop=True)))

            st.caption("☑ Кликните по строке авто — откроются его счета:")
            _sum_event = st.dataframe(
                pd.DataFrame(_sum_rows), hide_index=True, use_container_width=True,
                on_select="rerun", selection_mode="single-row",
                key="almaty_cars_summary",
                column_config={
                    "Авто": st.column_config.TextColumn(width="small"),
                    "📅 Прибытие": st.column_config.TextColumn(width="small", help="Дата прибытия на склад Алматы"),
                    "📍 Локация": st.column_config.TextColumn(width="small"),
                    "🌐": st.column_config.TextColumn(width="small", help="Страна"),
                    "📦 Счетов": st.column_config.NumberColumn(width="small"),
                    "✅ Готов": st.column_config.NumberColumn(width="small", help="Статус «Готов к отгрузке клиенту»"),
                },
            )
            if _sum_event.selection.rows:
                _sel_car_id, _sel_car_row, _sel_df = _sum_meta[int(_sum_event.selection.rows[0])]
                st.markdown("---")
                _render_almaty_car_table(_sel_car_id, _sel_car_row, _sel_df, expanded=True)

            st.markdown("---")
            st.markdown("### 📥 Загрузка файла отгрузок из 1С")
            st.caption("Вариант 1 — полная таблица из 1С (счета, отсутствующие в файле → «Отказ»). "
                       "Вариант 2 — сокращённые файлы «отгружено клиенту» + «отказ» (только счета из файлов). "
                       "Рейсы со словами Внуково / Брикета / Дроздово → статус остаётся «Готов к отгрузке клиенту». "
                       "Строки 1С со статусом ≠ «Отгружен» игнорируются. "
                       "В предпросмотре можно снять галочку, удалить строку, сменить статус или исправить рейс.")

            load_mode = st.radio(
                "Вариант загрузки:",
                ["Полная таблица из 1С (один файл)",
                 "Сокращённые файлы: «отгружено клиенту» + «отказ»"],
                index=0, horizontal=True, key="radio_almaty_load_mode",
            )

            uploads = []
            if load_mode == "Полная таблица из 1С (один файл)":
                f_full = st.file_uploader("Перетащите файл Excel из 1С:", type=["xlsx", "xls"], key="uploader_almaty_ship")
                if f_full is not None:
                    uploads.append(f_full)
            else:
                f_sh = st.file_uploader("Файл «отгружено клиенту»:", type=["xlsx", "xls"], key="uploader_almaty_ship_short")
                f_rj = st.file_uploader("Файл «отказ»:", type=["xlsx", "xls"], key="uploader_almaty_rej_short")
                if f_sh is not None:
                    uploads.append(f_sh)
                if f_rj is not None:
                    uploads.append(f_rj)

            if uploads:
                try:
                    def _read_raw(fobj):
                        try:
                            return pd.read_excel(fobj, header=None, engine='xlrd')
                        except Exception:
                            return pd.read_excel(fobj, header=None)

                    def _fix_enc(t):
                        if pd.isna(t):
                            return ""
                        t = str(t).strip()
                        try:
                            return t.encode("cp1252").decode("cp1251")
                        except Exception:
                            return t

                    def _clean_file(fobj, label):
                        rdf = _read_raw(fobj).dropna(how="all").reset_index(drop=True)
                        if rdf.empty:
                            return rdf
                        header_idx = 0
                        for i in range(min(5, len(rdf))):
                            rv = [str(v) for v in rdf.iloc[i].tolist()]
                            if "номер" in " ".join(rv).lower() and "дата" in " ".join(rv).lower():
                                header_idx = i
                                break
                        rdf = rdf.iloc[header_idx + 1:].reset_index(drop=True)
                        rdf.columns = list(range(1, len(rdf.columns) + 1))
                        if 1 in rdf.columns:
                            rdf = rdf[rdf[1].notna() & (rdf[1].astype(str).str.strip() != "")].reset_index(drop=True)
                        if 9 in rdf.columns:
                            before_count = len(rdf)
                            rdf = rdf[~rdf[9].astype(str).str.lower().str.contains("алматы", na=False)].reset_index(drop=True)
                            st.caption(f"[{label}] Отфильтровано строк со склада «Алматы»: {before_count - len(rdf)}. Осталось: {len(rdf)}.")
                        for col in [1, 2, 3, 4, 5, 7, 9]:
                            if col in rdf.columns:
                                rdf[col] = rdf[col].apply(_fix_enc)
                        return rdf

                    parsed_frames = []
                    for fobj in uploads:
                        _label = getattr(fobj, "name", "файл")
                        _cdf = _clean_file(fobj, _label)
                        if not _cdf.empty:
                            parsed_frames.append((_label, _cdf))

                    if not parsed_frames:
                        st.error("В файле(ах) нет строк с номерами счетов.")
                    else:
                        raw_df = pd.concat([f for _, f in parsed_frames], ignore_index=True)

                        # Сокращённый режим: файл, в имени которого есть «отказ», — источник отказа
                        short_mode = load_mode.startswith("Сокращённые")

                        file_rows = []
                        for _label, _cdf in parsed_frames:
                            is_reject_file = short_mode and "отказ" in str(_label).lower()
                            for _, r in _cdf.iterrows():
                                doc_num = str(r.get(1, "")).strip()
                                if not doc_num:
                                    continue
                                file_rows.append({
                                    "doc_number": doc_num,
                                    "trip_name": str(r.get(3, "")).strip(),
                                    "trip_date": str(r.get(4, "")).strip(),
                                    "status_1c": str(r.get(5, "")).strip(),
                                    "is_reject_file": bool(is_reject_file),
                                })

                        almaty_ready = get_invoices_by_filters(status_list=["Прибыл на склад Алматы", "Готов к отгрузке клиенту"])
                        today_str = datetime.date.today().strftime('%d.%m.%Y')

                        # Правила: рейс с Внуково/Брикета/Дроздово → статус не меняем,
                        # счёта нет в файле → «Отказ», остальные → «Отгружено клиенту».
                        cls = classify_almaty_upload(
                            almaty_ready, pd.DataFrame(file_rows), short_mode=short_mode)
                        ignored_rows = cls["ignored_rows"]
                        ignored_status_docs = cls["ignored_only_docs"]
                        stay_rows = cls["stay"]
                        shipped_rows = [
                            {**row, "status": "Отгружено клиенту",
                             "final_trip_name": row["trip_name"],
                             "final_trip_date": row["trip_date"],
                             "delivery_date_to_client": today_str}
                            for row in cls["shipped"]
                        ]
                        reject_rows = [
                            {**row, "status": "Отказ", "reject_date": today_str}
                            for row in cls["rejected"]
                        ]

                        # --- ПРЕДПРОСМОТР: редактируемый, изменения применяются только после подтверждения ---
                        prev_rows = []
                        for row in shipped_rows:
                            prev_rows.append({
                                'ID': int(row['id']),
                                '№ счета': row['doc_number'],
                                'Целевой статус': 'Отгружено клиенту',
                                'Рейс': row['final_trip_name'],
                                'Дата рейса': row['final_trip_date'],
                            })
                        for row in reject_rows:
                            prev_rows.append({
                                'ID': int(row['id']),
                                '№ счета': row['doc_number'],
                                'Целевой статус': 'Отказ',
                                'Рейс': '',
                                'Дата рейса': '',
                            })
                        for row in stay_rows:
                            prev_rows.append({
                                'ID': int(row['id']),
                                '№ счета': row['doc_number'],
                                'Целевой статус': 'Готов к отгрузке клиенту',
                                'Рейс': row['trip_name'],
                                'Дата рейса': row['trip_date'],
                            })
                        df_prev = pd.DataFrame(
                            prev_rows,
                            columns=['ID', '№ счета', 'Целевой статус', 'Рейс', 'Дата рейса'],
                        )
                        df_prev.insert(0, '✅ Применить', True)

                        if ignored_rows:
                            st.caption(f"ℹ️ Строк 1С со статусом ≠ «Отгружен» проигнорировано: {ignored_rows} "
                                       f"(счетов без строки «Отгружен»: {len(ignored_status_docs)}) — "
                                       f"такие счета не обрабатываются, их статус не меняется.")
                        if stay_rows:
                            st.caption(f"🏢 Рейсы со словами Внуково / Брикета / Дроздово: {len(stay_rows)} счёт(ов) "
                                       f"остаются в статусе «Готов к отгрузке клиенту» (без изменений).")

                        st.markdown("##### 👀 Предпросмотр (изменения ещё НЕ применены)")
                        st.caption("Снимите галочку или удалите строку — счёт останется без изменений. "
                                   "Можно сменить «Целевой статус» и исправить «Рейс»/«Дату рейса».")

                        edited_prev = st.data_editor(
                            df_prev, hide_index=True, num_rows="dynamic",
                            use_container_width=True,
                            column_config={
                                '✅ Применить': st.column_config.CheckboxColumn('✅ Применить', default=True),
                                'ID': st.column_config.NumberColumn('ID', disabled=True),
                                '№ счета': st.column_config.TextColumn('№ счета', disabled=True),
                                'Целевой статус': st.column_config.SelectboxColumn(
                                    'Целевой статус',
                                    options=['Отгружено клиенту', 'Отказ', 'Готов к отгрузке клиенту']),
                                'Рейс': st.column_config.TextColumn('Рейс'),
                                'Дата рейса': st.column_config.TextColumn('Дата рейса'),
                            },
                            key="ed_almaty_preview",
                        )

                        ship_cnt = rej_cnt = stay_cnt = 0
                        if not edited_prev.empty:
                            _mask = edited_prev['✅ Применить'].fillna(False).astype(bool)
                            ship_cnt = int((_mask & (edited_prev['Целевой статус'] == 'Отгружено клиенту')).sum())
                            rej_cnt = int((_mask & (edited_prev['Целевой статус'] == 'Отказ')).sum())
                            stay_cnt = int((_mask & (edited_prev['Целевой статус'] == 'Готов к отгрузке клиенту')).sum())

                        if st.button(
                            f"✅ Применить ({ship_cnt} отгружено, {rej_cnt} отказ, {stay_cnt} без изменений)",
                            type="primary", key="btn_apply_almaty_ship",
                        ):
                            upd_ship = []
                            upd_rej = []
                            if not edited_prev.empty:
                                for _, r in edited_prev.iterrows():
                                    ap = r.get('✅ Применить')
                                    if pd.isna(ap) or not bool(ap):
                                        continue
                                    try:
                                        inv_id = int(float(r['ID']))
                                    except (TypeError, ValueError):
                                        continue
                                    new_status = str(r.get('Целевой статус') or '').strip()
                                    if new_status == 'Отгружено клиенту':
                                        upd_ship.append({
                                            'id': inv_id,
                                            'status': 'Отгружено клиенту',
                                            'final_trip_name': str(r.get('Рейс') or ''),
                                            'final_trip_date': str(r.get('Дата рейса') or ''),
                                            'delivery_date_to_client': today_str,
                                        })
                                    elif new_status == 'Отказ':
                                        upd_rej.append({
                                            'id': inv_id,
                                            'status': 'Отказ',
                                            'reject_date': today_str,
                                        })
                                    # 'Готов к отгрузке клиенту' — оставляем без изменений
                            if upd_ship:
                                update_invoices_batch(pd.DataFrame(upd_ship))
                            if upd_rej:
                                update_invoices_batch(pd.DataFrame(upd_rej))

                            msg_parts = []
                            if upd_ship:
                                msg_parts.append(f"{len(upd_ship)} → «Отгружено клиенту»")
                            if upd_rej:
                                msg_parts.append(f"{len(upd_rej)} → «Отказ»")
                            if stay_cnt:
                                msg_parts.append(f"{stay_cnt} остаются «Готов к отгрузке клиенту»")
                            if msg_parts:
                                st.success(f"✅ Обработано: {', '.join(msg_parts)}.")
                            else:
                                st.info("Не выбрано ни одного счета (галочки сняты).")
                            sync_db_to_github()
                            st.rerun()
                except Exception as e:
                    st.error(f"Не удалось обработать файл: {e}")

    # ---------------- ВКЛАДКА: ОТГРУЖЕНО КЛИЕНТУ ----------------
    with tab_shipped:
        st.markdown("### 📦 Счета со статусом «Отгружено клиенту»")
        st.caption("Счета переходят сюда после загрузки файла отгрузок из 1С на вкладке «Прибыл на склад Алматы».")

        shipped_invoices = get_invoices_by_filters(status_list=["Отгружено клиенту"])
        if shipped_invoices.empty:
            st.info("📭 Нет отгруженных счетов.")
        else:
            st.markdown(f"**Всего: {len(shipped_invoices)}**")
            rename_map_ship = {
                'id': 'ID', 'doc_number': '№ счета', 'invoice_date': 'Дата счета',
                'client': 'Клиент', 'warehouse': 'Склад', 'fact_arrival': 'Дата прибытия',
                'final_trip_name': 'Рейс (отгрузка)', 'final_trip_date': 'Дата рейса',
                'delivery_date_to_client': 'Дата отгрузки клиенту', 'status': 'Статус', 'note': 'Примечание',
                'advert': 'Реклама',
            }
            disp = shipped_invoices.rename(columns={k: v for k, v in rename_map_ship.items() if k in shipped_invoices.columns})
            for col in ['№ счета', 'Дата счета', 'Клиент', 'Склад', 'Дата прибытия', 'Рейс (отгрузка)', 'Дата рейса', 'Статус', 'Примечание', 'Реклама']:
                if col in disp.columns:
                    disp[col] = disp[col].fillna('').astype(str)
            available = [c for c in ['ID', '№ счета', 'Дата счета', 'Клиент', 'Склад', 'Дата прибытия',
                                      'Рейс (отгрузка)', 'Дата рейса', 'Статус', 'Реклама', 'Примечание'] if c in disp.columns]
            disp = disp[available]
            st.dataframe(disp, use_container_width=True, hide_index=True)

            output = BytesIO()
            with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                disp.to_excel(writer, index=False, sheet_name='Отгружено клиенту')
            st.download_button(
                label="🟠 Выгрузить в Excel",
                data=output.getvalue(),
                file_name=f"Отгружено_клиенту_{today_dt}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

    # ---------------- ВКЛАДКА: ОТКАЗ ----------------
    with tab_reject:
        st.markdown("### ❌ Счета со статусом «Отказ»")
        st.caption("Счета, отсутствующие в файле отгрузок из 1С → клиент отказался. Дата обнаружения отказа фиксируется автоматически.")

        reject_invoices = get_invoices_by_filters(status_list=["Отказ"])
        if reject_invoices.empty:
            st.info("📭 Нет отказов.")
        else:
            st.markdown(f"**Всего: {len(reject_invoices)}**")
            rename_map_rej = {
                'id': 'ID', 'doc_number': '№ счета', 'invoice_date': 'Дата счета',
                'client': 'Клиент', 'warehouse': 'Склад', 'fact_arrival': 'Дата прибытия',
                'rated_date': 'Расценен', 'reject_date': 'Дата отказа',
                'status': 'Статус', 'note': 'Примечание',
                'advert': 'Реклама',
            }
            disp = reject_invoices.rename(columns={k: v for k, v in rename_map_rej.items() if k in reject_invoices.columns})
            for col in ['№ счета', 'Дата счета', 'Клиент', 'Склад', 'Дата прибытия', 'Расценен', 'Дата отказа', 'Статус', 'Примечание', 'Реклама']:
                if col in disp.columns:
                    disp[col] = disp[col].fillna('').astype(str)
            available = [c for c in ['ID', '№ счета', 'Дата счета', 'Клиент', 'Склад', 'Дата прибытия',
                                      'Расценен', 'Дата отказа', 'Статус', 'Реклама', 'Примечание'] if c in disp.columns]
            disp = disp[available]
            st.dataframe(disp, use_container_width=True, hide_index=True)

            output = BytesIO()
            with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                disp.to_excel(writer, index=False, sheet_name='Отказ')
            st.download_button(
                label="🟠 Выгрузить в Excel",
                data=output.getvalue(),
                file_name=f"Отказ_{today_dt}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

    # ---------------- ВКЛАДКА: РЕДАКТОР БД ----------------
    with tab_db:
        st.markdown("### 🗄️ Ручное редактирование базы данных")
        st.caption("Добавляйте недостающие счета вручную. Заполняйте поля и нажимайте «Добавить». Для удаления — отметьте галочку в таблице ниже.")

        st.markdown("#### ➕ Добавить новый счёт")
        with st.form("add_invoice_form", clear_on_submit=True):
            col_f1, col_f2, col_f3, col_f4 = st.columns(4)
            with col_f1:
                new_doc = st.text_input("№ счета *", help="Например: CЧКЗ-00240087")
            with col_f2:
                new_inv_date = st.text_input("Дата счета", help="ДД.ММ.ГГГГ")
            with col_f3:
                new_client = st.text_input("Клиент")
            with col_f4:
                new_warehouse = st.selectbox("Склад", ["Внуково", "Брикета", "Дроздово", "Алматы"])

            col_f5, col_f6, col_f7, col_f8 = st.columns(4)
            with col_f5:
                new_pkcb = st.text_input("ПкЦБ")
            with col_f6:
                new_status = st.selectbox("Статус", [
                    "Создан", "В сборке", "В сборке, ожидает разрешения", "В пути",
                    "Задержка поставки", "Прибыл на склад Алматы",
                    "Готов к отгрузке клиенту", "Отгружено клиенту", "Отказ"
                ])
            with col_f7:
                new_plan_ship = st.text_input("Плановая дата отгрузки", help="ДД.ММ.ГГГГ")
            with col_f8:
                new_fact_ship = st.text_input("Дата отгрузки (факт)", help="ДД.ММ.ГГГГ")

            col_f9, col_f10, col_f11, col_f12 = st.columns(4)
            with col_f9:
                new_transit = st.text_input("Транзит (дней)")
            with col_f10:
                new_plan_arr = st.text_input("Плановая дата прибытия", help="ДД.ММ.ГГГГ")
            with col_f11:
                new_fact_arr = st.text_input("Дата прибытия (факт)", help="ДД.ММ.ГГГГ")
            with col_f12:
                new_source = st.selectbox("Источник (лист)", ["Вну", "Бри-Дро", "КЗ разр", "РБ разр", "Алм", "Отгрузки", "ручной"])

            new_note = st.text_input("Примечание")
            new_order = st.text_input("№ заявки")

            perm_col1, perm_col2 = st.columns(2)
            with perm_col1:
                new_perm_rb = st.checkbox("Разрешение РБ")
            with perm_col2:
                new_perm_kz = st.checkbox("Разрешение КЗ")

            submitted = st.form_submit_button("💾 Добавить счёт", type="primary")
            if submitted:
                if not new_doc.strip():
                    st.error("Укажите «№ счета» — обязательное поле.")
                else:
                    save_invoice_to_db({
                        'doc_number': new_doc.strip(),
                        'invoice_date': new_inv_date.strip(),
                        'client': new_client.strip(),
                        'warehouse': new_warehouse,
                        'pkcb': new_pkcb.strip(),
                        'status': new_status,
                        'plan_ship_date': new_plan_ship.strip(),
                        'fact_ship_date': new_fact_ship.strip(),
                        'transit_days': new_transit.strip(),
                        'plan_arrival': new_plan_arr.strip(),
                        'fact_arrival': new_fact_arr.strip(),
                        'source_sheet': new_source,
                        'note': new_note.strip(),
                        'order_number': new_order.strip(),
                        'perm_rb': 1 if new_perm_rb else 0,
                        'perm_kz': 1 if new_perm_kz else 0,
                        'added_by': 'admin_manual',
                    })
                    st.success(f"✅ Счёт {new_doc.strip()} добавлен в БД.")
                    sync_db_to_github()
                    st.rerun()

        st.markdown("---")
        st.markdown("#### 📋 Все счета в БД (редактирование)")

        db_filter_col1, db_filter_col2 = st.columns(2)
        with db_filter_col1:
            db_search = st.text_input("🔍 Поиск по № счета или клиенту:", key="db_search")
        with db_filter_col2:
            _db_status_opts = [
                "Создан", "В сборке", "В сборке, ожидает разрешения", "В пути",
                "Задержка поставки", "Прибыл на склад Алматы",
                "Готов к отгрузке клиенту", "Отгружено клиенту", "Отказ"
            ]
            # Старый статус в session_state убираем, чтобы фильтр работал
            _db_sel = st.session_state.get("db_status_filter")
            if _db_sel:
                _db_valid = [s for s in _db_sel if s in _db_status_opts]
                if _db_valid != _db_sel:
                    st.session_state["db_status_filter"] = _db_valid
            db_status_filter = st.multiselect("Фильтр по статусу:", _db_status_opts,
                                              key="db_status_filter")

        all_invoices = get_all_invoices()
        if not all_invoices.empty:
            if db_search.strip():
                mask = all_invoices['doc_number'].fillna('').astype(str).str.lower().str.contains(db_search.lower()) | \
                       all_invoices['client'].fillna('').astype(str).str.lower().str.contains(db_search.lower())
                all_invoices = all_invoices[mask]
            if db_status_filter:
                all_invoices = all_invoices[all_invoices['status'].isin(db_status_filter)]

            rename_db = {
                'id': 'ID', 'doc_number': '№ счета', 'invoice_date': 'Дата счета',
                'client': 'Клиент', 'warehouse': 'Склад', 'pkcb': 'ПкЦБ', 'status': 'Статус',
                'plan_ship_date': 'Плановая дата отгрузки', 'fact_ship_date': 'Дата отгрузки (факт)',
                'transit_days': 'Транзит (дней)', 'plan_arrival': 'Плановая дата прибытия',
                'fact_arrival': 'Дата прибытия (факт)', 'rated_date': 'Расценен',
                'note': 'Примечание', 'order_number': '№ заявки', 'source_sheet': 'Источник',
                'perm_rb': 'Разрешение РБ', 'perm_kz': 'Разрешение КЗ',
                'advert': 'Реклама',
                'final_trip_name': 'Рейс', 'final_trip_date': 'Дата рейса',
                'delivery_date_to_client': 'Дата отгрузки клиенту', 'reject_date': 'Дата отказа',
            }
            disp = all_invoices.rename(columns={k: v for k, v in rename_db.items() if k in all_invoices.columns})
            disp.insert(0, '🗑️ Удалить', False)
            for col in ['№ счета', 'Дата счета', 'Клиент', 'Склад', 'ПкЦБ', 'Статус',
                        'Плановая дата отгрузки', 'Дата отгрузки (факт)', 'Транзит (дней)',
                        'Плановая дата прибытия', 'Дата прибытия (факт)', 'Расценен',
                        'Примечание', '№ заявки', 'Реклама', 'Источник', 'Рейс', 'Дата рейса',
                        'Дата отгрузки клиенту', 'Дата отказа']:
                if col in disp.columns:
                    disp[col] = disp[col].fillna('').astype(str)

            editable_cols = ['№ счета', 'Дата счета', 'Клиент', 'Склад', 'ПкЦБ', 'Статус',
                             'Плановая дата отгрузки', 'Дата отгрузки (факт)', 'Транзит (дней)',
                             'Плановая дата прибытия', 'Дата прибытия (факт)', 'Расценен',
                             'Примечание', '№ заявки', 'Реклама', 'Рейс', 'Дата рейса', 'Дата отгрузки клиенту', 'Дата отказа']
            available = ['🗑️ Удалить', 'ID'] + [c for c in editable_cols if c in disp.columns] + ['Источник']
            disp = disp[[c for c in available if c in disp.columns]]

            # Ключ редактора зависит от поиска/фильтра: при их смене список строк
            # меняется, а правки привязаны к ПОЗИЦИЯМ строк — старые правки
            # «уехали» бы на другие счета (выглядело как «не срабатывает»).
            _db_flt = f"{db_search.strip().lower()}|{','.join(sorted(db_status_filter))}"
            edited_db = st.data_editor(
                disp,
                column_config={
                    '🗑️ Удалить': st.column_config.CheckboxColumn(help="Отметьте для удаления"),
                    'ID': st.column_config.NumberColumn(disabled=True),
                    '№ счета': st.column_config.TextColumn(),
                    'Дата счета': st.column_config.TextColumn(help="ДД.ММ.ГГГГ"),
                    'Клиент': st.column_config.TextColumn(),
                    'Склад': st.column_config.SelectboxColumn(options=["Внуково", "Брикета", "Дроздово", "Алматы"]),
                    'ПкЦБ': st.column_config.TextColumn(),
                    'Статус': st.column_config.SelectboxColumn(options=[
                        "Создан", "В сборке", "В сборке, ожидает разрешения", "В пути",
                        "Задержка поставки", "Прибыл на склад Алматы",
                        "Готов к отгрузке клиенту", "Отгружено клиенту", "Отказ"
                    ]),
                    'Плановая дата отгрузки': st.column_config.TextColumn(help="ДД.ММ.ГГГГ"),
                    'Дата отгрузки (факт)': st.column_config.TextColumn(help="ДД.ММ.ГГГГ"),
                    'Транзит (дней)': st.column_config.NumberColumn(),
                    'Плановая дата прибытия': st.column_config.TextColumn(help="ДД.ММ.ГГГГ"),
                    'Дата прибытия (факт)': st.column_config.TextColumn(help="ДД.ММ.ГГГГ"),
                    'Расценен': st.column_config.TextColumn(help="ДД.ММ.ГГГГ"),
                    'Примечание': st.column_config.TextColumn(),
                    '№ заявки': st.column_config.TextColumn(),
                    'Реклама': st.column_config.TextColumn(help="Код и фамилия из файла 1С"),
                    'Рейс': st.column_config.TextColumn(),
                    'Дата рейса': st.column_config.TextColumn(help="ДД.ММ.ГГГГ"),
                    'Дата отгрузки клиенту': st.column_config.TextColumn(help="ДД.ММ.ГГГГ"),
                    'Дата отказа': st.column_config.TextColumn(help="ДД.ММ.ГГГГ"),
                    'Источник': st.column_config.TextColumn(disabled=True),
                },
                use_container_width=True, hide_index=True,
                num_rows="fixed", key=f"editor_db_{_db_flt}"
            )

            col_db1, col_db2 = st.columns([1, 2])
            with col_db1:
                if st.button("🗑️ Удалить отмеченные", key="btn_del_db"):
                    to_del = edited_db[edited_db['🗑️ Удалить'] == True]
                    if to_del.empty:
                        st.warning("Отметьте счета галочкой «🗑️ Удалить».")
                    else:
                        for _, row in to_del.iterrows():
                            delete_invoice_by_id(int(row['ID']))
                        st.toast(f"✅ Удалено: {len(to_del)} счетов.", icon="🗑️")
                        # Синхронизация ДО перегон: после st.rerun() скрипт
                        # прерывается и sync не выполнялся — изменения терялись
                        # при пересборке приложения.
                        sync_db_to_github()
                        st.rerun()
            with col_db2:
                if st.button("💾 Сохранить изменения", type="primary", key="btn_save_db"):
                    to_del = edited_db[edited_db['🗑️ Удалить'] == True]
                    for _, row in to_del.iterrows():
                        delete_invoice_by_id(int(row['ID']))
                    to_save = edited_db[edited_db['🗑️ Удалить'] != True].drop(columns=['🗑️ Удалить'])
                    reverse_db = {v: k for k, v in rename_db.items()}
                    upd = to_save.rename(columns=reverse_db)
                    if 'Разрешение РБ' in upd.columns:
                        upd['perm_rb'] = upd['Разрешение РБ'].apply(lambda x: 1 if x in (True, 1, '1', 'True') else 0)
                        upd.drop(columns=['Разрешение РБ'], inplace=True, errors='ignore')
                    if 'Разрешение КЗ' in upd.columns:
                        upd['perm_kz'] = upd['Разрешение КЗ'].apply(lambda x: 1 if x in (True, 1, '1', 'True') else 0)
                        upd.drop(columns=['Разрешение КЗ'], inplace=True, errors='ignore')
                    update_invoices_batch(upd)
                    deleted_msg = f" Удалено: {len(to_del)}." if not to_del.empty else ""
                    st.toast(f"✅ Сохранено!{deleted_msg}", icon="💾")
                    # Синхронизация ДО перегон: после st.rerun() скрипт
                    # прерывается и sync не выполнялся — изменения терялись
                    # при пересборке приложения.
                    sync_db_to_github()
                    st.rerun()
        else:
            st.info("📭 База данных пуста.")

    # ---------------- ВКЛАДКА: АРХИВ ----------------
    with tab_archive:
        st.markdown("### ♻️ Архив счетов")
        st.caption(
            "Старые счета-«закрышки» («Отгружено клиенту» и «Отказ») переносятся из основной базы в архив — "
            "основная база остаётся небольшой и быстрой. Архивные счета не показываются в отчётах, "
            "но всегда доступны здесь: поиск, выгрузка в Excel, восстановление или окончательное удаление."
        )

        # --- Настройка порога и кандидаты ---
        days_archive = st.number_input(
            "Архивировать счета со статусом старше N дней:",
            min_value=1, max_value=365, value=7, step=1, key="days_archive",
            help="Дата отсчёта — «Дата отгрузки клиенту» (для отгруженных) и «Дата отказа» (для отказов).",
        )

        archive_cands = get_archive_candidates(int(days_archive))
        m_c1, m_c2, m_c3, m_c4 = st.columns(4)
        with m_c1:
            st.metric("📦 Кандидатов на архив", len(archive_cands))
        with m_c2:
            st.metric("Отгружено клиенту", len(archive_cands[archive_cands["status"] == "Отгружено клиенту"]) if not archive_cands.empty else 0)
        with m_c3:
            st.metric("Отказ", len(archive_cands[archive_cands["status"] == "Отказ"]) if not archive_cands.empty else 0)
        with m_c4:
            arch_stats = get_archive_stats()
            st.metric("🗂️ Уже в архиве", int(arch_stats["cnt"].sum()) if not arch_stats.empty else 0)

        if not archive_cands.empty:
            with st.expander("👁️ Предпросмотр кандидатов", expanded=False):
                prev = archive_cands.rename(columns={
                    "id": "ID", "doc_number": "№ счета", "invoice_date": "Дата счета",
                    "client": "Клиент", "warehouse": "Склад", "status": "Статус",
                    "delivery_date_to_client": "Дата отгрузки клиенту",
                    "reject_date": "Дата отказа", "archive_date": "Дата архива",
                })
                show_cols = [c for c in ["ID", "№ счета", "Дата счета", "Клиент", "Склад", "Статус",
                                           "Дата отгрузки клиенту", "Дата отказа", "Дата архива"] if c in prev.columns]
                st.dataframe(prev[show_cols], use_container_width=True, hide_index=True)

            col_a1, col_a2 = st.columns([1, 2])
            with col_a1:
                if st.button("📦 Архивировать старые счета", type="primary", key="btn_archive_old"):
                    with st.spinner("Перенос в архив..."):
                        n_archived, n_docs = archive_old_invoices(int(days_archive))
                    if n_archived:
                        st.success(f"✅ В архив перенесено {n_archived} счетов.")
                        sync_db_to_github()
                        st.rerun()
                    else:
                        st.info("Нет счетов, подходящих под условие.")
            with col_a2:
                st.caption("После переноса счета исчезают из основной базы и отчётов, но остаются в архиве — их всегда можно найти здесь и восстановить.")
        else:
            st.info("📭 Кандидатов на архивацию не найдено — база чистая.")

        # --- Просмотр архива ---
        st.markdown("---")
        st.markdown("#### 🔍 Поиск в архиве")

        ar_col1, ar_col2 = st.columns(2)
        with ar_col1:
            ar_search = st.text_input("🔍 № счета или клиент:", key="ar_search")
        with ar_col2:
            ar_status_filter = st.multiselect(
                "Статус:", ["Отгружено клиенту", "Отказ"], key="ar_status_filter"
            )

        df_arch = get_archive_invoices(search=ar_search, status_filter=ar_status_filter or None)

        st.write(f"🗂️ Записей: **{len(df_arch)}**")

        ar_today = datetime.date.today()

        if df_arch.empty:
            st.info("📭 Архив пуст или ничего не найдено по фильтрам.")
        else:
            ar_rename = {
                "id": "ID", "doc_number": "№ счета", "invoice_date": "Дата счета",
                "client": "Клиент", "warehouse": "Склад", "pkcb": "ПкЦБ", "status": "Статус",
                "delivery_date_to_client": "Дата отгрузки клиенту",
                "reject_date": "Дата отказа",
                "final_trip_name": "Рейс (отгрузка)", "final_trip_date": "Дата рейса",
                "archived_at": "Архивирован",
                "advert": "Реклама",
            }
            ar_disp = df_arch.copy()
            ar_disp["archived_at"] = pd.to_datetime(
                ar_disp["archived_at"], errors="coerce"
            ).dt.strftime("%d.%m.%Y")
            ar_disp = ar_disp.rename(columns={k: v for k, v in ar_rename.items() if k in ar_disp.columns})
            for _c in ["№ счета", "Дата счета", "Клиент", "Склад", "ПкЦБ", "Статус",
                        "Дата отгрузки клиенту", "Дата отказа", "Рейс (отгрузка)", "Дата рейса",
                        "Реклама", "Архивирован"]:
                if _c in ar_disp.columns:
                    ar_disp[_c] = ar_disp[_c].fillna("").astype(str)
            ar_disp.insert(0, "♻️ Восстановить", False)
            ar_disp.insert(1, "❌ Удалить", False)
            ar_cols_order = [c for c in ["♻️ Восстановить", "❌ Удалить", "ID", "№ счета", "Дата счета", "Клиент",
                                           "Склад", "ПкЦБ", "Статус", "Реклама", "Дата отгрузки клиенту", "Дата отказа",
                                           "Рейс (отгрузка)", "Дата рейса", "Архивирован"] if c in ar_disp.columns]
            ar_disp = ar_disp[ar_cols_order]

            ar_edited = st.data_editor(
                ar_disp,
                column_config={
                    "♻️ Восстановить": st.column_config.CheckboxColumn(help="Вернуть в основную базу"),
                    "❌ Удалить": st.column_config.CheckboxColumn(help="Окончательно удалить"),
                    "ID": st.column_config.NumberColumn(disabled=True),
                    "№ счета": st.column_config.TextColumn(disabled=True),
                    "Дата счета": st.column_config.TextColumn(disabled=True),
                    "Клиент": st.column_config.TextColumn(disabled=True),
                    "Склад": st.column_config.TextColumn(disabled=True),
                    "ПкЦБ": st.column_config.TextColumn(disabled=True),
                    "Статус": st.column_config.TextColumn(disabled=True),
                    "Реклама": st.column_config.TextColumn(disabled=True),
                    "Дата отгрузки клиенту": st.column_config.TextColumn(disabled=True),
                    "Дата отказа": st.column_config.TextColumn(disabled=True),
                    "Рейс (отгрузка)": st.column_config.TextColumn(disabled=True),
                    "Дата рейса": st.column_config.TextColumn(disabled=True),
                    "Архивирован": st.column_config.TextColumn(disabled=True),
                },
                use_container_width=True, hide_index=True,
                num_rows="fixed", key="editor_archive"
            )

            st.markdown("##### Действия с отмеченными")
            ar_btn1, ar_btn2, ar_btn3 = st.columns([1, 1, 2])
            with ar_btn1:
                if st.button("♻️ Восстановить в базу", key="btn_ar_restore"):
                    to_restore = ar_edited[ar_edited["♻️ Восстановить"] == True]
                    if to_restore.empty:
                        st.warning("Отметьте счета галочкой «♻️ Восстановить».")
                    else:
                        ids = [int(i) for i in to_restore["ID"].tolist()]
                        n_restored = restore_from_archive(ids)
                        st.success(f"✅ Восстановлено в основную базу: {n_restored}")
                        sync_db_to_github()
                        st.rerun()
            with ar_btn2:
                if st.button("❌ Удалить из архива", key="btn_ar_delete"):
                    to_delete = ar_edited[ar_edited["❌ Удалить"] == True]
                    if to_delete.empty:
                        st.warning("Отметьте счета галочкой «❌ Удалить».")
                    else:
                        ids = [int(i) for i in to_delete["ID"].tolist()]
                        n_deleted = delete_archive_rows(ids)
                        st.success(f"✅ Удалено из архива безвозвратно: {n_deleted}")
                        sync_db_to_github()
                        st.rerun()
            with ar_btn3:
                ar_output = BytesIO()
                _ar_cols_excel = [c for c in ["ID", "№ счета", "Дата счета", "Клиент", "Склад", "ПкЦБ",
                                                "Статус", "Дата отгрузки клиенту", "Дата отказа",
                                                "Рейс (отгрузка)", "Дата рейса", "Архивирован"] if c in ar_disp.columns]
                with pd.ExcelWriter(ar_output, engine="xlsxwriter") as _ar_writer:
                    ar_disp[_ar_cols_excel].to_excel(_ar_writer, index=False, sheet_name="Архив")
                st.download_button(
                    label="🟠 Выгрузить архив в Excel",
                    data=ar_output.getvalue(),
                    file_name=f"Архив_счетов_{ar_today}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="btn_ar_excel"
                )

    st.stop()

# ==================== КОНЕЦ АДМИН-ПАНЕЛИ ====================

if current_mode == "Авто в пути":
    show_replenishment_page()
    st.stop()

if current_mode == "Поиск по Клиенту":
    st.session_state.current_report = build_report(
        cols_all, status_list=None,
        invoice_text=invoice_input, client_text=client_input,
        advert_text=advert_input,
        start_dt=start_filter, end_dt=end_filter,
        include_archive=True
    )
    st.session_state.report_name = "Поиск_по_Клиенту"

elif current_mode == "Разрешения":
    st.session_state.current_report = build_report(
        cols_no_finance, status_list=["Создан", "В сборке, ожидает разрешения"],
        invoice_text=invoice_input, client_text=client_input,
        advert_text=advert_input,
        start_dt=start_filter, end_dt=end_filter,
        sort_by="Дата счета", sort_ascending=True
    )
    st.session_state.report_name = "Разрешения"

elif current_mode == "В сборке":
    st.session_state.current_report = build_report(
        cols_no_finance, status_list=["Создан", "В сборке"],
        invoice_text=invoice_input, client_text=client_input,
        advert_text=advert_input,
        start_dt=start_filter, end_dt=end_filter,
        sort_by="Дата счета", sort_ascending=True
    )
    st.session_state.report_name = "В_сборке"

elif current_mode == "Отгружено":
    st.session_state.current_report = build_report(
        cols_all, status_list=["В пути", "Задержка поставки"],
        invoice_text=invoice_input, client_text=client_input,
        advert_text=advert_input,
        start_dt=start_filter, end_dt=end_filter,
        sort_by="Дата отгрузки (факт)", sort_ascending=True
    )
    st.session_state.report_name = "Отгружено"

elif current_mode == "Прибытие":
    # ---- Прибывшие авто: ПкЦБ, поиск, выгрузка файла товара ----
    st.subheader("🚛 Прибывшие авто и их ПкЦБ")
    st.caption("Показаны авто, прибывшие за последние 14 дней; старше — в архиве ниже. "
               "Поиск — по ПкЦБ или номеру авто. ⬇️ — файл «Товар прибыл на склад Алматы».")

    def _sort_arrived_desc(df_block):
        """Новые прибытия сверху (по fact_arrival_date)."""
        if df_block is None or df_block.empty:
            return df_block
        _d = df_block.copy()
        _d["_sort_d"] = _d["fact_arrival_date"].map(_parse_dmY_date)
        _d = _d.sort_values("_sort_d", ascending=False, na_position="last")
        return _d.drop(columns=["_sort_d"])

    def _arrived_search_filter(df_block, query):
        """Поиск по ПкЦБ (doc_number) или номеру авто."""
        if df_block is None or df_block.empty or not query.strip():
            return df_block
        _q = query.strip().lower()
        return df_block[df_block.apply(
            lambda _c: (_q in str(_c.get("doc_number", "") or "").lower()
                        or _q in str(int(_c["id"]))), axis=1)]

    def _render_arrived_car(_c, _key_prefix="arr"):
        """Карточка прибывшего авто: ПкЦБ + выгрузка файла товара."""
        _acid = int(_c["id"])
        _adocs = [d.strip() for d in str(_c.get("doc_number", "") or "").split("\n") if d.strip()]
        _agoods = get_car_goods_file(_acid)
        _atag = f" | 📊 Товары: {_agoods['rows_count']} поз." if _agoods else ""
        _ahead = f"🚛 Авто #{_acid} | Прибыл: {_c.get('fact_arrival_date', '-')}{_atag}"
        with st.expander(_ahead):
            if _adocs:
                st.caption(f"📋 ПкЦБ ({len(_adocs)}):")
                st.code("\n".join(_adocs), language="")
            else:
                st.caption("📄 ПкЦБ: нет данных")
            if _agoods is not None:
                st.download_button(
                    "⬇️ Скачать «Товар прибыл на склад Алматы»",
                    data=_agoods["content"],
                    file_name=_agoods["filename"] or f"Товар_прибыл_авто_{_acid}.xlsx",
                    mime=goods_mime_for(_agoods["filename"]),
                    key=f"{_key_prefix}_goods_dl_{_acid}",
                )
            else:
                st.caption("📊 Файл «Товар прибыл на склад Алматы» не загружен.")

    _arrived_cars = get_arrived_cars()
    if _arrived_cars.empty:
        st.info("📭 Прибывших авто нет.")
    else:
        _arr_search = st.text_input("🔍 Поиск по ПкЦБ или № авто:", key="arrived_pkcb_search")
        _arr_fresh, _arr_old = split_arrived_by_freshness(_arrived_cars, days=14)

        _arr_show = _arrived_search_filter(_sort_arrived_desc(_arr_fresh), _arr_search)
        if not _arr_show.empty:
            for _, _ac in _arr_show.iterrows():
                _render_arrived_car(_ac, "arr_fresh")
        elif _arr_search.strip():
            st.caption("Ничего не найдено за последние 14 дней.")
        else:
            st.caption("📭 За последние 14 дней прибывших авто нет.")

        if not _arr_old.empty:
            with st.expander(f"🗄️ Архив прибывших авто (старше 14 дней) — {len(_arr_old)} шт.",
                             expanded=False):
                _arr_old_show = _arrived_search_filter(_sort_arrived_desc(_arr_old), _arr_search)
                if _arr_old_show.empty:
                    st.caption("В архиве ничего не найдено.")
                else:
                    for _, _ac in _arr_old_show.iterrows():
                        _render_arrived_car(_ac, "arr_old")

    st.write("---")

    st.session_state.current_report = build_report(
        cols_all, status_list=["Прибыл на склад Алматы", "Готов к отгрузке клиенту"],
        invoice_text=invoice_input, client_text=client_input,
        advert_text=advert_input,
        start_dt=start_filter, end_dt=end_filter,
        sort_by="Прибыл (факт)", sort_ascending=True
    )
    st.session_state.report_name = "Прибытие"

elif current_mode == "Срочно отгрузить":
    # Счета «Готов к отгрузке клиенту», которые готовы уже 28 дней и дольше
    cols_analyze = ['№ счета', 'Дата счета', 'Клиент', 'Склад', 'ПкЦБ', 'Реклама',
                    'Дата отгрузки (факт)', 'Прибыл (факт)', 'Расценен', 'Статус']
    df_ready_all = build_report(
        cols_analyze, status_list=["Готов к отгрузке клиенту"],
        invoice_text=invoice_input, client_text=client_input,
        advert_text=advert_input,
        sort_by="Расценен", sort_ascending=True
    )
    _today_ts = pd.Timestamp(datetime.date.today())
    def _ready_days(_row):
        # Дата, когда счёт стал «Готов к отгрузке клиенту» = Расценен,
        # при пустой дате — Дата прибытия
        _raw = _row.get('Расценен') or _row.get('Прибыл (факт)')
        _ts = pd.to_datetime(str(_raw), dayfirst=True, errors='coerce') if pd.notna(_raw) and str(_raw).strip() else pd.NaT
        if pd.isna(_ts):
            return None
        return (_today_ts - _ts.normalize()).days
    if not df_ready_all.empty:
        df_ready_all['Дней готов'] = df_ready_all.apply(_ready_days, axis=1)
        st.session_state.current_report = df_ready_all[
            (df_ready_all['Дней готов'].notna()) & (df_ready_all['Дней готов'] >= 28)
        ].reset_index(drop=True)
    else:
        st.session_state.current_report = df_ready_all
    st.session_state.report_name = "Срочно_отгрузить"
    st.caption("❗ Счета «Готов к отгрузке клиенту», которые готовы уже 28 дней и дольше "
               "(дата берётся из «Расценен», при пустой — из «Прибыл (факт)»).")

elif current_mode == "Отгрузки Алматы":
    cols_almaty_delivery = ['№ счета', 'Дата счета', 'Клиент', 'Прибыл (факт)', 'Статус', 'Рейс', 'Дата рейса']
    st.session_state.current_report = build_report(
        cols_almaty_delivery, status_list=["Отгружено клиенту"],
        invoice_text=invoice_input, client_text=client_input,
        advert_text=advert_input,
        start_dt=start_filter, end_dt=end_filter,
        sort_by="Дата рейса", sort_ascending=True
    )
    st.session_state.report_name = "Отгрузки_Алматы"

if st.session_state.current_report is not None:
    st.write("---")
    st.subheader(f"📊 Результат отчета: {st.session_state.get('active_report_mode', 'Поиск по Клиенту')}")
    if st.session_state.current_report.empty:
        st.info("По заданным параметрам записей не найдено. Смените фильтр или период.")
    else:
        st.data_editor(st.session_state.current_report, hide_index=True, use_container_width=True, disabled=True)

        c5, c6 = st.columns(2)
        with c5:
            output = BytesIO()
            with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                st.session_state.current_report.to_excel(writer, index=False, sheet_name='Отчет')
            processed_data = output.getvalue()
            st.download_button(
                label="🟠 Выгрузить в Excel",
                data=processed_data,
                file_name=f"{st.session_state.report_name}_{today_dt}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        with c6:
            if st.button("💗 Оповестить"):
                st.session_state.show_email_modal = not st.session_state.show_email_modal

if st.session_state.get('show_email_modal', False):
    with st.expander("📬 Настройка отправки уведомлений", expanded=True):
        _saved_emails = get_email_recipients()
        _picked_emails = st.multiselect(
            "Сохранённые адресаты:", _saved_emails,
            default=_saved_emails, key="modal_saved_emails",
            help="Список запоминается после каждой отправки")
        emails_new = st.text_input("Или новые адреса через запятую:", key="modal_new_emails")
        emails = ", ".join(
            list(_picked_emails)
            + [e.strip() for e in emails_new.split(",") if e.strip()])
        if st.button("✉️ Отправить сводку за сегодня"):
            if not emails:
                st.error("Укажите хотя бы один адрес!")
            else:
                with st.spinner("Формирование отчета за сегодня и отправка email..."):
                    success = send_today_report_email(recipient_emails=emails)
                    if success:
                        st.success(f"Сводка успешно отправлена на адреса: {emails}")
                        # Адресаты запомнены в БД — синхронизируем, чтобы не потерялись
                        sync_db_to_github()
                        st.session_state.show_email_modal = False
                        st.rerun()
