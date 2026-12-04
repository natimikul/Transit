import streamlit as st
import pandas as pd
import sys
import os
import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from database import (get_active_cars, get_arrived_cars, get_car_rating_dates,
                      get_car_invoice_doc_numbers, get_car_goods_file, is_car_delayed)


def latest_rating_dates(invoices):
    """Последняя корректная дата расценки для каждого авто."""
    dates = {}
    for _, invoice in invoices.iterrows():
        try:
            car_id = int(invoice['auto_id'])
        except (TypeError, ValueError):
            continue
        parsed = pd.to_datetime(invoice['rated_date'], dayfirst=True, errors='coerce')
        if pd.notna(parsed) and (car_id not in dates or parsed > dates[car_id]):
            dates[car_id] = parsed
    return {car_id: value.strftime('%d.%m.%Y') for car_id, value in dates.items()}


def split_arrived_cars(cars, today=None, days=56):
    """Разделяет и сортирует авто по фактической дате прибытия."""
    today = today or datetime.date.today()
    sorted_cars = cars.copy()
    def parse_date(value):
        for fmt in ('%d.%m.%Y', '%d.%m.%y', '%Y-%m-%d'):
            try:
                return datetime.datetime.strptime(str(value).strip(), fmt).date()
            except ValueError:
                pass
        return None

    sorted_cars['_arrival_date'] = sorted_cars['fact_arrival_date'].map(parse_date)
    sorted_cars = sorted_cars.sort_values('_arrival_date', ascending=False, na_position='last', kind='stable')
    cutoff = today - datetime.timedelta(days=days)
    recent = sorted_cars['_arrival_date'].map(lambda date: date is not None and date >= cutoff)
    return (sorted_cars.loc[recent].drop(columns='_arrival_date'),
            sorted_cars.loc[~recent].drop(columns='_arrival_date'))


def render_arrived_car(car, rating_dates):
    car_id = int(car['id'])
    docs = [doc.strip() for doc in str(car.get('doc_number') or '').split('\n')
            if doc.strip()]
    arrival = str(car.get('fact_arrival_date') or '').strip() or '—'
    country = str(car.get('country') or '').strip() or '—'
    rating = rating_dates.get(car_id, '—')
    header = (f"🚛 Авто #{car_id} | Прибытие: {arrival} | "
              f"Расценка: {rating} | Страна отправления: {country} | "
              f"Документы: {len(docs)}")
    with st.expander(header, expanded=False):
        if docs:
            st.code('\n'.join(docs), language='')
        else:
            st.caption('Номера документов не указаны.')
        goods = get_car_goods_file(car_id)
        if goods is not None:
            filename = goods['filename'] or f'Товар_прибыл_авто_{car_id}.xlsx'
            mime = ('application/vnd.ms-excel' if filename.lower().endswith('.xls')
                    else 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
            st.download_button('⬇️ Скачать «Товар прибыл на склад Алматы»',
                               data=goods['content'], file_name=filename, mime=mime,
                               key=f'auto_arrived_goods_{car_id}')


def show_replenishment_page():
    st.subheader("🚀 Авто в пути")

    active_cars = get_active_cars()

    if active_cars.empty:
        st.info("📭 Нет активных авто в пути.")

    search_query = st.text_input("🔍 Поиск по ПкЦБ среди всех авто:", "").strip()

    cars_found = 0

    for _, car in active_cars.iterrows():
        car_id = car['id']
        dispatch_date = str(car.get('dispatch_date', '') or '').strip() or '-'
        country = str(car.get('country', '') or '').strip() or 'Неизвестно'
        location = str(car.get('location', '') or '').strip() or 'Не указана'
        estimated_arrival = str(car.get('estimated_arrival', '') or '').strip() or '-'
        docs_raw = str(car.get('doc_number', '') or '')
        rkz_raw = str(car.get('rkz_number', '') or '')

        docs_list = [d.strip() for d in docs_raw.split("\n") if d.strip()]
        rkz_list = [d.strip() for d in rkz_raw.split("\n") if d.strip()]

        linked_doc_numbers = get_car_invoice_doc_numbers(car_id)
        auto_rkz_list = [d for d in linked_doc_numbers if d not in rkz_list]
        combined_rkz = rkz_list + auto_rkz_list

        if search_query:
            match_found = any(search_query.lower() in doc.lower() for doc in docs_list)
            if not match_found:
                continue

        cars_found += 1

        country_str = country.lower()
        if 'беларусь' in country_str or 'рб' in country_str or 'by' in country_str:
            flag_emoji = "🇧🇾"
        elif 'россия' in country_str or 'рф' in country_str or 'ru' in country_str:
            flag_emoji = "🇷🇺"
        else:
            flag_emoji = "🏳️"

        header_title = (
            f"📅 Отгрузка: {dispatch_date} | "
            f"{flag_emoji} {country} | "
            f"📍 Локация: {location} | "
            f"🏁 План прибытия: {estimated_arrival}"
        )
        car_delayed = is_car_delayed(car)
        if car_delayed:
            header_title += " | ⚠️ Задержка поставки"

        is_expanded = True if search_query else False

        with st.expander(header_title, expanded=is_expanded):
            if car_delayed:
                st.warning("⚠️ Задержка поставки: плановая дата уже прошла "
                           "или отмечена вручную в админ-панели.")
            doc_col1, doc_col2 = st.columns(2)

            with doc_col1:
                if docs_list:
                    with st.expander(f"📋 № документа / ПкЦБ ({len(docs_list)} шт.)"):
                        st.code("\n".join(docs_list), language="")
                else:
                    st.caption("📄 *№ документа: Нет данных*")

            with doc_col2:
                if combined_rkz:
                    with st.expander(f"📑 № РКЗ (СЧКЗ) — всего {len(combined_rkz)} "
                                     f"(ручных: {len(rkz_list)}, из счетов: {len(auto_rkz_list)} шт.)"):
                        st.code("\n".join(combined_rkz), language="")
                else:
                    st.caption("📑 *№ РКЗ: Нет данных*")

    st.subheader("✅ Прибывшие авто")
    arrived_cars = get_arrived_cars()
    if arrived_cars.empty:
        st.info("📭 Прибывших авто нет.")
        if search_query and cars_found == 0:
            st.warning(f"Машины с документом '{search_query}' не найдены.")
        return

    if search_query:
        query = search_query.casefold()
        arrived_cars = arrived_cars[arrived_cars['doc_number'].fillna('').astype(str).str.casefold().str.contains(query, regex=False)]
        if arrived_cars.empty and cars_found == 0:
            st.warning(f"Машины с документом '{search_query}' не найдены.")
        elif arrived_cars.empty:
            st.caption('Среди прибывших авто совпадений нет.')
        if arrived_cars.empty:
            return

    rating_dates = latest_rating_dates(get_car_rating_dates())
    recent_cars, archived_cars = split_arrived_cars(arrived_cars)
    st.caption('Авто за последние 8 недель; более ранние и без даты — в архиве.')
    if recent_cars.empty:
        st.caption('За последние 8 недель прибывших авто нет.')
    for _, car in recent_cars.iterrows():
        render_arrived_car(car, rating_dates)

    if not archived_cars.empty:
        with st.expander(f'🗄️ Архив прибывших авто — {len(archived_cars)} шт.', expanded=bool(search_query)):
            for _, car in archived_cars.iterrows():
                render_arrived_car(car, rating_dates)
