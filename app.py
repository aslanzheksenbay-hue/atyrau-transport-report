
import io
import math
from datetime import datetime, time, timedelta

import pandas as pd
import streamlit as st
from openpyxl import load_workbook

st.set_page_config(
    page_title="Перевозки Атырау",
    layout="wide"
)

st.title("Отчёт пассажирских перевозок — Атырау")

st.info(
    "Тестовая версия. Время маршрутов и интервалы "
    "вводятся вручную. Подключение к 2ГИС "
    "будет добавлено позднее."
)


def round_five(value):
    return int(math.floor(float(value) / 5 + 0.5) * 5)


def parse_time(value):
    if isinstance(value, datetime):
        return value

    if isinstance(value, time):
        return datetime.combine(
            datetime.today().date(), value
        )

    if isinstance(value, (int, float)):
        return datetime.combine(
            datetime.today().date(), time()
        ) + timedelta(days=float(value) % 1)

    try:
        return pd.to_datetime(
            str(value)
        ).to_pydatetime()
    except (ValueError, TypeError):
        return None


uploaded = st.file_uploader(
    "Загрузите исходный Excel",
    type=["xlsx"]
)

boarding = st.number_input(
    "Дополнительное время на посадку и высадку, минут",
    min_value=0,
    max_value=120,
    value=0,
    step=5
)

if uploaded is not None:

    workbook = load_workbook(
        io.BytesIO(uploaded.getvalue())
    )

    sheet = workbook.active
    records = []

    for row in range(1, sheet.max_row + 1):

        origin = sheet.cell(row, 5).value
        destination = sheet.cell(row, 6).value
        start = sheet.cell(row, 7).value

        if origin and destination and parse_time(start) is not None:

            records.append({
                "Строка Excel": row,
                "Точка А": str(origin),
                "Точка Б": str(destination),
                "Начало поездки": str(start),
                "Время маршрута, мин": None,
                "Интервал, мин": 0
            })

    st.write(
        "Количество найденных поездок:",
        len(records)
    )

    if records:

        data = pd.DataFrame(records)

        edited = st.data_editor(
            data,
            hide_index=True,
            use_container_width=True,
            disabled=[
                "Строка Excel",
                "Точка А",
                "Точка Б",
                "Начало поездки"
            ],
            num_rows="fixed"
        )

        if st.button("Рассчитать отчёт"):

            calculated = 0

            for _, record in edited.iterrows():

                route_minutes = record[
                    "Время маршрута, мин"
                ]

                if pd.isna(route_minutes):
                    continue

                row = int(record["Строка Excel"])

                start = parse_time(
                    sheet.cell(row, 7).value
                )

                if start is None:
                    continue

                trip = round_five(route_minutes)

                trip_with_boarding = (
                    trip + boarding
                )

                interval_value = record[
                    "Интервал, мин"
                ]

                if pd.isna(interval_value):
                    interval_value = 0

                interval = round_five(
                    interval_value
                )

                finish = start + timedelta(
                    minutes=trip_with_boarding
                )

                sheet.cell(row, 8).value = (
                    finish.time()
                )

                sheet.cell(
                    row, 8
                ).number_format = "hh:mm"

                sheet.cell(row, 9).value = trip_with_boarding / 1440
                sheet.cell(row, 9).number_format = "[hh]:mm"

                sheet.cell(row, 10).value = (
                    trip_with_boarding
                )

                sheet.cell(row, 11).value = interval

                sheet.cell(row, 12).value = (
                    trip_with_boarding + interval
                )

                calculated += 1

            output = io.BytesIO()
            workbook.save(output)

            st.success(
                f"Рассчитано поездок: {calculated}"
            )

            st.download_button(
                "Скачать готовый Excel",
                data=output.getvalue(),
                file_name="otchet_atyrau.xlsx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                )
            )

            st.warning(
                "Проверьте расчёты перед "
                "использованием в официальной отчётности."
            )

    else:
        st.warning(
            "Поездки не найдены. "
            "Проверьте формат Excel."
        )
