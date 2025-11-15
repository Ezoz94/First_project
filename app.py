from flask import Flask, request, render_template_string, redirect, url_for, send_file
import pandas as pd
from datetime import timedelta
import re
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import io

file_path = r"C:\Users\Ezoz\Desktop\Ezoz project\newest files\flask_project\database_pressure.xlsm"
df = pd.read_excel(file_path, sheet_name='database_ready', engine='openpyxl')
df['%'] = df['%'].astype(str).str.lower().str.strip()

columns = [
    'Время', 'Осталось времени', 'Номер скважины',
    'Начало%', 'Конец%',
    'Давление начало', 'Давление конец', 'ΔP',
    'Мин давление', 'Макс давление',
    'Давление до', 'Давление после',
    'Расход до', 'Расход после', 'ΔQ', 'ΔQсут',
    'Qчас', 'Qсут',
    'Комментарий', 'ФИО'
]
columns_for_log = ['Время', 'Qчас', 'Qсут', 'Комментарий', 'ФИО']
columns_important = [
    'Время', 'Номер скважины', 'Начало%', 'Конец%',
    'ΔP', 'Мин давление', 'Макс давление', 'Давление до', 'Давление после',
    'ΔQ', 'Qчас', 'Qсут', 'Комментарий', 'ФИО'
]

# Новые имена для отображения
columns_important_dict = {
    'Время': 'Время',
    'Номер скважины': 'Номер скважины',
    'Начало%': 'Начало %',
    'Конец%': 'Конец %',
    'ΔP': 'ΔP, бар',
    'Мин давление': 'Pмин, бар',
    'Макс давление': 'Pмакс, бар',
    'Давление до': 'Давление до, бар',
    'Давление после': 'Давление после, бар',
    'ΔQ': 'ΔQ, тыс. м³/ч',
    'Qчас': 'Qчас, тыс. м³/ч',
    'Qсут': 'Qсут, тыс. м³/ч',
    'Комментарий': 'Примечание',
    'ФИО': 'Автор'
}
columns_for_log_dict = {
    'Время': 'Время',
    'Qчас': 'Qчас, тыс. м³/ч',
    'Qсут': 'Qсут, тыс. м³/ч',
    'Комментарий': 'Комментарий',
    'ФИО': 'Автор'
}

def create_initial_scenario(q_hour_start=0):
    times = [timedelta(hours=h) for h in range(24)]
    leftover_times = [timedelta(hours=23) - t for t in times]
    initial_df = pd.DataFrame({
        'Время': [f"{t.seconds//3600:02}:00" for t in times],
        'Осталось времени': [f"{lt.seconds//3600:02}:00" for lt in leftover_times]
    })
    for col in columns:
        if col not in initial_df.columns:
            initial_df[col] = None
    # Установить стартовые Qчас и Qсут
    initial_df['Qчас'] = q_hour_start
    initial_df['Qсут'] = q_hour_start * 24
    return initial_df

# Глобальная переменная для хранения стартового Qчас
QCHAS_START = 0
df_scenario = create_initial_scenario(QCHAS_START)

app = Flask(__name__)

def get_pressure_and_q(well, percent):
    try:
        percent = str(percent).lower().strip()
        filtered = df[(df['well'].astype(str) == str(well)) & (df['%'] == percent)]
        if not filtered.empty:
            p1 = filtered.iloc[0]['P1']
            q = filtered.iloc[0]['Q']
            pmin = filtered.iloc[0]['Pmin']
            pmax = filtered.iloc[0]['Pmax']
            return p1, q, pmin, pmax
        else:
            return None, None, None, None
    except Exception as e:
        print("Ошибка в get_pressure_and_q:", e)
        return None, None, None, None

def calculate_for_scenario_row(well, start_percent, end_percent, pressure_before, time_left_hours):
    p_start, q_start, pmin, pmax = get_pressure_and_q(well, start_percent)
    p_end, q_end, _, _ = get_pressure_and_q(well, end_percent)
    if None in [p_start, q_start, p_end, q_end]:
        return None
    delta_p = p_end - p_start
    pressure_after = p_end if str(end_percent).lower() == 'stop' else pressure_before + delta_p
    delta_q = q_end - q_start
    delta_q_day = delta_q * (time_left_hours + 0.5) if str(end_percent).lower() == 'start' else delta_q * time_left_hours
    return {
        'Давление начало': p_start,
        'Давление конец': p_end,
        'ΔP': delta_p,
        'Мин давление': pmin,
        'Макс давление': pmax,
        'Давление до': pressure_before,
        'Давление после': pressure_after,
        'Расход до': q_start,
        'Расход после': q_end,
        'ΔQ': delta_q,
        'ΔQсут': delta_q_day
    }

def generate_auto_comment(well, start_percent, end_percent):
    auto_comment = ''
    try:
        sp = float(start_percent)
        ep = float(end_percent)
        is_number = True
    except (ValueError, TypeError):
        sp = start_percent
        ep = end_percent
        is_number = False
    if str(end_percent).lower() == 'start':
        auto_comment = f"Пуск скважины №{well}"
    elif str(end_percent).lower() == 'stop':
        auto_comment = f"Останов скважины №{well}"
    elif is_number:
        if sp < ep:
            auto_comment = f"Открытие дросселя ↑ на скважине №{well}: {sp:g}% → {ep:g}%"
        elif sp > ep:
            auto_comment = f"Закрытие дросселя ↓ на скважине №{well}: {sp:g}% → {ep:g}%"
        else:
            auto_comment = f"Без изменения открытия дросселя на скважине №{well} ({sp:g}%)"
    return auto_comment

def validate_time_format(time_str):
    return bool(re.match(r'^\d{2}:\d{2}$', time_str))

def recalculate_qhour_qday(df_scenario, initial_q_hour, initial_q_day):
    current_q_hour = initial_q_hour
    current_q_day = initial_q_day
    for i, row in df_scenario.iterrows():
        delta_q = row['ΔQ'] if pd.notna(row['ΔQ']) else 0
        delta_q_day = row['ΔQсут'] if pd.notna(row['ΔQсут']) else 0
        current_q_hour += delta_q
        current_q_day += delta_q_day
        df_scenario.at[i, 'Qчас'] = current_q_hour
        df_scenario.at[i, 'Qсут'] = current_q_day
    df_scenario = df_scenario.sort_values(by='Время').reset_index(drop=True)
    return df_scenario

def add_scenario_step(
    df_scenario, time_action, well, start_percent, end_percent, pressure_before,
    q_hour_start, q_day_start, comment='',
    qmanual_hour=None, qmanual_day=None, fio_user=''
):
    h, m = map(int, time_action.split(':'))
    time_action_td = timedelta(hours=h, minutes=m)
    leftover_time = timedelta(hours=23, minutes=45) - time_action_td
    leftover_hours = max(leftover_time.total_seconds() / 3600, 0)

    # Найдём индекс строки в df_scenario, соответствующий времени действия
    row_mask = df_scenario['Время'] == f"{h:02}:{m:02}"
    prev_rows = df_scenario.loc[df_scenario['Время'] < f"{h:02}:{m:02}"]

    if (qmanual_hour is not None and qmanual_hour != '') or (qmanual_day is not None and qmanual_day != ''):
        # Берём предыдущее Qчас из предыдущей строки (по времени)
        if not prev_rows.empty:
            prev_q_hour = prev_rows['Qчас'].iloc[-1]
            prev_q_day = prev_rows['Qсут'].iloc[-1]
        else:
            prev_q_hour = q_hour_start
            prev_q_day = q_day_start

        delta_q = (qmanual_hour - prev_q_hour) if qmanual_hour is not None and qmanual_hour != '' else 0
        delta_q_day = (qmanual_day - prev_q_day) if qmanual_day is not None and qmanual_day != '' else 0

        calc_result = {
            'Давление начало': None,
            'Давление конец': None,
            'ΔP': None,
            'Мин давление': None,
            'Макс давление': None,
            'Давление до': None,
            'Давление после': None,
            'Расход до': None,
            'Расход после': None,
            'ΔQ': delta_q,
            'ΔQсут': delta_q_day
        }

        new_q_hour = qmanual_hour if qmanual_hour is not None and qmanual_hour != '' else prev_q_hour
        new_q_day = qmanual_day if qmanual_day is not None and qmanual_day != '' else prev_q_day

        auto_comment = ''
        full_comment = comment
    else:
        # (Без изменений)
        calc_result = calculate_for_scenario_row(well, start_percent, end_percent, pressure_before, leftover_hours)
        if calc_result is None:
            return df_scenario

        new_q_hour = q_hour_start + calc_result['ΔQ']
        new_q_day = q_day_start + calc_result['ΔQсут']

        auto_comment = generate_auto_comment(well, start_percent, end_percent)
        full_comment = auto_comment
        if comment:
            full_comment += f". {comment}" if auto_comment else comment

    new_row = {
        'Время': time_action,
        'Осталось времени': f"{int(leftover_hours)}:{int((leftover_hours % 1) * 60):02}",
        'Номер скважины': well,
        'Начало%': start_percent,
        'Конец%': end_percent,
        **calc_result,
        'Qчас': new_q_hour,
        'Qсут': new_q_day,
        'Комментарий': full_comment,
        'ФИО': fio_user
    }
    df_scenario = pd.concat([df_scenario, pd.DataFrame([new_row])], ignore_index=True)
    df_scenario = df_scenario.sort_values(by='Время').reset_index(drop=True)
    return df_scenario


def delete_scenario_row(index):
    global df_scenario
    try:
        df_scenario = df_scenario.drop(index).reset_index(drop=True)
    except Exception:
        pass

@app.route('/plot.png')
def plot_png():
    # Используем только важные изменения для графика
    important_df = df_scenario[columns_important].copy()
    times = important_df['Время']
    qhour = important_df['Qчас']
    qday = important_df['Qсут']

    fig, axs = plt.subplots(2, 1, figsize=(15, 9), sharex=True)
    axs[0].plot(times, qhour, marker='o', color='#1768ac', linewidth=2, label='Qчас')
    axs[0].set_title('Тренд часового расхода', fontsize=16)
    axs[0].set_ylabel('Qчас, тыс. м³/ч', fontsize=14)
    axs[0].grid(True, linestyle='--', alpha=0.6)
    axs[0].legend()
    axs[0].tick_params(axis='both', labelsize=12)

    axs[1].plot(times, qday, marker='s', color='green', linewidth=2, label='Qсут')
    axs[1].set_title('Тренд суточного расхода', fontsize=16)
    axs[1].set_ylabel('Qсут, тыс. м³/сут', fontsize=14)
    axs[1].set_xlabel('Время (чч:мм)', fontsize=14)
    axs[1].grid(True, linestyle='--', alpha=0.6)
    axs[1].legend()
    axs[1].tick_params(axis='both', labelsize=12)

    plt.xticks(rotation=45, fontsize=12)
    plt.tight_layout(pad=2)


    img = io.BytesIO()
    plt.savefig(img, format='png')
    plt.close(fig)
    img.seek(0)
    return send_file(img, mimetype='image/png')

@app.route('/', methods=['GET', 'POST'])
def home():
    global df_scenario, QCHAS_START
    wells = sorted(df['well'].astype(str).unique())
    error = None
    message = None

    # Всплывающие варианты для времени
    time_options = [f"{h:02}:{m:02}" for h in range(24) for m in (0, 30)]

    if request.method == 'POST':
        action = request.form.get('action')
        fio_user = request.form.get('fio_user', '')
        # Ловим Qчас старт только для специальной формы
        if action == 'set_q_hour_start':
            q_hour_start = request.form.get('q_hour_start', '0')
            try:
                q_hour_start = float(q_hour_start)
            except Exception:
                error = "Некорректный ввод Qчас старт."
            else:
                QCHAS_START = q_hour_start
                df_scenario['Qчас'] = QCHAS_START
                df_scenario['Qсут'] = QCHAS_START * 24
                message = f"Qчас старт ({QCHAS_START}) установлен!"
        else:
            # Для добавления действий — берем текущее стартовое значение
            q_hour_start = QCHAS_START
            q_day_start = q_hour_start * 24

            if action == 'add_step':
                time_action = request.form.get('time_action')
                well = request.form.get('well')
                start_percent = request.form.get('start_percent')
                end_percent = request.form.get('end_percent')
                pressure_before = request.form.get('pressure_before')
                extra_comment = request.form.get('extra_comment', '')

                manual_qhour = request.form.get('manual_qhour')
                manual_qday = request.form.get('manual_qday')
                manual_qhour = float(manual_qhour) if manual_qhour else None
                manual_qday = float(manual_qday) if manual_qday else None

                if not validate_time_format(time_action):
                    error = "Время должно быть в формате ЧЧ:ММ (например, 09:30)"
                else:
                    try:
                        pressure_before_f = float(pressure_before) if pressure_before else 0
                    except Exception:
                        error = "Некорректное значение давления."
                    else:
                        df_scenario = add_scenario_step(
                            df_scenario,
                            time_action=time_action,
                            well=well,
                            start_percent=start_percent,
                            end_percent=end_percent,
                            pressure_before=pressure_before_f,
                            q_hour_start=q_hour_start,
                            q_day_start=q_day_start,
                            comment=extra_comment,
                            qmanual_hour=manual_qhour,
                            qmanual_day=manual_qday,
                            fio_user=fio_user
                        )
                        df_scenario = recalculate_qhour_qday(df_scenario, q_hour_start, q_day_start)
                        message = "Действие успешно добавлено."

            elif action == 'delete_row':
                idx = int(request.form.get('row_index'))
                delete_scenario_row(idx)
                message = f"Строка №{idx + 1} удалена."

            elif action == 'reset_table':
                df_scenario = create_initial_scenario(QCHAS_START)
                message = "Таблица сценариев сброшена!"

    # Таблица "Важные изменения" с кнопками удаления
    important_df = df_scenario[columns_important].copy()
    num_cols = important_df.select_dtypes(include='number').columns
    important_df[num_cols] = important_df[num_cols].round(1)
    for col in important_df.columns:
        if col not in ['Комментарий', 'ФИО']:
            important_df[col] = important_df[col].replace({pd.NA: '-', float('nan'): '-', None: '-', '': '-'})

    def highlight_row(row):
        if pd.notna(row['Комментарий']) and str(row['Комментарий']).strip() != '':
            return ' style="background-color:#e0f7fa; border:1px solid #003366"'
        return ''

    table_html = '<table><tr>' + ''.join([f'<th>{columns_important_dict.get(col, col)}</th>' for col in columns_important]) + '<th>Действие</th></tr>'
    for i, row in important_df.iterrows():
        row_style = highlight_row(row)
        table_html += f'<tr{row_style}>' + ''.join([f'<td>{row[col]}</td>' for col in columns_important])
        # ВАЖНО: именно class="btn-danger" и без лишнего style
        table_html += (
            f'<td>'
            f'<form method="post" style="display:inline;">'
            f'<input type="hidden" name="row_index" value="{i}">'
            f'<input type="hidden" name="action" value="delete_row">'
            f'<button type="submit" class="btn-danger">Удалить</button>'
            f'</form>'
            f'</td></tr>'
        )
    table_html += '</table>'

    # Варианты процентов для выпадающего списка
    percent_options = [str(x) for x in range(0, 101, 5)] + ['start', 'stop']

    html = '''
<html>
<head>
    <title>Инструмент сценариев</title>
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700&display=swap');
    body {
        font-family: 'Inter', 'Segoe UI', Arial, sans-serif;
        margin: 0;
        background: #f8fbf6;
        color: #222;
        font-size: 16px;
    }
    .container {
        margin: 28px 36px 0 36px; /* Отступ слева и справа, не по центру */
        background: none;
        border-radius: 10;
        box-shadow: none;
        padding-bottom: 38px;
        min-width: 0;
        max-width: none;
    }
    h1 {
        color: #222;
        font-weight: 700;
        letter-spacing: 0.2px;
        margin-top: 36;
        margin-bottom: 20px;
        font-size: 1.6rem; /* уменьшено на 20% */
    }
    h4 {
        color: #222;
        font-weight: 700;
        margin-top: 30px;
        margin-bottom: 16px;
        font-size: 1.2rem; /* уменьшено на 20% */
    }
    .form-card {
        background: #f3fbf5;
        border-radius: 14px;
        box-shadow: 0 1px 8px #58ad4e19;
        padding: 28px 32px;
        margin-bottom: 28px;
        width: 100%;
        max-width: 900px;
        margin-left: 0;
        margin-right: 0;
    }
    .form-row {
        display: flex;
        align-items: center;
        margin-bottom: 18px;
        gap: 16px;
    }
    .form-row label {
        min-width: 170px;
        font-weight: 600;
        color: #222;
        font-size: 18px;
    }
    .form-row input[type="text"], 
    .form-row select {
        flex: 1 1 220px;
        min-width: 160px;
        font-size: 18px;
        border: 1.5px solid #b7ddb0;
        border-radius: 7px;
        padding: 10px 16px;
        background: #fcfcf7;
        transition: border .2s;
        margin-right: 6px;
        color: #222;
    }
    .form-row input[type="text"]:focus, 
    .form-row select:focus {
        border: 1.5px solid #222;
        outline: none;
    }
    .form-row input[list="time_options"] {
        flex: 1 1 220px;
        min-width: 160px;
        font-size: 18px;
        border: 1.5px solid #b7ddb0;
        border-radius: 7px;
        padding: 10px 16px;
        background: #fcfcf7;
        margin-right: 6px;
        color: #222;
    }
    .form-row button, .form-row input[type="submit"]:not(.btn-danger) {
        background: #aad966;
        color: #222;
        font-weight: bold;
        border: none;
        border-radius: 8px;
        font-size: 16.2px; /* уменьшено на 10% от 18px */
        padding: 9px 17px; /* уменьшено на 10% */
        cursor: pointer;
        margin-left: 10px;
        transition: background .2s, box-shadow .2s;
        box-shadow: 0 1px 8px #60d04515;
    }
    .form-row button:hover, .form-row input[type="submit"]:not(.btn-danger):hover {
        background: #90ba50;
        color: #111;
        box-shadow: 0 3px 10px #99e17a33;
    }
    .btn-danger, button.btn-danger, input[type="submit"].btn-danger, .delete-btn {
        background: #FF4C4C !important;
        color: #fff !important;
        font-weight: bold;
        border: none;
        border-radius: 8px;
        font-size: 6px;
        padding: 2px 4px;
        margin-left: 0;
        margin-right: 1px;
        transition: background .2s, color .2s;
        box-shadow: 0 1px 2px #fa757555;
        letter-spacing: 0.2px;
    }
    form > .btn-danger, form > button.btn-danger, form > input[type="submit"].btn-danger {
        font-size: 12px !important;
        padding: 10px 12px !important;
    }
    .delete-btn {
        font-size: 0.25px !important;
        padding: 0.5px 0.5px !important;
    }
    .btn-danger:hover, button.btn-danger:hover, input[type="submit"].btn-danger:hover, .delete-btn:hover {
        background: #E13A3A !important;
        color: #fff !important;
    }
    table {
        border-collapse: collapse;
        width: 100%;
        margin-top: 20px;
        background: #fafde8;
        border-radius: 14px;
        overflow: hidden;
        box-shadow: 0 2px 10px #dbeaa612;
        font-size: 12px;
        table-layout: fixed;
        margin-left: 0;
        margin-right: 0;
    }
    th {
        background: #80CBC4;
        color: #222;
        padding: 9px 4px;
        font-size: 14px;
        font-weight: 700;
        border-right: 1.5px solid #e1edc1;
        text-align: center;
        white-space: normal;
        word-break: break-word;
    }
    th, td {
        min-width: 60px;
        max-width: 110px;
        word-break: break-word;
    }
    th:last-child, td:last-child,
    th:nth-last-child(2), td:nth-last-child(2) {
        min-width: 120px !important;
        max-width: 180px !important;
    }
    td {
        padding: 7px 4px;
        font-size: 16px;
        color: #222;
        border-bottom: 1.2px solid #e9f5e3;
        border-right: 1px solid #f1f2dc;
        text-align: center;
        overflow: hidden;
        text-overflow: ellipsis;
    }
    tr.highlight, tr:hover {
        background: #e3f8dd !important;
        transition: background .2s;
    }
    tr:last-child td {
        border-bottom: none;
    }
    a.tab, a.tab.active {
        background: none;
        box-shadow: none;
        padding: 12px;
        border-radius: 0;
        border: none;
        font-size: 26px;
        font-weight: 600;
        color: #222;
    }
    a.tab.active {
        border-bottom: none;
        color: #1976d2;
    }
    input::placeholder {color:#a0a0a0; font-size: 17px;}
    .msg-error {color: #c53030; font-size: 18px; margin: 10px 0 0 8px;}
    .msg-success {color: #2e7d32; font-size: 18px; margin: 10px 0 0 8px;}
    @media (max-width: 900px) {
        .container {margin: 0 7px 0 7px;}
        .form-card {padding:10px;}
        .form-row label {min-width:90px;}
        th, td {font-size:15px;}
        th:last-child, td:last-child,
        th:nth-last-child(2), td:nth-last-child(2) {
            min-width:70px !important;
            max-width:120px !important;
        }
    }
    #instr-panel h2, #instr-panel ul, #instr-panel ol, #instr-panel li {
        color: #222 !important;
        font-size: 18px !important;
    }
    #instruction-btn {
        position: fixed;
        top: 16px;
        right: 16px;
        background: #fafde8;
        color: #222;
        border: 2px solid #aad966;
        border-radius: 10px;
        font-size: 16px;
        font-weight: bold;
        padding: 10px 24px;
        cursor: pointer;
        box-shadow: 0 2px 10px #aad96633;
        z-index: 2000;
        transition: background .2s;
    }
    #instruction-btn:hover {
        background: #f3fbf5;
    }
    </style>
</head>
<body>
    <button
        id="instruction-btn"
        onclick="document.getElementById('instr-panel').style.display='block'"
    >
        <span style="margin-right:7px;">&#x1F4D6;</span>Инструкция
    </button>
    <div
        id="instr-panel"
        style="
            display: none;
            position: fixed;
            top: 0;
            right: 0;
            width: 410px;
            height: 100vh;
            background: #fafde8;
            box-shadow: -3px 0 18px #b4e596;
            z-index: 9999;
            padding: 36px 30px 24px 30px;
            overflow-y: auto;
        ">
        <div style="text-align: right;">
            <span
                style="
                    font-size: 26px;
                    color: #222;
                    cursor: pointer;
                    font-weight: bold;"
                onclick="document.getElementById('instr-panel').style.display='none'">
                &times;
            </span>
        </div>
        <h2 style="margin-bottom:18px;">Как пользоваться инструментом</h2>
        <ol style="padding-left: 22px;">
            <li><b>Установите начальный часовой расход (Qчас старт):</b>
                <ul>
                    <li>Введите актуальный расход в поле «Qчас старт» и нажмите кнопку «Установить».</li>
                </ul>
            </li>
            <li><b>Укажите (по желанию) ФИО автора действия.</b></li>
            <li><b>Заполните данные действия:</b>
                <ul>
                    <li><b>Время:</b> в формате <i>ЧЧ:ММ</i> (например, 09:30).</li>
                    <li><b>Скважина:</b> выберите номер из списка.</li>
                    <li><b>Начальное и конечное положение:</b> процент открытия дросселя или «start»/«stop».</li>
                    <li><b>Давление до действия:</b> текущее давление на устье скважины.</li>
                    <li><b>(Опционально)</b> Примечание: дополнительные комментарии.</li>
                </ul>
            </li>
            <li><b>(Опционально)</b> Введите ручной расход Qчас или Qсут при необходимости.</li>
            <li><b>Добавьте действие</b> — нажмите кнопку «Добавить действие».</li>
            <li><b>Таблица сценариев:</b>
                <ul>
                    <li>Для удаления строки используйте кнопку <span style="color:#FF4C4C;font-weight:600;">Удалить</span> напротив строки.</li>
                    <li>Для полной очистки используйте кнопку <span style="color:#FF4C4C;font-weight:600;">Сбросить таблицу сценариев</span>.</li>
                </ul>
            </li>
            <li><b>Журнал действий:</b> все изменения и графики расхода доступны на вкладке «Журнал действий».</li>
        </ol>
        <ul style="margin-top:18px;">
            <li>Если допущена ошибка — удалите действие или сбросьте таблицу.</li>
            <li>Последовательная работа с неограниченным числом действий.</li>
        </ul>
        <div style="margin-top:18px;color:#666;font-size:16px;">Для вопросов обращайтесь к разработчику.</div>
    </div>
    <div class="container">
        <a href="{{ url_for('home') }}" class="tab active">Сценарий</a>
        <a href="{{ url_for('log') }}" class="tab" style="margin-left:18px;">Журнал действий</a>
        <h1 style="margin-bottom:28px;">Инструмент расчета сценариев</h1>
        <form method="post" class="form-card" style="margin-bottom:22px;">
            <div class="form-row">
                <label>Qчас старт:</label>
                <input type="text" name="q_hour_start" value="{{QCHAS_START}}" placeholder="Например: 595">
                <input type="hidden" name="action" value="set_q_hour_start">
                <button type="submit">Установить</button>
            </div>
        </form>
        <form method="post" class="form-card">
            <div class="form-row">
                <label>Автор:</label>
                <input type="text" name="fio_user" placeholder="Введите ФИО напр. Eshpulatov Ezoz">
            </div>
            <div class="form-row">
                <label>Время (ЧЧ:ММ):</label>
                <input list="time_options" name="time_action" placeholder="Напр: 01:30">
                <datalist id="time_options">
                    {% for t in time_options %}
                        <option value="{{t}}">
                    {% endfor %}
                </datalist>
            </div>
            <div class="form-row">
                <label>Скважина:</label>
                <select name="well">
                    <option value="" disabled selected>Выберите</option>
                    {% for w in wells %}
                        <option value="{{w}}">{{w}}</option>
                    {% endfor %}
                </select>
            </div>
            <div class="form-row">
                <label>В начале:</label>
                <select name="start_percent">
                    <option value="" disabled selected>Выберите % или start/stop</option>
                    {% for p in percent_options %}
                        <option value="{{p}}">{{p}}</option>
                    {% endfor %}
                </select>
            </div>
            <div class="form-row">
                <label>В конце:</label>
                <select name="end_percent">
                    <option value="" disabled selected>Выберите % или start/stop</option>
                    {% for p in percent_options %}
                        <option value="{{p}}">{{p}}</option>
                    {% endfor %}
                </select>
            </div>
            <div class="form-row">
                <label>Давление до, бар:</label>
                <input type="text" name="pressure_before" placeholder="Например: 72.5">
            </div>
            <div class="form-row">
                <label>Примечание:</label>
                <input type="text" name="extra_comment" placeholder="Пояснение к действию">
            </div>
            <div class="form-row">
                <label>Qчас вручную:</label>
                <input type="text" name="manual_qhour" placeholder="Например: 585">
            </div>
            <div class="form-row">
                <label>Qсут вручную:</label>
                <input type="text" name="manual_qday" placeholder="Например: 13900">
            </div>
            <div class="form-row" style="justify-content: flex-end;">
                <input type="hidden" name="action" value="add_step">
                <input type="submit" value="Добавить действие" style="background:#aad966; color:#222; font-weight:bold; font-size:16.2px; padding:9px 21px;">
            </div>
        </form>
        <form method="post">
            <input type="hidden" name="action" value="reset_table">
            <button type="submit" class="btn-danger" style="margin-top:14px;">Сбросить таблицу сценариев</button>
        </form>
        {% if error %}
            <p class="msg-error">{{error}}</p>
        {% endif %}
        {% if message %}
            <p class="msg-success">{{message}}</p>
        {% endif %}
        <h4>Важные изменения (все интервалы):</h4>
        <table>
            {{ table_html|safe }}
        </table>
    </div>
</body>
</html>
'''

    return render_template_string(
        html,
        wells=wells, error=error, message=message, table_html=table_html,
        time_options=time_options, percent_options=percent_options, QCHAS_START=QCHAS_START
    )

@app.route('/log')
def log():
    log_df = df_scenario[df_scenario['Комментарий'].notna() & (df_scenario['Комментарий'].str.strip() != '')].copy()
    log_df = log_df[columns_for_log]
    num_cols = log_df.select_dtypes(include='number').columns
    log_df[num_cols] = log_df[num_cols].round(0).astype('Int64')
    log_df = log_df.fillna('-')
    rows = log_df.to_dict(orient='records')
    return render_template_string('''
<html>
<head>
<title>Журнал действий</title>
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700&display=swap');
body {
    font-family: 'Inter', 'Segoe UI', Arial, sans-serif;
    margin: 0;
    background: #f8fbf6;
    color: #222;
    font-size: 18px;
}
.container {
    max-width: 1600px;
    margin: 36px auto 24px auto;
    background: #fffbe9;
    border-radius: 18px;
    box-shadow: 0 4px 28px #0002;
    padding: 36px 48px 32px 48px;
}
h2, h3 {
    color: #222;
    font-weight: 700;
    margin-top: 22px;
    margin-bottom: 22px;
    font-size: 2rem;
}
a.tab, a.tab.active {
    background: none;
    box-shadow: none;
    padding: 0;
    border-radius: 0;
    border: none;
    font-size: 21px;
    font-weight: 600;
    color: #222;
}
a.tab.active {
    border-bottom: none;
    color: #1976d2;
}
table {
    border-collapse: collapse;
    width: 100%;
    margin-top: 18px;
    background: #fafde8;
    border-radius: 14px;
    overflow: hidden;
    box-shadow: 0 2px 10px #dbeaa612;
    font-size: 18px;
}
th {
    background: #80CBC4;
    color: #222;
    padding: 14px 8px;
    font-size: 18px;
    font-weight: 700;
    border-right: 2.5px solid #e1edc1;
    text-align: center;
    min-width: 90px;
    white-space: nowrap;
}
td {
    padding: 10px 8px;
    font-size: 18px;
    color: #222;
    border-bottom: 2.5px solid #e9f5e3;
    border-right: 2.5px solid #f1f2dc;
    text-align: center;
    min-width: 85px;
    max-width: 320px;
    word-break: break-word;
}
tr.highlight, tr:hover {
    background: #e3f8dd !important;
    transition: background .2s;
}
tr:last-child td {
    border-bottom: none;
}
img {
    display: block;
    margin: 30px auto 0 auto;
    max-width: 95%;
    border-radius: 11px;
    box-shadow: 0 2px 12px #aad96611;
}
.log-back-btn {
    margin-top: 32px;
    display: inline-block;
    background: #aad966;
    color: #222;
    border-radius: 9px;
    padding: 12px 30px;
    font-size: 18px;
    font-weight: bold;
    text-decoration: none;
    border: none;
    box-shadow: 0 2px 8px #aad96622;
    transition: background .2s;
}
.log-back-btn:hover {
    background: #90ba50;
    color: #111;
}
@media (max-width: 900px) {
    .container {padding:14px;}
    th, td {font-size:16px;}
}
</style>
</head>
<body>
<div class="container">
    <a href="{{ url_for('home') }}" class="tab">Главная</a>
    <a href="{{ url_for('log') }}" class="tab active" style="margin-left:18px;">Журнал действий</a>
    <h2>Журнал действий</h2>
    <table>
        <tr>
            {% for col in columns %}
              <th>{{ columns_for_log_dict[col] }}</th>
            {% endfor %}
        </tr>
        {% for row in rows %}
          <tr {% if row['Комментарий'] and row['Комментарий']|trim != '' %} class="highlight" {% endif %}>
            {% for col in columns %}
              <td>{{ row[col] }}</td>
            {% endfor %}
          </tr>
        {% endfor %}
    </table>
    <h3>Тренды по расходам:</h3>
    <img src="{{ url_for('plot_png') }}" alt="График расходов">
    <a href="{{ url_for('home') }}" class="log-back-btn">Назад</a>
</div>
</body>
</html>
''',
        columns=columns_for_log,
        rows=rows,
        columns_for_log_dict=columns_for_log_dict
    )


if __name__ == '__main__':
    app.run(debug=True)
