import pandas as pd
from sqlalchemy import create_engine, text
from urllib.parse import quote_plus
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext
import openpyxl
from openpyxl.utils.dataframe import dataframe_to_rows
from config import DB_CONFIG

# ====================== ПОДКЛЮЧЕНИЕ ======================
engine = create_engine(
    f"mysql+pymysql://{DB_CONFIG['user']}:{quote_plus(DB_CONFIG['password'])}@"
    f"{DB_CONFIG['host']}:{DB_CONFIG['port']}/{DB_CONFIG['database']}"
)

# ====================== ЗАГРУЗКА СПРАВОЧНИКОВ ======================
def load_references():
    with engine.connect() as conn:
        districts = pd.read_sql("SELECT id, name FROM federal_district ORDER BY name", conn)
        regions = pd.read_sql("SELECT id, name, district_id FROM region ORDER BY name", conn)

    district_list = ["0 - Все"] + [f"{int(row['id'])} - {row['name']}" for _, row in districts.iterrows()]
    region_list = ["0 - Все"] + [f"{int(row['id'])} - {row['name']}" for _, row in regions.iterrows()]

    seasons = [("0", "Все сезоны"), ("1", "Весна"), ("2", "Лето"), ("3", "Осень"), ("4", "Зима")]
    season_list = [f"{k} - {v}" for k, v in seasons]

    return district_list, region_list, season_list


# ====================== ГЕНЕРАЦИЯ ОТЧЁТА ======================
# ====================== ГЕНЕРАЦИЯ ОТЧЁТА (ПОЛНАЯ ВЕРСИЯ ПОД patternНовый.xlsx) ======================
def generate_dol_report(year: int, season: str = "0", federal_district_id=None, region_id=None, type_lager_id=None):

    year_start = int(pd.Timestamp(f'{year}-01-01').timestamp())
    year_end   = int(pd.Timestamp(f'{year}-12-31 23:59:59').timestamp())

    sql = text("""
        SELECT
            fd.id AS federal_district_id,
            fd.name AS federal_district_name,
            r.id AS region_id,
            r.name AS region_name,
            o.id AS organization_id,
            o.type_lager_id,
            MAX(uas.created_at) AS last_login,
            COUNT(DISTINCT m.id) AS total_menus,
            COUNT(DISTINCT CASE WHEN m.date_end BETWEEN :ys AND :ye THEN m.id END) AS menus_in_year,
            COUNT(DISTINCT k.id) AS total_kids,
            COUNT(DISTINCT CASE WHEN med.number_med = 0 THEN k.id END) AS med1,
            COUNT(DISTINCT CASE WHEN med.number_med = 1 THEN k.id END) AS med2
        FROM organization o
        LEFT JOIN federal_district fd ON fd.id = o.federal_district_id
        LEFT JOIN region r ON r.id = o.region_id
        LEFT JOIN type_lager tl ON tl.id = o.type_lager_id
        LEFT JOIN user u ON u.organization_id = o.id
        LEFT JOIN user_autorization_statistic uas ON uas.user_id = u.id
            AND YEAR(uas.created_at) = :year
        LEFT JOIN kids k ON k.organization_id = o.id
                         AND k.year = :year
                         AND (k.season = :season OR :season = '0')
        LEFT JOIN medicals med ON med.kids_id = k.id
        LEFT JOIN menus m ON m.organization_id = o.id AND m.status_archive = 0
        WHERE o.type_org = 1
          AND o.id NOT IN (10, 156, 143, 134, 30, 16193, 18090)
          AND o.federal_district_id IS NOT NULL
          AND o.region_id IS NOT NULL
        GROUP BY fd.id, fd.name, r.id, r.name, o.id, o.type_lager_id
    """)

    params = {"year": year, "ys": year_start, "ye": year_end, "season": season}

    if federal_district_id and federal_district_id != 0:
        sql = text(str(sql) + " AND o.federal_district_id = :fd_id")
        params["fd_id"] = federal_district_id
    if region_id and region_id != 0:
        sql = text(str(sql) + " AND o.region_id = :reg_id")
        params["reg_id"] = region_id
    if type_lager_id and type_lager_id != 0:
        sql = text(str(sql) + " AND o.type_lager_id = :type_id")
        params["type_id"] = type_lager_id

    with engine.connect() as conn:
        df_raw = pd.read_sql(sql, conn, params=params)

    if df_raw.empty:
        return pd.DataFrame()

    type_map = {1: "ДОЛ", 2: "санат", 3: "ЛДП", 4: "Палаточный"}
    df_raw['type_name'] = df_raw['type_lager_id'].map(type_map).fillna("Другое")
    df_raw['is_active'] = df_raw['last_login'].notna()

    # === Основная группировка по региону ===
    report = df_raw.groupby(['federal_district_id', 'federal_district_name', 'region_id', 'region_name']).agg(
        ВСЕГО=('organization_id', 'nunique'),
        активных=('is_active', 'sum'),
        Внесено_меню_всего=('menus_in_year', 'sum'),
        Внесено_детей=('total_kids', 'sum'),
        Заполнен_1_медосмотр=('med1', 'sum'),
        Заполнен_2_медосмотр=('med2', 'sum')
    ).reset_index()

    # === Подсчёт по типам лагерей (самый надёжный способ) ===
    type_stats = df_raw.groupby(['federal_district_id', 'region_id', 'type_lager_id']).agg(
        ВСЕГО=('organization_id', 'nunique'),
        активных=('is_active', 'sum'),
        Внесено_меню=('menus_in_year', 'sum')
    ).reset_index()

    # Добавляем колонки для каждого типа
    for t_id, suffix in [(1, 'ДОЛ'), (2, 'санат'), (3, 'ЛДП'), (4, 'Палаточный')]:
        temp = type_stats[type_stats['type_lager_id'] == t_id].copy()
        if not temp.empty:
            temp = temp.groupby(['federal_district_id', 'region_id']).agg(
                **{f'ВСЕГО_{suffix}': ('ВСЕГО', 'sum')},
                **{f'активных_{suffix}': ('активных', 'sum')},
                **{f'Внесено_меню_{suffix}': ('Внесено_меню', 'sum')}
            ).reset_index()
            report = report.merge(temp, on=['federal_district_id', 'region_id'], how='left')

    # Заполняем отсутствующие колонки нулями
    for suffix in ['ДОЛ', 'санат', 'ЛДП', 'Палаточный']:
        for prefix in ['ВСЕГО_', 'активных_', 'Внесено_меню_']:
            col = prefix + suffix
            if col not in report.columns:
                report[col] = 0

    # === Формирование финального отчёта с правильной нумерацией ===
    final_rows = []
    counter = 1
    current_district = None

    for _, row in report.iterrows():
        if row['federal_district_name'] != current_district and current_district is not None:
            # Итог по округу
            counter = 1
            district_total = report[report['federal_district_name'] == current_district].sum(numeric_only=True)
            district_total['federal_district_name'] = current_district
            district_total['region_name'] = 'Итого по округу'
            district_total['№'] = None
            final_rows.append(district_total)

        # Строка региона
        row_dict = row.to_dict()
        row_dict['№'] = counter
        final_rows.append(row_dict)
        counter += 1
        current_district = row['federal_district_name']

    # Последний итог по округу
    if current_district:
        counter = 1
        district_total = report[report['federal_district_name'] == current_district].sum(numeric_only=True)
        district_total['federal_district_name'] = current_district
        district_total['region_name'] = 'Итого по округу'
        district_total['№'] = None
        final_rows.append(district_total)

    # Общий итог
    total_row = report.sum(numeric_only=True).to_frame().T
    total_row['federal_district_name'] = 'ИТОГ'
    total_row['region_name'] = ''
    total_row['№'] = None
    final_rows.append(total_row.iloc[0])

    final = pd.DataFrame(final_rows)

    # Точный порядок колонок под твой шаблон
    final = final.reindex(columns=[
        '№', 'federal_district_name', 'region_name', 'ВСЕГО',
        'ВСЕГО_ДОЛ', 'ВСЕГО_санат', 'ВСЕГО_ЛДП', 'ВСЕГО_Палаточный',
        'активных', 'активных_ДОЛ', 'активных_санат', 'активных_ЛДП', 'активных_Палаточный',
        'Внесено_меню_всего', 'Внесено_меню_ДОЛ', 'Внесено_меню_санат', 'Внесено_меню_ЛДП', 'Внесено_меню_Палаточный',
        'Внесено_детей', 'Заполнен_1_медосмотр', 'Заполнен_2_медосмотр'
    ], fill_value=0)

    final = final.fillna(0)

    return final
    # ====================== GUI ======================
class DolReportApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Отчёт по ДОЛ — Общая информация")
        self.root.geometry("1150x720")

        # Левая панель — Управление
        left_frame = tk.Frame(root, padx=20, pady=15)
        left_frame.pack(side=tk.LEFT, fill=tk.Y)

        tk.Label(left_frame, text="Отчёт по ДОЛ в ПС", font=("Arial", 16, "bold")).pack(pady=(0, 20))

        tk.Label(left_frame, text="Год:").pack(anchor="w")
        self.year_var = tk.StringVar(value="2026")
        ttk.Entry(left_frame, textvariable=self.year_var, width=15).pack(anchor="w", pady=4)

        tk.Label(left_frame, text="Сезон:").pack(anchor="w")
        self.season_var = tk.StringVar(value="0")
        self.season_combo = ttk.Combobox(left_frame, textvariable=self.season_var, width=28, state="readonly")
        self.season_combo.pack(anchor="w", pady=4)

        tk.Label(left_frame, text="Федеральный округ:").pack(anchor="w")
        self.fd_var = tk.StringVar(value="0")
        self.fd_combo = ttk.Combobox(left_frame, textvariable=self.fd_var, width=35, state="readonly")
        self.fd_combo.pack(anchor="w", pady=4)
        self.fd_combo.bind("<<ComboboxSelected>>", self.on_district_change)

        tk.Label(left_frame, text="Субъект Федерации:").pack(anchor="w")
        self.region_var = tk.StringVar(value="0")
        self.region_combo = ttk.Combobox(left_frame, textvariable=self.region_var, width=35, state="readonly")
        self.region_combo.pack(anchor="w", pady=4)

        tk.Label(left_frame, text="Тип лагеря (0 = Все):").pack(anchor="w")
        self.type_var = tk.StringVar(value="0")
        ttk.Entry(left_frame, textvariable=self.type_var, width=15).pack(anchor="w", pady=4)

        tk.Button(left_frame, text="Сформировать отчёт", command=self.run_report,
                  bg="#006400", fg="white", font=("Arial", 12, "bold"), height=2).pack(pady=25)

        # Правая панель — Лог
        right_frame = tk.Frame(root, padx=15, pady=15)
        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        tk.Label(right_frame, text="Лог выполнения:", font=("Arial", 10, "bold")).pack(anchor="w")
        self.log_text = scrolledtext.ScrolledText(right_frame, height=32, width=70, state='disabled', font=("Consolas", 9))
        self.log_text.pack(fill=tk.BOTH, expand=True)

        self.load_data()

    def log(self, message):
        self.log_text.config(state='normal')
        self.log_text.insert(tk.END, f"{message}\n")
        self.log_text.see(tk.END)
        self.log_text.config(state='disabled')
        self.root.update_idletasks()

    def load_data(self):
        try:
            self.log("Загрузка справочников из БД...")
            self.district_list, self.region_list, self.season_list = load_references()
            self.fd_combo['values'] = self.district_list
            self.season_combo['values'] = self.season_list
            self.region_combo['values'] = self.region_list
            self.log("Справочники успешно загружены.")
        except Exception as e:
            self.log(f"Ошибка загрузки справочников: {e}")

    def on_district_change(self, event=None):
        selected = self.fd_var.get()
        if selected.startswith("0 -"):
            self.region_combo['values'] = self.region_list
            self.region_var.set("0")
            return
        try:
            fd_id = int(selected.split(" - ")[0])
            with engine.connect() as conn:
                regions = pd.read_sql(text("SELECT id, name FROM region WHERE district_id = :fd ORDER BY name"),
                                      conn, params={"fd": fd_id})
            new_list = ["0 - Все"] + [f"{int(row['id'])} - {row['name']}" for _, row in regions.iterrows()]
            self.region_combo['values'] = new_list
            self.region_var.set("0")
        except Exception as e:
            self.log(f"Ошибка фильтрации регионов: {e}")

    def run_report(self):
        try:
            year = int(self.year_var.get())
            season_str = self.season_var.get().split(" - ")[0]
            fd_str = self.fd_var.get()
            fd_id = int(fd_str.split(" - ")[0]) if not fd_str.startswith("0 -") else None
            reg_str = self.region_var.get()
            reg_id = int(reg_str.split(" - ")[0]) if not reg_str.startswith("0 -") else None
            type_id = int(self.type_var.get()) if self.type_var.get() != "0" else None

            self.log(f"→ Запуск формирования отчёта за {year} год, сезон: {season_str}")

            df = generate_dol_report(year, season_str, fd_id, reg_id, type_id)

            if df.empty:
                messagebox.showwarning("Нет данных", "По выбранным параметрам данных не найдено.")
                self.log("Нет данных по фильтрам.")
                return

            self.log(f"Отчёт сформирован. Строк: {len(df)} | Колонок: {len(df.columns)}")

            # Загружаем шаблон и вставляем данные
            wb = openpyxl.load_workbook("pattern.xlsx")
            ws = wb.active

            start_row = 5
            for r_idx, row_data in enumerate(dataframe_to_rows(df, index=False, header=False), start=start_row):
                for c_idx, value in enumerate(row_data, start=1):
                    ws.cell(row=r_idx, column=c_idx, value=value)

            save_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel файлы", "*.xlsx")],
                initialfile=f"ДОЛ_отчет_{year}_сезон_{season_str}.xlsx"
            )

            if save_path:
                wb.save(save_path)
                messagebox.showinfo("Успех!", f"Отчёт успешно сохранён:\n{save_path}")
                self.log(f"Файл сохранён: {save_path}")
            else:
                self.log("Сохранение отменено пользователем.")

        except Exception as e:
            error_msg = f"Ошибка: {str(e)}"
            messagebox.showerror("Ошибка", error_msg)
            self.log(error_msg)


if __name__ == "__main__":
    root = tk.Tk()
    app = DolReportApp(root)
    root.mainloop()