import pandas as pd
from sqlalchemy import create_engine, text
from urllib.parse import quote_plus
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext
import openpyxl
from openpyxl.utils.dataframe import dataframe_to_rows
from config import DB_CONFIG
import sys
import os
import subprocess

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

    type_lager_list = [
        "0 - Все",
        "1 - ДОЛ",
        "2 - Санаторного типа",
        "3 - ЛДП / дневное пребывание",
        "4 - Палаточный"
    ]

    return district_list, region_list, season_list, type_lager_list


# ====================== ГЕНЕРАЦИЯ ОТЧЁТА ======================
# ====================== ГЕНЕРАЦИЯ ОТЧЁТА ======================
def generate_dol_report(year: int, season: str = "0", federal_district_id=0, region_id=0, type_lager_id=0):
    import pandas as pd
    from sqlalchemy import text

    year_start = int(pd.Timestamp(f'{year}-01-01').timestamp())
    year_end = int(pd.Timestamp(f'{year}-12-31 23:59:59').timestamp())

    # === ЗАПРОС ЧЕРЕЗ ПОДЗАПРОСЫ-АГРЕГАТЫ (без декартова произведения) ===
    base_sql = """
        SELECT
            fd.id AS federal_district_id,
            fd.name AS federal_district_name,
            r.id AS region_id,
            r.name AS region_name,
            o.id AS organization_id,
            o.type_lager_id,

            login_stats.last_login,

            COALESCE(menu_stats.total_menus, 0) AS total_menus,
            COALESCE(menu_stats.menus_in_year, 0) AS menus_in_year,

            COALESCE(kid_stats.total_kids, 0) AS total_kids,
            COALESCE(kid_stats.med1, 0) AS med1,
            COALESCE(kid_stats.med2, 0) AS med2,
            COALESCE(kid_stats.med_full, 0) AS med_full,

            COALESCE(smena_stats.kids_smena1, 0) AS kids_smena1,
            COALESCE(smena_stats.med1_smena1, 0) AS med1_smena1,
            COALESCE(smena_stats.med2_smena1, 0) AS med2_smena1,
            COALESCE(smena_stats.med_full_smena1, 0) AS med_full_smena1,

            COALESCE(smena_stats.kids_smena2, 0) AS kids_smena2,
            COALESCE(smena_stats.med1_smena2, 0) AS med1_smena2,
            COALESCE(smena_stats.med2_smena2, 0) AS med2_smena2,
            COALESCE(smena_stats.med_full_smena2, 0) AS med_full_smena2,

            COALESCE(smena_stats.kids_smena3, 0) AS kids_smena3,
            COALESCE(smena_stats.med1_smena3, 0) AS med1_smena3,
            COALESCE(smena_stats.med2_smena3, 0) AS med2_smena3,
            COALESCE(smena_stats.med_full_smena3, 0) AS med_full_smena3,

            COALESCE(smena_stats.kids_smena4, 0) AS kids_smena4,
            COALESCE(smena_stats.med1_smena4, 0) AS med1_smena4,
            COALESCE(smena_stats.med2_smena4, 0) AS med2_smena4,
            COALESCE(smena_stats.med_full_smena4, 0) AS med_full_smena4

        FROM organization o
        LEFT JOIN federal_district fd ON fd.id = o.federal_district_id
        LEFT JOIN region r ON r.id = o.region_id

        -- Дата последнего входа: агрегируем по организации ДО join
        LEFT JOIN (
            SELECT u.organization_id, MAX(uas.created_at) AS last_login
            FROM user u
            JOIN user_autorization_statistic uas
                ON uas.user_id = u.id AND YEAR(uas.created_at) = :year
            GROUP BY u.organization_id
        ) login_stats ON login_stats.organization_id = o.id

        -- Меню: агрегируем по организации ДО join
        LEFT JOIN (
            SELECT
                organization_id,
                COUNT(DISTINCT id) AS total_menus,
                COUNT(DISTINCT CASE WHEN date_end BETWEEN :ys AND :ye THEN id END) AS menus_in_year
            FROM menus
            WHERE status_archive = 0
            GROUP BY organization_id
        ) menu_stats ON menu_stats.organization_id = o.id

        -- Дети (по выбранному фильтру сезона) + медосмотры: агрегируем по организации ДО join
        LEFT JOIN (
            SELECT
                organization_id,
                COUNT(DISTINCT dedup_id) AS total_kids,
                COUNT(DISTINCT CASE WHEN has_med1 = 1 THEN dedup_id END) AS med1,
                COUNT(DISTINCT CASE WHEN has_med2 = 1 THEN dedup_id END) AS med2,
                COUNT(DISTINCT CASE WHEN med1_full = 1 AND med2_full = 1 THEN dedup_id END) AS med_full
            FROM (
                -- Уровень 1: считаем по каждому ребёнку отдельно, есть ли у него
                -- медосмотр 1 / медосмотр 2, и полностью ли заполнены поля в каждом из них
                SELECT
                    k.organization_id,
                    COALESCE(k.unique_number, k.id) AS dedup_id,

                    MAX(CASE WHEN med.number_med = 0 THEN 1 ELSE 0 END) AS has_med1,
                    MAX(CASE WHEN med.number_med = 1 THEN 1 ELSE 0 END) AS has_med2,

                    MAX(CASE WHEN med.number_med = 0
                             AND med.body_length IS NOT NULL
                             AND med.body_weight IS NOT NULL
                             AND med.capacity_lungs IS NOT NULL
                             AND med.left_hand IS NOT NULL
                             AND med.right_hand IS NOT NULL
                        THEN 1 ELSE 0 END) AS med1_full,

                    MAX(CASE WHEN med.number_med = 1
                             AND med.body_length IS NOT NULL
                             AND med.body_weight IS NOT NULL
                             AND med.capacity_lungs IS NOT NULL
                             AND med.left_hand IS NOT NULL
                             AND med.right_hand IS NOT NULL
                        THEN 1 ELSE 0 END) AS med2_full

                FROM kids k
                LEFT JOIN medicals med ON med.kids_id = k.id
                WHERE k.year = :year
                  AND (k.season = :season OR :season = '0')
                GROUP BY k.organization_id, COALESCE(k.unique_number, k.id)
            ) kid_level
            GROUP BY organization_id
        ) kid_stats ON kid_stats.organization_id = o.id

        -- Лето (season = 2), разбивка по сменам 1-4: агрегируем по организации ДО join.
        -- Не зависит от выбранного в интерфейсе фильтра "Сезон".
        LEFT JOIN (
            SELECT
                organization_id,

                COUNT(DISTINCT CASE WHEN change_camp = '1' THEN dedup_id END) AS kids_smena1,
                COUNT(DISTINCT CASE WHEN change_camp = '1' AND has_med1 = 1 THEN dedup_id END) AS med1_smena1,
                COUNT(DISTINCT CASE WHEN change_camp = '1' AND has_med2 = 1 THEN dedup_id END) AS med2_smena1,
                COUNT(DISTINCT CASE WHEN change_camp = '1' AND med1_full = 1 AND med2_full = 1 THEN dedup_id END) AS med_full_smena1,

                COUNT(DISTINCT CASE WHEN change_camp = '2' THEN dedup_id END) AS kids_smena2,
                COUNT(DISTINCT CASE WHEN change_camp = '2' AND has_med1 = 1 THEN dedup_id END) AS med1_smena2,
                COUNT(DISTINCT CASE WHEN change_camp = '2' AND has_med2 = 1 THEN dedup_id END) AS med2_smena2,
                COUNT(DISTINCT CASE WHEN change_camp = '2' AND med1_full = 1 AND med2_full = 1 THEN dedup_id END) AS med_full_smena2,

                COUNT(DISTINCT CASE WHEN change_camp = '3' THEN dedup_id END) AS kids_smena3,
                COUNT(DISTINCT CASE WHEN change_camp = '3' AND has_med1 = 1 THEN dedup_id END) AS med1_smena3,
                COUNT(DISTINCT CASE WHEN change_camp = '3' AND has_med2 = 1 THEN dedup_id END) AS med2_smena3,
                COUNT(DISTINCT CASE WHEN change_camp = '3' AND med1_full = 1 AND med2_full = 1 THEN dedup_id END) AS med_full_smena3,

                COUNT(DISTINCT CASE WHEN change_camp = '4' THEN dedup_id END) AS kids_smena4,
                COUNT(DISTINCT CASE WHEN change_camp = '4' AND has_med1 = 1 THEN dedup_id END) AS med1_smena4,
                COUNT(DISTINCT CASE WHEN change_camp = '4' AND has_med2 = 1 THEN dedup_id END) AS med2_smena4,
                COUNT(DISTINCT CASE WHEN change_camp = '4' AND med1_full = 1 AND med2_full = 1 THEN dedup_id END) AS med_full_smena4

            FROM (
                -- Уровень 1: считаем по каждому ребёнку в каждой смене отдельно
                SELECT
                    k.organization_id,
                    k.change_camp,
                    COALESCE(k.unique_number, k.id) AS dedup_id,

                    MAX(CASE WHEN med.number_med = 0 THEN 1 ELSE 0 END) AS has_med1,
                    MAX(CASE WHEN med.number_med = 1 THEN 1 ELSE 0 END) AS has_med2,

                    MAX(CASE WHEN med.number_med = 0
                             AND med.body_length IS NOT NULL
                             AND med.body_weight IS NOT NULL
                             AND med.capacity_lungs IS NOT NULL
                             AND med.left_hand IS NOT NULL
                             AND med.right_hand IS NOT NULL
                        THEN 1 ELSE 0 END) AS med1_full,

                    MAX(CASE WHEN med.number_med = 1
                             AND med.body_length IS NOT NULL
                             AND med.body_weight IS NOT NULL
                             AND med.capacity_lungs IS NOT NULL
                             AND med.left_hand IS NOT NULL
                             AND med.right_hand IS NOT NULL
                        THEN 1 ELSE 0 END) AS med2_full

                FROM kids k
                LEFT JOIN medicals med ON med.kids_id = k.id
                WHERE k.year = :year
                  AND k.season = '2'
                GROUP BY k.organization_id, k.change_camp, COALESCE(k.unique_number, k.id)
            ) smena_level
            GROUP BY organization_id
        ) smena_stats ON smena_stats.organization_id = o.id

        WHERE o.type_org = 1
          AND o.id NOT IN (10,156,143,134,30,16193,18090)
          AND o.federal_district_id IS NOT NULL
          AND o.region_id IS NOT NULL
    """

    params = {
        "year": year,
        "ys": year_start,
        "ye": year_end,
        "season": season
    }

    # === Дополнительные WHERE ===
    where_clauses = []
    if federal_district_id:
        where_clauses.append("o.federal_district_id = :fd_id")
        params["fd_id"] = federal_district_id
    if region_id:
        where_clauses.append("o.region_id = :reg_id")
        params["reg_id"] = region_id
    if type_lager_id:
        where_clauses.append("o.type_lager_id = :type_id")
        params["type_id"] = type_lager_id

    if where_clauses:
        base_sql += " AND " + " AND ".join(where_clauses)

    sql = text(base_sql)

    with engine.connect() as conn:
        df_raw = pd.read_sql(sql, conn, params=params)

    if df_raw.empty:
        return pd.DataFrame()

    # ---------------------------------------
    # ЛОГИКА
    # ---------------------------------------

    df_raw["has_login"] = df_raw["last_login"].notna()

    # Активная организация = входит в ВСЕГО + есть дети + есть меню
    df_raw["is_active"] = (
        (df_raw["total_kids"] > 0) |
        (df_raw["menus_in_year"] > 0)
    )


    type_map = {
        1: "ДОЛ",
        2: "санат",
        3: "ЛДП",
        4: "Палаточный"
    }

    df_raw["type_name"] = df_raw["type_lager_id"].map(type_map)

    # ---------------------------------------
    # ОСНОВНОЙ ОТЧЕТ
    # ---------------------------------------

    report = df_raw.groupby(
        [
            "federal_district_id",
            "federal_district_name",
            "region_id",
            "region_name"
        ]
    ).agg(
        ВСЕГО=("has_login", "sum"),
        активных=("is_active", "sum"),
        Внесено_меню_всего=("menus_in_year", "sum"),
        Внесено_детей=("total_kids", "sum"),
        Заполнен_1_медосмотр=("med1", "sum"),
        Заполнен_2_медосмотр=("med2", "sum"),
        Заполнены_все_поля_медосмотр=("med_full", "sum"),

        Лето_1_смена_детей=("kids_smena1", "sum"),
        Лето_1_смена_медосмотр1=("med1_smena1", "sum"),
        Лето_1_смена_медосмотр2=("med2_smena1", "sum"),
        Лето_1_смена_полный_медосмотр=("med_full_smena1", "sum"),

        Лето_2_смена_детей=("kids_smena2", "sum"),
        Лето_2_смена_медосмотр1=("med1_smena2", "sum"),
        Лето_2_смена_медосмотр2=("med2_smena2", "sum"),
        Лето_2_смена_полный_медосмотр=("med_full_smena2", "sum"),

        Лето_3_смена_детей=("kids_smena3", "sum"),
        Лето_3_смена_медосмотр1=("med1_smena3", "sum"),
        Лето_3_смена_медосмотр2=("med2_smena3", "sum"),
        Лето_3_смена_полный_медосмотр=("med_full_smena3", "sum"),

        Лето_4_смена_детей=("kids_smena4", "sum"),
        Лето_4_смена_медосмотр1=("med1_smena4", "sum"),
        Лето_4_смена_медосмотр2=("med2_smena4", "sum"),
        Лето_4_смена_полный_медосмотр=("med_full_smena4", "sum")
    ).reset_index()

    # ---------------------------------------
    # ПО ТИПАМ ЛАГЕРЕЙ
    # ---------------------------------------

    type_stats = df_raw.groupby(
        [
            "federal_district_id",
            "region_id",
            "type_lager_id"
        ]
    ).agg(
        ВСЕГО=("has_login", "sum"),
        активных=("is_active", "sum"),
        Внесено_меню=("menus_in_year", "sum")
    ).reset_index()

    for t_id, suffix in [
        (1, "ДОЛ"),
        (2, "санат"),
        (3, "ЛДП"),
        (4, "Палаточный")
    ]:

        temp = type_stats[type_stats["type_lager_id"] == t_id].copy()

        if temp.empty:
            continue

        temp = temp.groupby(
            ["federal_district_id", "region_id"]
        ).agg(
            **{
                f"ВСЕГО_{suffix}": ("ВСЕГО", "sum"),
                f"активных_{suffix}": ("активных", "sum"),
                f"Внесено_меню_{suffix}": ("Внесено_меню", "sum"),
            }
        ).reset_index()

        report = report.merge(
            temp,
            on=["federal_district_id", "region_id"],
            how="left"
        )

    # ---------------------------------------
    # ДОБАВЛЯЕМ ПУСТЫЕ КОЛОНКИ
    # ---------------------------------------

    for suffix in ["ДОЛ", "санат", "ЛДП", "Палаточный"]:
        for prefix in ["ВСЕГО_", "активных_", "Внесено_меню_"]:
            col = prefix + suffix
            if col not in report.columns:
                report[col] = 0

    # ---------------------------------------
    # ОСТАВЛЯЕМ НЕПУСТЫЕ РЕГИОНЫ
    # ---------------------------------------

    numeric_cols = [
        "ВСЕГО",
        "активных",
        "Внесено_меню_всего",
        "Внесено_детей",
        "Заполнен_1_медосмотр",
        "Заполнен_2_медосмотр",
        "Заполнены_все_поля_медосмотр"
    ] + [
        c for c in report.columns
        if c.startswith(("ВСЕГО_", "активных_", "Внесено_меню_", "Лето_"))
    ]

    report = report[report[numeric_cols].sum(axis=1) > 0].reset_index(drop=True)

    if report.empty:
        return pd.DataFrame()

    # ---------------------------------------
    # ИТОГИ
    # ---------------------------------------

    final_rows = []
    counter = 1
    current_district = None

    for _, row in report.iterrows():

        if current_district is not None and row["federal_district_name"] != current_district:
            subtotal = report[
                report["federal_district_name"] == current_district
            ].sum(numeric_only=True)

            subtotal["№"] = None
            subtotal["federal_district_name"] = current_district
            subtotal["region_name"] = "Итого по округу"

            final_rows.append(subtotal)
            counter = 1

        row_dict = row.to_dict()
        row_dict["№"] = counter
        final_rows.append(row_dict)

        counter += 1
        current_district = row["federal_district_name"]

    if current_district is not None:
        subtotal = report[
            report["federal_district_name"] == current_district
        ].sum(numeric_only=True)

        subtotal["№"] = None
        subtotal["federal_district_name"] = current_district
        subtotal["region_name"] = "Итого по округу"

        final_rows.append(subtotal)

    grand_total = report.sum(numeric_only=True)
    grand_total["№"] = None
    grand_total["federal_district_name"] = "ИТОГ"
    grand_total["region_name"] = ""

    final_rows.append(grand_total)

    final = pd.DataFrame(final_rows)

    final = final.reindex(columns=[
        "№",
        "federal_district_name",
        "region_name",

        "ВСЕГО",
        "ВСЕГО_ДОЛ",
        "ВСЕГО_санат",
        "ВСЕГО_ЛДП",
        "ВСЕГО_Палаточный",

        "активных",
        "активных_ДОЛ",
        "активных_санат",
        "активных_ЛДП",
        "активных_Палаточный",

        "Внесено_меню_всего",
        "Внесено_меню_ДОЛ",
        "Внесено_меню_санат",
        "Внесено_меню_ЛДП",
        "Внесено_меню_Палаточный",

        "Внесено_детей",
        "Заполнен_1_медосмотр",
        "Заполнен_2_медосмотр",
        "Заполнены_все_поля_медосмотр",

        "Лето_1_смена_детей",
        "Лето_1_смена_медосмотр1",
        "Лето_1_смена_медосмотр2",
        "Лето_1_смена_полный_медосмотр",

        "Лето_2_смена_детей",
        "Лето_2_смена_медосмотр1",
        "Лето_2_смена_медосмотр2",
        "Лето_2_смена_полный_медосмотр",

        "Лето_3_смена_детей",
        "Лето_3_смена_медосмотр1",
        "Лето_3_смена_медосмотр2",
        "Лето_3_смена_полный_медосмотр",

        "Лето_4_смена_детей",
        "Лето_4_смена_медосмотр1",
        "Лето_4_смена_медосмотр2",
        "Лето_4_смена_полный_медосмотр"
    ], fill_value=0)

    final = final.fillna(0)

    return final

# ====================== GUI ======================
class DolReportApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Отчёт по ДОЛ — Общая информация")
        self.root.geometry("800x580")          # Уменьшено примерно в 2 раза
        self.root.resizable(False, False)

        # Левая панель — Управление
        left_frame = tk.Frame(root, padx=15, pady=15)
        left_frame.pack(side=tk.LEFT, fill=tk.Y)

        tk.Label(left_frame, text="Отчёт по ДОЛ в ПС", font=("Arial", 14, "bold")).pack(pady=(0, 15))

        tk.Label(left_frame, text="Год:").pack(anchor="w")
        self.year_var = tk.StringVar(value="2026")
        ttk.Entry(left_frame, textvariable=self.year_var, width=12).pack(anchor="w", pady=4)

        tk.Label(left_frame, text="Сезон:").pack(anchor="w")
        self.season_var = tk.StringVar(value="0")
        self.season_combo = ttk.Combobox(left_frame, textvariable=self.season_var, width=25, state="readonly")
        self.season_combo.pack(anchor="w", pady=4)

        tk.Label(left_frame, text="Федеральный округ:").pack(anchor="w")
        self.fd_var = tk.StringVar(value="0")
        self.fd_combo = ttk.Combobox(left_frame, textvariable=self.fd_var, width=32, state="readonly")
        self.fd_combo.pack(anchor="w", pady=4)
        self.fd_combo.bind("<<ComboboxSelected>>", self.on_district_change)

        tk.Label(left_frame, text="Субъект Федерации:").pack(anchor="w")
        self.region_var = tk.StringVar(value="0")
        self.region_combo = ttk.Combobox(left_frame, textvariable=self.region_var, width=32, state="readonly")
        self.region_combo.pack(anchor="w", pady=4)

        tk.Label(left_frame, text="Тип лагеря:").pack(anchor="w")
        self.type_var = tk.StringVar(value="0")
        self.type_combo = ttk.Combobox(left_frame, textvariable=self.type_var, width=32, state="readonly")
        self.type_combo.pack(anchor="w", pady=4)

        btn_frame = tk.Frame(left_frame)
        btn_frame.pack(pady=20)

        tk.Button(btn_frame, text="Сформировать отчёт", command=self.run_report,
                  bg="#006400", fg="white", font=("Arial", 11, "bold"), width=20, height=2).pack(side=tk.LEFT, padx=5)

        tk.Button(btn_frame, text="Перезапустить программу", command=self.restart_app,
                  bg="#8B0000", fg="white", font=("Arial", 10), width=20).pack(side=tk.LEFT, padx=5)

        # Правая панель — Лог
        right_frame = tk.Frame(root, padx=10, pady=10)
        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        tk.Label(right_frame, text="История выполнения:", font=("Arial", 10, "bold")).pack(anchor="w")
        self.log_text = scrolledtext.ScrolledText(right_frame, height=28, width=75, state='disabled', font=("Consolas", 9))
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
            self.district_list, self.region_list, self.season_list, self.type_list = load_references()
            self.fd_combo['values'] = self.district_list
            self.season_combo['values'] = self.season_list
            self.region_combo['values'] = self.region_list
            self.type_combo['values'] = self.type_list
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
            # === Валидация года ===
            try:
                year = int(self.year_var.get())
                if year < 2000 or year > 2100:
                    raise ValueError("Неверный диапазон")
            except:
                messagebox.showerror("Ошибка", "Введите корректный год (2000-2100)!")
                return

            # === Получаем сезон ===
            season_str = self.season_var.get().split(" - ")[0]
            if season_str not in ["0", "1", "2", "3", "4"]:
                season_str = "0"

            # === Получаем фильтры ===
            fd_str = self.fd_var.get()
            fd_id = int(fd_str.split(" - ")[0]) if fd_str and not fd_str.startswith("0 -") else 0

            reg_str = self.region_var.get()
            reg_id = int(reg_str.split(" - ")[0]) if reg_str and not reg_str.startswith("0 -") else 0

            type_str = self.type_var.get()
            type_id = int(type_str.split(" - ")[0]) if type_str and not type_str.startswith("0 -") else 0

            # === Логирование ===
            self.log("="*70)
            self.log(f"ЗАПУСК ОТЧЁТА | Год: {year} | Сезон: {season_str}")
            self.log(f"ФО: {fd_str if fd_id != 0 else 'Все'}")
            self.log(f"Регион: {reg_str if reg_id != 0 else 'Все'}")
            self.log(f"Тип лагеря: {type_str if type_id != 0 else 'Все'}")
            self.log(f"Параметры запроса: year={year}, season={season_str}, fd={fd_id}, reg={reg_id}, type={type_id}")
            self.log("Выполняется запрос к базе данных...")

            # === Запуск ===
            self.root.config(cursor="wait")
            self.root.update_idletasks()

            df = generate_dol_report(year, season_str, fd_id, reg_id, type_id)

            self.root.config(cursor="")

            if df.empty:
                messagebox.showwarning("Нет данных", "По выбранным параметрам данных не найдено.")
                self.log("Результат: Нет данных по выбранным фильтрам.")
                return

            self.log(f"✅ Запрос выполнен успешно. Строк: {len(df)} | Колонок: {len(df.columns)}")

            # === Сохранение в Excel ===
            self.log("Загрузка шаблона Excel...")
            try:
                wb = openpyxl.load_workbook("pattern.xlsx")
                self.log("✅ Шаблон pattern.xlsx загружен.")
            except FileNotFoundError:
                self.log("❌ Ошибка: файл pattern.xlsx не найден!")
                messagebox.showerror("Ошибка шаблона", "Не найден файл pattern.xlsx")
                return

            ws = wb.active
            start_row = 5
            for r_idx, row_data in enumerate(dataframe_to_rows(df, index=False, header=False), start=start_row):
                for c_idx, value in enumerate(row_data, start=1):
                    ws.cell(row=r_idx, column=c_idx, value=value)

            from datetime import datetime
            now = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
            default_filename = f"Отчет_по_лагерям_{year}_сезон_{season_str}_{now}.xlsx"

            save_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel файлы", "*.xlsx")],
                initialfile=default_filename
            )

            if save_path:
                wb.save(save_path)
                messagebox.showinfo("Успех!", f"Отчёт успешно сохранён:\n{save_path}")
                self.log(f"✅ Файл успешно сохранён: {save_path}")
            else:
                self.log("Сохранение отменено пользователем.")

        except Exception as e:
            self.root.config(cursor="")
            error_msg = f"Критическая ошибка: {str(e)}"
            messagebox.showerror("Ошибка", error_msg)
            self.log(f"❌ {error_msg}")

    def restart_app(self):
        if messagebox.askyesno("Перезапуск", "Перезапустить программу?"):
            self.root.destroy()
            python = sys.executable
            os.execl(python, python, *sys.argv)


if __name__ == "__main__":
    root = tk.Tk()
    app = DolReportApp(root)
    root.mainloop()