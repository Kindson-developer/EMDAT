import os
import sys
import json
import pandas as pd
import django
from django.apps import AppConfig
from django.conf import settings
from django.core.management import call_command, execute_from_command_line

# =============================================================================
# REGISTER THIS SINGLE-FILE SCRIPT AS A REAL DJANGO APP ("emdat_app")
# =============================================================================
# ClimateChangeDisaster declares Meta.app_label = "emdat_app". Django requires
# that label to map to an installed AppConfig. We expose this same module under
# the name "emdat_app" and declare its AppConfig below, before django.setup().
class EmdatAppConfig(AppConfig):
    name = "emdat_app"
    label = "emdat_app"
    verbose_name = "EM-DAT Climate Disaster"
    default_auto_field = "django.db.models.BigAutoField"


if "emdat_app" not in sys.modules:
    sys.modules["emdat_app"] = sys.modules[__name__]

# =============================================================================
# DATABASE & FILE CONFIGURATION
# =============================================================================
DB_USER = os.environ.get("DB_USER", "superman")
DB_PASSWORD = os.environ.get("DB_PASSWORD", "12345678")
DB_HOST = os.environ.get("DB_HOST", "localhost")
DB_PORT = os.environ.get("DB_PORT", "5432")
DB_NAME = os.environ.get("DB_NAME", "superdb")
TABLE_NAME = "climate_change_disaster"
DEFAULT_EXCEL = "emdat_20261224(raw).xlsx"
EXPORT_CSV = "Climate_Change_Disaster.csv"

# =============================================================================
# 1. DJANGO SETTINGS CONFIGURATION
# =============================================================================
if not settings.configured:
    settings.configure(
        DEBUG=True,
        SECRET_KEY=os.environ.get("DJANGO_SECRET_KEY", "emdat_django_super_secret_key"),
        ALLOWED_HOSTS=["*"],
        ROOT_URLCONF=__name__,
        INSTALLED_APPS=[
            "django.contrib.admin",
            "django.contrib.auth",
            "django.contrib.contenttypes",
            "django.contrib.sessions",
            "django.contrib.messages",
            "django.contrib.staticfiles",
            "django.contrib.humanize",
            "emdat_app",          # <-- registers this single-file script as an app
        ],
        MIDDLEWARE=[
            "django.middleware.security.SecurityMiddleware",
            "django.contrib.sessions.middleware.SessionMiddleware",
            "django.middleware.common.CommonMiddleware",
            "django.middleware.csrf.CsrfViewMiddleware",
            "django.contrib.auth.middleware.AuthenticationMiddleware",
            "django.contrib.messages.middleware.MessageMiddleware",
            "django.middleware.clickjacking.XFrameOptionsMiddleware",
        ],
        TEMPLATES=[
            {
                "BACKEND": "django.template.backends.django.DjangoTemplates",
                "DIRS": [],
                "APP_DIRS": True,
                "OPTIONS": {
                    "context_processors": [
                        "django.template.context_processors.debug",
                        "django.template.context_processors.request",
                        "django.contrib.auth.context_processors.auth",
                        "django.contrib.messages.context_processors.messages",
                    ],
                },
            },
        ],
        DATABASES={
            "default": {
                "ENGINE": "django.db.backends.postgresql",
                "NAME": DB_NAME,
                "USER": DB_USER,
                "PASSWORD": DB_PASSWORD,
                "HOST": DB_HOST,
                "PORT": DB_PORT,
            }
        },
        STATIC_URL="/static/",
        DEFAULT_AUTO_FIELD="django.db.models.BigAutoField",
        USE_TZ=True,
        USE_THOUSAND_SEPARATOR=True,
        DATA_UPLOAD_MAX_MEMORY_SIZE=52428800,
        FILE_UPLOAD_MAX_MEMORY_SIZE=52428800,
    )

django.setup()

from django.db import models, connection
from django.db.models import Q, Count, Sum
from django.core.paginator import Paginator
from django.http import HttpResponse
from django.shortcuts import render, redirect, get_object_or_404
from django.template import engines
from django.urls import path
from django.contrib import admin, messages
from django.contrib.auth import get_user_model
from django.views.decorators.http import require_POST
from django import forms

# =============================================================================
# 2. DJANGO ORM MODEL MAPPED TO climate_change_disaster
# =============================================================================
class ClimateChangeDisaster(models.Model):
    disno = models.CharField(max_length=100, primary_key=True, db_column="disno", verbose_name="DisNo")
    disaster_group = models.CharField(max_length=100, null=True, blank=True, db_column="disaster_group")
    disaster_subgroup = models.CharField(max_length=100, null=True, blank=True, db_column="disaster_subgroup")
    disaster_type = models.CharField(max_length=100, null=True, blank=True, db_column="disaster_type")
    disaster_subtype = models.CharField(max_length=100, null=True, blank=True, db_column="disaster_subtype")
    iso = models.CharField(max_length=10, null=True, blank=True, db_column="iso", verbose_name="ISO")
    country = models.CharField(max_length=150, null=True, blank=True, db_column="country")
    subregion = models.CharField(max_length=150, null=True, blank=True, db_column="subregion")
    region = models.CharField(max_length=150, null=True, blank=True, db_column="region")
    start_year = models.IntegerField(null=True, blank=True, db_column="start_year")
    start_month = models.IntegerField(null=True, blank=True, db_column="start_month")
    total_deaths = models.FloatField(default=0, null=True, blank=True, db_column="total_deaths")
    total_affected = models.FloatField(default=0, null=True, blank=True, db_column="total_affected")
    total_economic_loss = models.FloatField(default=0, null=True, blank=True, db_column="total_economic_loss")
    cpi = models.FloatField(null=True, blank=True, db_column="cpi", verbose_name="CPI")

    class Meta:
        app_label = "emdat_app"
        db_table = TABLE_NAME
        managed = False
        ordering = ["-start_year", "disno"]
        verbose_name = "Climate Change Disaster"
        verbose_name_plural = "Climate Change Disasters"

    def __str__(self):
        return f"{self.disno} - {self.country} ({self.disaster_type})"


# =============================================================================
# 3. DJANGO ADMIN REGISTRATION & CUSTOM ACTIONS
# =============================================================================
@admin.action(description="Export selected disaster records to CSV")
def export_selected_to_csv(modeladmin, request, queryset):
    df = pd.DataFrame(list(queryset.values()))
    response = HttpResponse(content_type="text/csv; charset=utf-8")
    response["Content-Disposition"] = f'attachment; filename="selected_{EXPORT_CSV}"'
    df.to_csv(path_or_buf=response, index=False, encoding="utf-8")
    return response


class ClimateChangeDisasterAdmin(admin.ModelAdmin):
    list_display = (
        "disno",
        "disaster_subgroup",
        "disaster_type",
        "country",
        "iso",
        "region",
        "start_year",
        "start_month",
        "total_deaths",
        "total_affected",
        "total_economic_loss",
    )
    list_filter = (
        "disaster_subgroup",
        "disaster_type",
        "region",
        "start_year",
    )
    search_fields = (
        "disno",
        "country",
        "iso",
        "disaster_type",
        "disaster_subtype",
        "subregion",
    )
    ordering = ("-start_year", "disno")
    list_per_page = 25
    actions = [export_selected_to_csv]

    fieldsets = (
        ("Identification & Classification", {
            "fields": (
                "disno",
                "disaster_group",
                "disaster_subgroup",
                "disaster_type",
                "disaster_subtype",
            )
        }),
        ("Location", {
            "fields": (
                "country",
                "iso",
                "subregion",
                "region",
            )
        }),
        ("Timeline", {
            "fields": (
                "start_year",
                "start_month",
            )
        }),
        ("Impact & Economic Metrics", {
            "fields": (
                "total_deaths",
                "total_affected",
                "total_economic_loss",
                "cpi",
            )
        }),
    )

    def get_readonly_fields(self, request, obj=None):
        if obj:
            return ("disno",)
        return ()


admin.site.site_header = "EM-DAT Climate Disaster Administration"
admin.site.site_title = "EM-DAT Admin Portal"
admin.site.index_title = "Disaster Dataset Management"
admin.site.register(ClimateChangeDisaster, ClimateChangeDisasterAdmin)


# =============================================================================
# 4. AUTO-MIGRATION & DEFAULT SUPERUSER BOOTSTRAP
# =============================================================================
def ensure_system_tables_and_admin():
    try:
        call_command("migrate", interactive=False, verbosity=0)
        User = get_user_model()
        admin_user = os.environ.get("DJANGO_ADMIN_USER", "admin")
        admin_pass = os.environ.get("DJANGO_ADMIN_PASSWORD", "admin1234")
        admin_email = os.environ.get("DJANGO_ADMIN_EMAIL", "admin@example.com")
        if not User.objects.filter(is_superuser=True).exists():
            User.objects.create_superuser(
                username=admin_user,
                email=admin_email,
                password=admin_pass,
            )
            print(f"[Startup] Created default superuser -> username: '{admin_user}' | password: '{admin_pass}'")
    except Exception as exc:
        print(f"[Startup Warning] Could not auto-run migrations: {exc}")


# =============================================================================
# 5. DJANGO MODELFORM & FILE UPLOAD FORM
# =============================================================================
SUBGROUP_CHOICES = [
    ("Climatological", "Climatological"),
    ("Hydrological", "Hydrological"),
    ("Geophysical", "Geophysical"),
    ("Meteorological", "Meteorological"),
]

class DisasterForm(forms.ModelForm):
    disaster_subgroup = forms.ChoiceField(choices=SUBGROUP_CHOICES)

    class Meta:
        model = ClimateChangeDisaster
        fields = [
            "disno", "disaster_group", "disaster_subgroup", "disaster_type",
            "disaster_subtype", "iso", "country", "subregion", "region",
            "start_year", "start_month", "total_deaths", "total_affected",
            "total_economic_loss", "cpi",
        ]

    def __init__(self, *args, is_edit=False, **kwargs):
        super().__init__(*args, **kwargs)
        if is_edit:
            self.fields["disno"].disabled = True


class DataUploadForm(forms.Form):
    IMPORT_MODES = [
        ("replace", "Replace All Data (Drop & Reload Table)"),
        ("upsert", "Merge / Upsert Records (Update Existing & Add New)"),
    ]
    data_file = forms.FileField(
        label="Select EM-DAT Excel (.xlsx / .xls) or CSV (.csv) File",
        widget=forms.ClearableFileInput(attrs={"accept": ".xlsx,.xls,.csv"})
    )
    import_mode = forms.ChoiceField(
        choices=IMPORT_MODES,
        initial="replace",
        label="Import Mode"
    )


# =============================================================================
# 6. ETL & DATA CLEANING PIPELINE (SUPPORTS FILE PATH OR UPLOADED FILE)
# =============================================================================
def clean_col(c):
    return (
        str(c).strip()
         .replace(" ", "_")
         .replace(",", "")
         .replace("(", "")
         .replace(")", "")
         .replace("'", "")
         .replace("%", "pct")
         .replace(".", "")
         .lower()
    )

def map_americas(region, iso):
    north_america_isos = ["USA", "CAN", "MEX"]
    central_america_isos = ["BLZ", "CRI", "SLV", "GTM", "HND", "NIC", "PAN"]
    caribbean_isos = [
        "AIA", "ATG", "ABW", "BHS", "BRB", "VGB", "CYM", "CUB", "DMA", "DOM",
        "GRD", "GLP", "HTI", "JAM", "MTQ", "MSR", "ANT", "PRI", "KNA", "LCA",
        "VCT", "TTO", "TCA", "VIR", "BMU", "BLM", "MAF", "SXM"
    ]
    south_america_isos = [
        "ARG", "BOL", "BRA", "CHL", "COL", "ECU", "FLK", "GUF", "GUY", "PRY",
        "PER", "SUR", "URY", "VEN"
    ]
    if region == "Americas":
        if iso in north_america_isos or iso in central_america_isos or iso in caribbean_isos:
            return "North America"
        elif iso in south_america_isos:
            return "South America"
    return region

def ensure_disaster_table_exists():
    with connection.cursor() as cursor:
        cursor.execute(f"""
            CREATE TABLE IF NOT EXISTS {TABLE_NAME} (
                disno VARCHAR(100) PRIMARY KEY,
                disaster_group VARCHAR(100),
                disaster_subgroup VARCHAR(100),
                disaster_type VARCHAR(100),
                disaster_subtype VARCHAR(100),
                iso VARCHAR(10),
                country VARCHAR(150),
                subregion VARCHAR(150),
                region VARCHAR(150),
                start_year INTEGER,
                start_month INTEGER,
                total_deaths DOUBLE PRECISION DEFAULT 0,
                total_affected DOUBLE PRECISION DEFAULT 0,
                total_economic_loss DOUBLE PRECISION DEFAULT 0,
                cpi DOUBLE PRECISION
            );
        """)

def clear_all_disaster_data():
    ensure_disaster_table_exists()
    deleted_count, _ = ClimateChangeDisaster.objects.all().delete()
    return deleted_count

def clean_emdat_dataframe(raw_df):
    df = raw_df.copy()

    raw_to_standard = {
        "disno": "DisNo.",
        "disaster_group": "Disaster Group",
        "disaster_subgroup": "Disaster Subgroup",
        "disaster_type": "Disaster Type",
        "disaster_subtype": "Disaster Subtype",
        "iso": "ISO",
        "country": "Country",
        "subregion": "Subregion",
        "region": "Region",
        "start_year": "Start Year",
        "start_month": "Start Month",
        "total_deaths": "Total Deaths",
        "total_affected": "Total Affected",
        "total_economic_loss": "Total Damage, Adjusted ('000 US$)",
        "total_damage_adjusted_000_us": "Total Damage, Adjusted ('000 US$)",
        "cpi": "CPI",
    }
    rename_map = {}
    for col in df.columns:
        sanitized = clean_col(col)
        if col not in raw_to_standard.values() and sanitized in raw_to_standard:
            rename_map[col] = raw_to_standard[sanitized]
    if rename_map:
        df = df.rename(columns=rename_map)

    required_cols = [
        "DisNo.", "Disaster Group", "Disaster Subgroup", "Disaster Type",
        "Disaster Subtype", "ISO", "Country", "Subregion", "Region",
        "Start Year", "Start Month", "Total Deaths", "Total Affected",
        "Total Damage, Adjusted ('000 US$)", "CPI"
    ]
    missing_cols = [c for c in required_cols if c not in df.columns]
    if missing_cols:
        raise ValueError(f"Uploaded file is missing required columns: {', '.join(missing_cols)}")

    country_mapping = {
        "T??rkyie": "Türkiye",
        "T_rkiye": "Türkiye",
        "Türkiye": "Turkiye",
    }
    df["Country"] = df["Country"].replace(country_mapping)

    filtered_2 = df[required_cols].copy()

    filtered_2 = filtered_2[
        filtered_2["Disaster Subgroup"].isin(
            ["Climatological", "Hydrological", "Geophysical", "Meteorological"]
        )
    ].copy()

    filtered_2 = filtered_2.rename(
        columns={"Total Damage, Adjusted ('000 US$)": "Total Economic Loss"}
    )

    filtered_2["Disaster Type"] = filtered_2["Disaster Type"].replace({
        "Mass movement (wet)": "Mass movement",
        "Mass movement (dry)": "Mass movement"
    })

    filtered_2["Region"] = filtered_2.apply(
        lambda row: map_americas(row["Region"], row["ISO"]), axis=1
    )

    numerical_columns = ["Total Deaths", "Total Affected", "Total Economic Loss"]
    for col in numerical_columns:
        if col in filtered_2.columns:
            filtered_2[col] = pd.to_numeric(filtered_2[col], errors="coerce").fillna(0)

    filtered_2["Start Year"] = pd.to_numeric(filtered_2["Start Year"], errors="coerce")
    filtered_2["Start Month"] = pd.to_numeric(filtered_2["Start Month"], errors="coerce")
    filtered_2["CPI"] = pd.to_numeric(filtered_2["CPI"], errors="coerce")

    filtered_2.columns = [clean_col(c) for c in filtered_2.columns]
    filtered_2 = filtered_2.dropna(subset=["disno"]).drop_duplicates(subset=["disno"], keep="last")
    return filtered_2

def load_dataframe_to_postgres(cleaned_df, mode="replace"):
    cleaned_df.to_csv(EXPORT_CSV, index=False, encoding="utf-8")

    if mode == "replace":
        with connection.cursor() as cursor:
            cursor.execute(f"DROP TABLE IF EXISTS {TABLE_NAME};")
        ensure_disaster_table_exists()
    else:
        ensure_disaster_table_exists()

    records = [
        ClimateChangeDisaster(
            disno=str(row["disno"]).strip(),
            disaster_group=None if pd.isna(row["disaster_group"]) else str(row["disaster_group"]),
            disaster_subgroup=None if pd.isna(row["disaster_subgroup"]) else str(row["disaster_subgroup"]),
            disaster_type=None if pd.isna(row["disaster_type"]) else str(row["disaster_type"]),
            disaster_subtype=None if pd.isna(row["disaster_subtype"]) else str(row["disaster_subtype"]),
            iso=None if pd.isna(row["iso"]) else str(row["iso"]),
            country=None if pd.isna(row["country"]) else str(row["country"]),
            subregion=None if pd.isna(row["subregion"]) else str(row["subregion"]),
            region=None if pd.isna(row["region"]) else str(row["region"]),
            start_year=None if pd.isna(row["start_year"]) else int(row["start_year"]),
            start_month=None if pd.isna(row["start_month"]) else int(row["start_month"]),
            total_deaths=0.0 if pd.isna(row["total_deaths"]) else float(row["total_deaths"]),
            total_affected=0.0 if pd.isna(row["total_affected"]) else float(row["total_affected"]),
            total_economic_loss=0.0 if pd.isna(row["total_economic_loss"]) else float(row["total_economic_loss"]),
            cpi=None if pd.isna(row["cpi"]) else float(row["cpi"]),
        )
        for _, row in cleaned_df.iterrows()
    ]

    if mode == "replace":
        ClimateChangeDisaster.objects.bulk_create(records, batch_size=1000)
    else:
        update_fields = [
            "disaster_group", "disaster_subgroup", "disaster_type",
            "disaster_subtype", "iso", "country", "subregion", "region",
            "start_year", "start_month", "total_deaths", "total_affected",
            "total_economic_loss", "cpi"
        ]
        ClimateChangeDisaster.objects.bulk_create(
            records,
            batch_size=1000,
            update_conflicts=True,
            unique_fields=["disno"],
            update_fields=update_fields,
        )
    return len(records)

def run_etl_pipeline(excel_path=DEFAULT_EXCEL):
    if not os.path.exists(excel_path):
        raise FileNotFoundError(f"Source file not found: {excel_path}")

    raw_df = pd.read_excel(excel_path, engine="openpyxl")
    cleaned_df = clean_emdat_dataframe(raw_df)
    return load_dataframe_to_postgres(cleaned_df, mode="replace")

def process_uploaded_file(uploaded_file, mode="replace"):
    filename = uploaded_file.name.lower()
    if filename.endswith(".xlsx") or filename.endswith(".xls"):
        raw_df = pd.read_excel(uploaded_file, engine="openpyxl")
    elif filename.endswith(".csv"):
        raw_df = pd.read_csv(uploaded_file)
    else:
        raise ValueError("Unsupported file format. Please upload an .xlsx, .xls, or .csv file.")

    cleaned_df = clean_emdat_dataframe(raw_df)
    return load_dataframe_to_postgres(cleaned_df, mode=mode)


# =============================================================================
# 7. NUMBER HUMANIZATION HELPER (COMMAS + MILLIONS / BILLIONS)
# =============================================================================
def format_human_scale(value):
    val = float(value or 0)
    abs_val = abs(val)
    if abs_val >= 1_000_000_000_000:
        return f"{val / 1_000_000_000_000:,.2f} Trillion"
    elif abs_val >= 1_000_000_000:
        return f"{val / 1_000_000_000:,.2f} Billion"
    elif abs_val >= 1_000_000:
        return f"{val / 1_000_000:,.2f} Million"
    else:
        return f"{val:,.0f}"


# =============================================================================
# 8. DJANGO HTML TEMPLATES (6 CHARTS + REGION & YEAR RANGE FILTERS)
# =============================================================================
BASE_HTML = """
{% load humanize %}
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>EM-DAT Django CRUD & Analytics Dashboard</title>
    <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
    <style>
        :root { --primary: #0f4c3a; --secondary: #15803d; --danger: #dc2626; --accent: #2563eb; --purple: #7c3aed; --bg: #f8fafc; --border: #e2e8f0; }
        body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; background: var(--bg); color: #1e293b; margin: 0; padding: 0; }
        header { background: var(--primary); color: white; padding: 1rem 2rem; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 0.75rem; }
        header h1 { margin: 0; font-size: 1.25rem; }
        .nav-actions a, .nav-actions form { display: inline-block; margin-left: 0.4rem; }
        .container { max-width: 1380px; margin: 1.5rem auto; padding: 0 1rem; }
        .btn { padding: 0.5rem 0.9rem; border: none; border-radius: 5px; cursor: pointer; font-size: 0.875rem; text-decoration: none; display: inline-block; font-weight: 500; }
        .btn-primary { background: var(--accent); color: white; }
        .btn-success { background: var(--secondary); color: white; }
        .btn-purple { background: var(--purple); color: white; }
        .btn-danger { background: var(--danger); color: white; }
        .btn-outline { background: white; color: #334155; border: 1px solid var(--border); }
        .btn-sm { padding: 0.35rem 0.65rem; font-size: 0.8rem; }
        .alert { padding: 0.75rem 1rem; border-radius: 5px; margin-bottom: 1rem; background: #dcfce7; color: #166534; border: 1px solid #86efac; }
        .alert-error { background: #fee2e2; color: #991b1b; border-color: #fca5a5; }
        .card { background: white; border: 1px solid var(--border); border-radius: 8px; padding: 1.25rem; box-shadow: 0 1px 2px rgba(0,0,0,0.04); margin-bottom: 1.25rem; }
        .kpi-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 1rem; margin-bottom: 1.25rem; }
        .kpi-card { background: white; border: 1px solid var(--border); border-radius: 8px; padding: 1rem 1.25rem; border-left: 4px solid var(--primary); }
        .kpi-label { font-size: 0.78rem; text-transform: uppercase; letter-spacing: 0.04em; color: #64748b; font-weight: 600; }
        .kpi-value { font-size: 1.45rem; font-weight: 700; color: #0f172a; margin-top: 0.25rem; font-variant-numeric: tabular-nums; }
        .kpi-sub { font-size: 0.78rem; color: #64748b; margin-top: 0.2rem; font-variant-numeric: tabular-nums; }
        .charts-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(400px, 1fr)); gap: 1.25rem; margin-bottom: 1.25rem; }
        .chart-card { background: white; border: 1px solid var(--border); border-radius: 8px; padding: 1.25rem; box-shadow: 0 1px 2px rgba(0,0,0,0.04); }
        .chart-card h3 { margin: 0 0 0.75rem 0; font-size: 0.95rem; color: #334155; }
        .chart-wrap { position: relative; height: 260px; width: 100%; }
        .filter-bar { display: flex; gap: 0.65rem; flex-wrap: wrap; align-items: center; }
        .filter-bar label { font-size: 0.78rem; font-weight: 600; color: #475569; }
        input, select { padding: 0.45rem 0.6rem; border: 1px solid var(--border); border-radius: 5px; font-size: 0.85rem; }
        .year-input { width: 95px; }
        table { width: 100%; border-collapse: collapse; font-size: 0.85rem; }
        th, td { padding: 0.65rem 0.75rem; text-align: left; border-bottom: 1px solid var(--border); }
        th { background: #f1f5f9; font-weight: 600; color: #475569; }
        tr:hover { background: #f8fafc; }
        .num { text-align: right; font-variant-numeric: tabular-nums; }
        .pagination { display: flex; justify-content: space-between; align-items: center; margin-top: 1rem; font-size: 0.875rem; }
        .form-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(240px, 1fr)); gap: 1rem; }
        .form-group { display: flex; flex-direction: column; }
        .form-group label { font-size: 0.8rem; font-weight: 600; margin-bottom: 0.3rem; color: #475569; }
        .errorlist { color: #dc2626; font-size: 0.78rem; margin: 0.25rem 0 0; padding-left: 1rem; }
        .upload-box { border: 2px dashed #cbd5e1; border-radius: 8px; padding: 1.5rem; background: #f8fafc; margin-bottom: 1rem; }
    </style>
</head>
<body>
<header>
    <h1>EM-DAT Climate Disaster Dashboard</h1>
    <div class="nav-actions">
        <a href="{% url 'index' %}" class="btn btn-outline btn-sm">Dashboard</a>
        <a href="{% url 'create_disaster' %}" class="btn btn-success btn-sm">+ Add Record</a>
        <a href="{% url 'upload_data' %}" class="btn btn-purple btn-sm">Upload Excel / CSV</a>
        <a href="{% url 'export_csv' %}" class="btn btn-outline btn-sm">Export CSV</a>
        <form action="{% url 'run_etl' %}" method="POST" onsubmit="return confirm('Re-import from default local Excel file? This replaces the existing PostgreSQL table.');">
            {% csrf_token %}
            <button type="submit" class="btn btn-primary btn-sm">Run Default ETL</button>
        </form>
        <form action="{% url 'clear_all' %}" method="POST" onsubmit="return confirm('WARNING: Are you sure you want to permanently delete ALL disaster records from the database?');">
            {% csrf_token %}
            <button type="submit" class="btn btn-danger btn-sm">Clear All Data</button>
        </form>
    </div>
</header>
<div class="container">
    {% if messages %}
        {% for message in messages %}
            <div class="alert {% if 'error' in message.tags %}alert-error{% endif %}">{{ message }}</div>
        {% endfor %}
    {% endif %}
    {{ body_html|safe }}
</div>
</body>
</html>
"""

INDEX_HTML = """
{% load humanize %}
<!-- TOP GLOBAL FILTER BAR (SLICES KPIs, ALL 6 CHARTS & TABLE) -->
<div class="card" style="padding: 0.9rem 1.25rem;">
    <form method="GET" action="{% url 'index' %}" class="filter-bar">
        <input type="text" name="search" placeholder="Search DisNo, Country, ISO, Type..." value="{{ search }}" style="min-width: 220px;">
        <select name="subgroup">
            <option value="">All Subgroups</option>
            {% for sg in subgroups %}
                <option value="{{ sg }}" {% if subgroup == sg %}selected{% endif %}>{{ sg }}</option>
            {% endfor %}
        </select>
        <select name="region">
            <option value="">All Regions</option>
            {% for reg in regions %}
                <option value="{{ reg }}" {% if region == reg %}selected{% endif %}>{{ reg }}</option>
            {% endfor %}
        </select>
        <label for="year_from">From:</label>
        <input type="number" id="year_from" name="year_from" class="year-input" placeholder="{{ min_year_hint|default:'1900' }}" value="{{ year_from }}">
        <label for="year_to">To:</label>
        <input type="number" id="year_to" name="year_to" class="year-input" placeholder="{{ max_year_hint|default:'2026' }}" value="{{ year_to }}">
        <button type="submit" class="btn btn-primary">Apply Filters</button>
        {% if search or subgroup or region or year_from or year_to %}
            <a href="{% url 'index' %}" class="btn btn-outline">Reset</a>
        {% endif %}
        <span style="margin-left: auto; color: #64748b; font-size: 0.85rem;">Showing <strong>{{ kpi.total_events_fmt }}</strong> records</span>
    </form>
</div>

<!-- KPI SUMMARY CARDS -->
<div class="kpi-grid">
    <div class="kpi-card">
        <div class="kpi-label">Filtered Events</div>
        <div class="kpi-value">{{ kpi.total_events_human }}</div>
        <div class="kpi-sub">Exact: {{ kpi.total_events_fmt }}</div>
    </div>
    <div class="kpi-card" style="border-left-color: #dc2626;">
        <div class="kpi-label">Total Deaths</div>
        <div class="kpi-value">{{ kpi.total_deaths_human }}</div>
        <div class="kpi-sub">Exact: {{ kpi.total_deaths_fmt }}</div>
    </div>
    <div class="kpi-card" style="border-left-color: #d97706;">
        <div class="kpi-label">Total Affected</div>
        <div class="kpi-value">{{ kpi.total_affected_human }}</div>
        <div class="kpi-sub">Exact: {{ kpi.total_affected_fmt }}</div>
    </div>
    <div class="kpi-card" style="border-left-color: #2563eb;">
        <div class="kpi-label">Economic Loss ('000 US$)</div>
        <div class="kpi-value">{{ kpi.total_loss_human }}</div>
        <div class="kpi-sub">Exact: {{ kpi.total_loss_fmt }}</div>
    </div>
</div>

<!-- INTERACTIVE CHART VISUALIZATIONS (6 CHARTS) -->
<div class="charts-grid">
    <div class="chart-card">
        <h3>1. Events by Disaster Subgroup</h3>
        <div class="chart-wrap"><canvas id="subgroupChart"></canvas></div>
    </div>
    <div class="chart-card">
        <h3>2. Monthly Disaster Trend (Events &amp; Deaths)</h3>
        <div class="chart-wrap"><canvas id="monthlyTrendChart"></canvas></div>
    </div>
    <div class="chart-card">
        <h3>3. Economic Loss by Region ('000 US$)</h3>
        <div class="chart-wrap"><canvas id="regionLossChart"></canvas></div>
    </div>
    <div class="chart-card">
        <h3>4. Top 10 Disaster Types by Frequency</h3>
        <div class="chart-wrap"><canvas id="topTypesChart"></canvas></div>
    </div>
    <div class="chart-card">
        <h3>5. Top 10 Countries by Total Deaths</h3>
        <div class="chart-wrap"><canvas id="topCountriesDeathsChart"></canvas></div>
    </div>
    <div class="chart-card">
        <h3>6. Monthly Seasonality (Affected &amp; Events)</h3>
        <div class="chart-wrap"><canvas id="monthlySeasonalityChart"></canvas></div>
    </div>
</div>

<!-- CRUD DATA TABLE -->
<div class="card">
    <div style="overflow-x: auto;">
        <table>
            <thead>
                <tr>
                    <th>DisNo</th>
                    <th>Subgroup</th>
                    <th>Disaster Type</th>
                    <th>Country (ISO)</th>
                    <th>Region</th>
                    <th>Year / Month</th>
                    <th class="num">Deaths</th>
                    <th class="num">Affected</th>
                    <th class="num">Economic Loss ('000 US$)</th>
                    <th>Actions</th>
                </tr>
            </thead>
            <tbody>
                {% for r in page_obj %}
                <tr>
                    <td><strong>{{ r.disno }}</strong></td>
                    <td>{{ r.disaster_subgroup|default:"-" }}</td>
                    <td>{{ r.disaster_type|default:"-" }}</td>
                    <td>{{ r.country|default:"-" }} ({{ r.iso|default:"-" }})</td>
                    <td>{{ r.region|default:"-" }}</td>
                    <td>{{ r.start_year|default:"-" }} / {{ r.start_month|default:"-" }}</td>
                    <td class="num">{{ r.total_deaths|floatformat:0|intcomma }}</td>
                    <td class="num">{{ r.total_affected|floatformat:0|intcomma }}</td>
                    <td class="num">{{ r.total_economic_loss|floatformat:2|intcomma }}</td>
                    <td style="white-space: nowrap;">
                        <a href="{% url 'edit_disaster' r.disno %}" class="btn btn-outline btn-sm">Edit</a>
                        <form action="{% url 'delete_disaster' r.disno %}" method="POST" style="display:inline;" onsubmit="return confirm('Delete {{ r.disno }}?');">
                            {% csrf_token %}
                            <button type="submit" class="btn btn-danger btn-sm">Delete</button>
                        </form>
                    </td>
                </tr>
                {% empty %}
                <tr><td colspan="10" style="text-align:center; padding: 2rem; color: #64748b;">No records found matching the active filters.</td></tr>
                {% endfor %}
            </tbody>
        </table>
    </div>

    <div class="pagination">
        <div>Page {{ page_obj.number|intcomma }} of {{ page_obj.paginator.num_pages|intcomma }}</div>
        <div>
            {% if page_obj.has_previous %}
                <a href="?page={{ page_obj.previous_page_number }}&search={{ search }}&subgroup={{ subgroup }}&region={{ region }}&year_from={{ year_from }}&year_to={{ year_to }}" class="btn btn-outline btn-sm">Previous</a>
            {% endif %}
            {% if page_obj.has_next %}
                <a href="?page={{ page_obj.next_page_number }}&search={{ search }}&subgroup={{ subgroup }}&region={{ region }}&year_from={{ year_from }}&year_to={{ year_to }}" class="btn btn-outline btn-sm">Next</a>
            {% endif %}
        </div>
    </div>
</div>

<script>
const chartData = {{ chart_json|safe }};
const palette = ['#0f4c3a', '#2563eb', '#d97706', '#dc2626', '#7c3aed', '#0891b2', '#16a34a', '#ea580c', '#4f46e5', '#db2777'];

const formatHumanScale = (val) => {
    const num = Number(val);
    const absVal = Math.abs(num);
    if (absVal >= 1e12) return (num / 1e12).toLocaleString('en-US', { maximumFractionDigits: 2 }) + ' Trillion';
    if (absVal >= 1e9) return (num / 1e9).toLocaleString('en-US', { maximumFractionDigits: 2 }) + ' Billion';
    if (absVal >= 1e6) return (num / 1e6).toLocaleString('en-US', { maximumFractionDigits: 2 }) + ' Million';
    return num.toLocaleString('en-US');
};

const formatTooltipValue = (val) => {
    const num = Number(val);
    if (Math.abs(num) >= 1e6) {
        return `${formatHumanScale(num)} (${num.toLocaleString('en-US')})`;
    }
    return num.toLocaleString('en-US');
};

// 1. Events by Disaster Subgroup
new Chart(document.getElementById('subgroupChart'), {
    type: 'doughnut',
    data: {
        labels: chartData.subgroup.labels,
        datasets: [{
            data: chartData.subgroup.counts,
            backgroundColor: ['#0f4c3a', '#2563eb', '#d97706', '#0891b2'],
            borderWidth: 1
        }]
    },
    options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
            legend: { position: 'right' },
            tooltip: {
                callbacks: {
                    label: (ctx) => `${ctx.label}: ${formatTooltipValue(ctx.parsed)}`
                }
            }
        }
    }
});

// 2. Monthly Disaster Trend (Events & Deaths grouped by Month Jan - Dec)
new Chart(document.getElementById('monthlyTrendChart'), {
    type: 'line',
    data: {
        labels: chartData.monthly.labels,
        datasets: [
            {
                label: 'Event Count',
                data: chartData.monthly.counts,
                borderColor: '#2563eb',
                backgroundColor: 'rgba(37, 99, 235, 0.12)',
                pointBackgroundColor: '#1d4ed8',
                pointRadius: 4,
                tension: 0.25,
                fill: true,
                yAxisID: 'y'
            },
            {
                label: 'Total Deaths',
                data: chartData.monthly.deaths,
                borderColor: '#dc2626',
                backgroundColor: 'rgba(220, 38, 38, 0.08)',
                pointBackgroundColor: '#b91c1c',
                pointRadius: 4,
                tension: 0.25,
                yAxisID: 'y1'
            }
        ]
    },
    options: {
        responsive: true,
        maintainAspectRatio: false,
        interaction: { mode: 'index', intersect: false },
        plugins: {
            tooltip: {
                callbacks: {
                    label: (ctx) => `${ctx.dataset.label}: ${formatTooltipValue(ctx.parsed.y)}`
                }
            }
        },
        scales: {
            y: {
                type: 'linear',
                position: 'left',
                beginAtZero: true,
                title: { display: true, text: 'Events' },
                ticks: { callback: (v) => formatHumanScale(v) }
            },
            y1: {
                type: 'linear',
                position: 'right',
                beginAtZero: true,
                grid: { drawOnChartArea: false },
                title: { display: true, text: 'Deaths' },
                ticks: { callback: (v) => formatHumanScale(v) }
            }
        }
    }
});

// 3. Economic Loss by Region (Distinct Color for Each Bar)
const regionBarColors = [
    '#2563eb', '#0d9488', '#d97706', '#7c3aed', '#e11d48', '#16a34a', '#0284c7', '#ea580c'
];
new Chart(document.getElementById('regionLossChart'), {
    type: 'bar',
    data: {
        labels: chartData.region.labels,
        datasets: [{
            label: "Economic Loss ('000 US$)",
            data: chartData.region.losses,
            backgroundColor: chartData.region.labels.map((_, i) => regionBarColors[i % regionBarColors.length]),
            borderRadius: 4
        }]
    },
    options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
            legend: { display: false },
            tooltip: {
                callbacks: {
                    label: (ctx) => `Economic Loss: ${formatTooltipValue(ctx.parsed.y)}`
                }
            }
        },
        scales: {
            y: {
                beginAtZero: true,
                ticks: { callback: (v) => formatHumanScale(v) }
            }
        }
    }
});

// 4. Top 10 Disaster Types by Frequency
new Chart(document.getElementById('topTypesChart'), {
    type: 'bar',
    data: {
        labels: chartData.types.labels,
        datasets: [{
            label: 'Events',
            data: chartData.types.counts,
            backgroundColor: palette,
            borderRadius: 4
        }]
    },
    options: {
        indexAxis: 'y',
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
            legend: { display: false },
            tooltip: {
                callbacks: {
                    label: (ctx) => `Events: ${formatTooltipValue(ctx.parsed.x)}`
                }
            }
        },
        scales: {
            x: {
                beginAtZero: true,
                ticks: { callback: (v) => formatHumanScale(v) }
            }
        }
    }
});

// 5. Top 10 Countries by Total Deaths (Purple/Magenta Palette)
const countryPalette = [
    '#581c87', '#6b21a8', '#7e22ce', '#9333ea', '#a855f7',
    '#c026d3', '#d946ef', '#db2777', '#e11d48', '#f43f5e'
];
new Chart(document.getElementById('topCountriesDeathsChart'), {
    type: 'bar',
    data: {
        labels: chartData.countries.labels,
        datasets: [{
            label: 'Total Deaths',
            data: chartData.countries.deaths,
            backgroundColor: countryPalette,
            borderRadius: 4
        }]
    },
    options: {
        indexAxis: 'y',
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
            legend: { display: false },
            tooltip: {
                callbacks: {
                    label: (ctx) => `Total Deaths: ${formatTooltipValue(ctx.parsed.x)}`
                }
            }
        },
        scales: {
            x: {
                beginAtZero: true,
                ticks: { callback: (v) => formatHumanScale(v) }
            }
        }
    }
});

// 6. Monthly Seasonality (Line Chart Rendered Before / On Top of 12 Distinct Bar Colors)
const monthlyBarColors = [
    '#0ea5e9', '#14b8a6', '#10b981', '#84cc16',
    '#eab308', '#f59e0b', '#f97316', '#ef4444',
    '#ec4899', '#8b5cf6', '#6366f1', '#3b82f6'
];
new Chart(document.getElementById('monthlySeasonalityChart'), {
    type: 'bar',
    data: {
        labels: chartData.monthly.labels,
        datasets: [
            {
                type: 'line',
                label: 'Total Affected',
                data: chartData.monthly.affected,
                borderColor: '#1e293b',
                backgroundColor: 'rgba(30, 41, 59, 0.10)',
                pointBackgroundColor: '#0f172a',
                pointBorderColor: '#ffffff',
                pointRadius: 4,
                borderWidth: 2.5,
                tension: 0.3,
                fill: false,
                order: 0,
                yAxisID: 'y1'
            },
            {
                type: 'bar',
                label: 'Events',
                data: chartData.monthly.counts,
                backgroundColor: monthlyBarColors,
                borderRadius: 4,
                order: 1,
                yAxisID: 'y'
            }
        ]
    },
    options: {
        responsive: true,
        maintainAspectRatio: false,
        interaction: { mode: 'index', intersect: false },
        plugins: {
            tooltip: {
                callbacks: {
                    label: (ctx) => `${ctx.dataset.label}: ${formatTooltipValue(ctx.parsed.y)}`
                }
            }
        },
        scales: {
            y: {
                type: 'linear',
                position: 'left',
                beginAtZero: true,
                title: { display: true, text: 'Events' },
                ticks: { callback: (v) => formatHumanScale(v) }
            },
            y1: {
                type: 'linear',
                position: 'right',
                beginAtZero: true,
                grid: { drawOnChartArea: false },
                title: { display: true, text: 'Affected' },
                ticks: { callback: (v) => formatHumanScale(v) }
            }
        }
    }
});
</script>
"""

FORM_HTML = """
<div class="card">
    <h2 style="margin-top:0;">{% if is_edit %}Edit Disaster Record: {{ record.disno }}{% else %}Add New Disaster Record{% endif %}</h2>
    <form method="POST">
        {% csrf_token %}
        <div class="form-grid">
            {% for field in form %}
            <div class="form-group">
                <label for="{{ field.id_for_label }}">{{ field.label }}{% if field.field.required %} *{% endif %}</label>
                {{ field }}
                {{ field.errors }}
            </div>
            {% endfor %}
        </div>
        <div style="margin-top: 1.5rem;">
            <button type="submit" class="btn btn-primary">{% if is_edit %}Update Record{% else %}Create Record{% endif %}</button>
            <a href="{% url 'index' %}" class="btn btn-outline">Cancel</a>
        </div>
    </form>
</div>
"""

UPLOAD_HTML = """
<div class="card" style="max-width: 720px; margin: 0 auto;">
    <h2 style="margin-top:0;">Upload EM-DAT Excel or CSV File</h2>
    <p style="color: #475569; font-size: 0.9rem; line-height: 1.5;">
        Upload either a raw EM-DAT Excel workbook (<code>.xlsx</code> / <code>.xls</code>) or a previously exported CSV file (<code>.csv</code>).
        The cleaning pipeline will automatically normalize country names, categorize Americas regions, group mass movement subtypes, and load the records into PostgreSQL.
    </p>
    <form method="POST" enctype="multipart/form-data">
        {% csrf_token %}
        <div class="upload-box">
            <div class="form-group" style="margin-bottom: 1rem;">
                <label for="{{ form.data_file.id_for_label }}">{{ form.data_file.label }} *</label>
                {{ form.data_file }}
                {{ form.data_file.errors }}
            </div>
            <div class="form-group">
                <label for="{{ form.import_mode.id_for_label }}">{{ form.import_mode.label }}</label>
                {{ form.import_mode }}
                {{ form.import_mode.errors }}
            </div>
        </div>
        <div>
            <button type="submit" class="btn btn-purple">Upload &amp; Import Data</button>
            <a href="{% url 'index' %}" class="btn btn-outline">Cancel</a>
        </div>
    </form>
</div>
"""

def render_django_page(request, inner_template_str, context):
    django_engine = engines["django"]
    body_html = django_engine.from_string(inner_template_str).render(context, request)
    full_html = django_engine.from_string(BASE_HTML).render({"body_html": body_html}, request)
    return HttpResponse(full_html)


# =============================================================================
# 9. DJANGO CRUD, UPLOAD, ANALYTICS AGGREGATION & EXPORT VIEWS
# =============================================================================
def build_dashboard_analytics(queryset):
    agg = queryset.aggregate(
        total_events=Count("disno"),
        total_deaths=Sum("total_deaths"),
        total_affected=Sum("total_affected"),
        total_loss=Sum("total_economic_loss"),
    )
    total_events = int(agg["total_events"] or 0)
    total_deaths = float(agg["total_deaths"] or 0)
    total_affected = float(agg["total_affected"] or 0)
    total_loss = float(agg["total_loss"] or 0)

    kpi = {
        "total_events": total_events,
        "total_deaths": total_deaths,
        "total_affected": total_affected,
        "total_loss": total_loss,
        "total_events_fmt": f"{total_events:,}",
        "total_deaths_fmt": f"{total_deaths:,.0f}",
        "total_affected_fmt": f"{total_affected:,.0f}",
        "total_loss_fmt": f"{total_loss:,.0f}",
        "total_events_human": format_human_scale(total_events),
        "total_deaths_human": format_human_scale(total_deaths),
        "total_affected_human": format_human_scale(total_affected),
        "total_loss_human": format_human_scale(total_loss),
    }

    # Chart 1: Subgroup breakdown
    sg_qs = (
        queryset.exclude(disaster_subgroup__isnull=True)
        .values("disaster_subgroup")
        .annotate(count=Count("disno"))
        .order_by("-count")
    )
    subgroup_data = {
        "labels": [row["disaster_subgroup"] for row in sg_qs],
        "counts": [row["count"] for row in sg_qs],
    }

    # Chart 2 & Chart 6: Grouped by Month (Jan - Dec)
    month_names = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    month_qs = (
        queryset.filter(start_month__gte=1, start_month__lte=12)
        .values("start_month")
        .annotate(
            count=Count("disno"),
            deaths=Sum("total_deaths"),
            affected=Sum("total_affected"),
        )
        .order_by("start_month")
    )
    month_map = {row["start_month"]: row for row in month_qs}
    monthly_data = {
        "labels": month_names,
        "counts": [month_map.get(m, {}).get("count", 0) for m in range(1, 13)],
        "deaths": [float(month_map.get(m, {}).get("deaths") or 0) for m in range(1, 13)],
        "affected": [float(month_map.get(m, {}).get("affected") or 0) for m in range(1, 13)],
    }

    # Chart 3: Region economic loss
    reg_qs = (
        queryset.exclude(region__isnull=True)
        .exclude(region="")
        .values("region")
        .annotate(loss=Sum("total_economic_loss"))
        .order_by("-loss")
    )
    region_data = {
        "labels": [row["region"] for row in reg_qs],
        "losses": [round(float(row["loss"] or 0), 2) for row in reg_qs],
    }

    # Chart 4: Top 10 disaster types
    type_qs = (
        queryset.exclude(disaster_type__isnull=True)
        .exclude(disaster_type="")
        .values("disaster_type")
        .annotate(count=Count("disno"))
        .order_by("-count")[:10]
    )
    types_data = {
        "labels": [row["disaster_type"] for row in type_qs],
        "counts": [row["count"] for row in type_qs],
    }

    # Chart 5: Top 10 countries by total deaths
    country_qs = (
        queryset.exclude(country__isnull=True)
        .exclude(country="")
        .values("country")
        .annotate(deaths=Sum("total_deaths"))
        .order_by("-deaths")[:10]
    )
    countries_data = {
        "labels": [row["country"] for row in country_qs],
        "deaths": [float(row["deaths"] or 0) for row in country_qs],
    }

    chart_payload = {
        "subgroup": subgroup_data,
        "monthly": monthly_data,
        "region": region_data,
        "types": types_data,
        "countries": countries_data,
    }
    return kpi, json.dumps(chart_payload)


def index(request):
    search = request.GET.get("search", "").strip()
    subgroup = request.GET.get("subgroup", "").strip()
    region = request.GET.get("region", "").strip()
    year_from = request.GET.get("year_from", "").strip()
    year_to = request.GET.get("year_to", "").strip()
    page_number = request.GET.get("page", 1)

    base_qs = ClimateChangeDisaster.objects.all()
    queryset = base_qs

    if search:
        queryset = queryset.filter(
            Q(disno__icontains=search) |
            Q(country__icontains=search) |
            Q(disaster_type__icontains=search) |
            Q(iso__icontains=search)
        )
    if subgroup:
        queryset = queryset.filter(disaster_subgroup=subgroup)
    if region:
        queryset = queryset.filter(region=region)
    if year_from.isdigit():
        queryset = queryset.filter(start_year__gte=int(year_from))
    if year_to.isdigit():
        queryset = queryset.filter(start_year__lte=int(year_to))

    try:
        distinct_regions = list(
            base_qs.exclude(region__isnull=True)
            .exclude(region="")
            .values_list("region", flat=True)
            .distinct()
            .order_by("region")
        )
        year_bounds = base_qs.aggregate(
            min_y=models.Min("start_year"),
            max_y=models.Max("start_year")
        )
        min_year_hint = year_bounds["min_y"] or ""
        max_year_hint = year_bounds["max_y"] or ""

        kpi, chart_json = build_dashboard_analytics(queryset)
        paginator = Paginator(queryset, 20)
        page_obj = paginator.get_page(page_number)
    except Exception as e:
        messages.error(request, f"Database error: {e}. Click 'Upload Excel / CSV' or 'Run Default ETL' to populate the table.")
        distinct_regions = []
        min_year_hint = ""
        max_year_hint = ""
        kpi = {
            "total_events": 0,
            "total_deaths": 0,
            "total_affected": 0,
            "total_loss": 0,
            "total_events_fmt": "0",
            "total_deaths_fmt": "0",
            "total_affected_fmt": "0",
            "total_loss_fmt": "0",
            "total_events_human": "0",
            "total_deaths_human": "0",
            "total_affected_human": "0",
            "total_loss_human": "0",
        }
        chart_json = json.dumps({
            "subgroup": {"labels": [], "counts": []},
            "monthly": {"labels": [], "counts": [], "deaths": [], "affected": []},
            "region": {"labels": [], "losses": []},
            "types": {"labels": [], "counts": []},
            "countries": {"labels": [], "deaths": []},
        })
        page_obj = Paginator([], 20).get_page(1)

    return render_django_page(request, INDEX_HTML, {
        "page_obj": page_obj,
        "kpi": kpi,
        "chart_json": chart_json,
        "search": search,
        "subgroup": subgroup,
        "region": region,
        "year_from": year_from,
        "year_to": year_to,
        "min_year_hint": min_year_hint,
        "max_year_hint": max_year_hint,
        "regions": distinct_regions,
        "subgroups": ["Climatological", "Hydrological", "Geophysical", "Meteorological"],
    })

def create_disaster(request):
    if request.method == "POST":
        form = DisasterForm(request.POST, is_edit=False)
        if form.is_valid():
            obj = form.save()
            messages.success(request, f"Record {obj.disno} created successfully.")
            return redirect("index")
    else:
        form = DisasterForm(initial={"disaster_group": "Natural"}, is_edit=False)

    return render_django_page(request, FORM_HTML, {"form": form, "is_edit": False})

def edit_disaster(request, disno):
    record = get_object_or_404(ClimateChangeDisaster, disno=disno)
    if request.method == "POST":
        form = DisasterForm(request.POST, instance=record, is_edit=True)
        if form.is_valid():
            form.save()
            messages.success(request, f"Record {disno} updated successfully.")
            return redirect("index")
    else:
        form = DisasterForm(instance=record, is_edit=True)

    return render_django_page(request, FORM_HTML, {"form": form, "record": record, "is_edit": True})

def upload_data(request):
    if request.method == "POST":
        form = DataUploadForm(request.POST, request.FILES)
        if form.is_valid():
            uploaded_file = form.cleaned_data["data_file"]
            mode = form.cleaned_data["import_mode"]
            try:
                count = process_uploaded_file(uploaded_file, mode=mode)
                action_label = "replaced with" if mode == "replace" else "merged/upserted with"
                messages.success(
                    request,
                    f"Upload complete: PostgreSQL table {action_label} {count:,} cleaned records from '{uploaded_file.name}'."
                )
                return redirect("index")
            except Exception as e:
                messages.error(request, f"File import failed: {e}")
    else:
        form = DataUploadForm()

    return render_django_page(request, UPLOAD_HTML, {"form": form})

@require_POST
def delete_disaster(request, disno):
    record = get_object_or_404(ClimateChangeDisaster, disno=disno)
    record.delete()
    messages.success(request, f"Record {disno} deleted.")
    return redirect("index")

@require_POST
def clear_all(request):
    try:
        deleted_count = clear_all_disaster_data()
        messages.success(request, f"All disaster data cleared ({deleted_count:,} records deleted).")
    except Exception as e:
        messages.error(request, f"Failed to clear data: {e}")
    return redirect("index")

@require_POST
def run_etl(request):
    try:
        count = run_etl_pipeline()
        messages.success(request, f"Default ETL completed: {count:,} records imported into PostgreSQL and saved to {EXPORT_CSV}.")
    except Exception as e:
        messages.error(request, f"ETL failed: {e}")
    return redirect("index")

def export_csv(request):
    try:
        qs = ClimateChangeDisaster.objects.all().values()
        df = pd.DataFrame(list(qs))
        response = HttpResponse(content_type="text/csv; charset=utf-8")
        response["Content-Disposition"] = f'attachment; filename="{EXPORT_CSV}"'
        df.to_csv(path_or_buf=response, index=False, encoding="utf-8")
        return response
    except Exception as e:
        messages.error(request, f"CSV export failed: {e}")
        return redirect("index")


# =============================================================================
# 10. URL ROUTING & CLI ENTRYPOINT
# =============================================================================
urlpatterns = [
    path("admin/", admin.site.urls),
    path("", index, name="index"),
    path("add/", create_disaster, name="create_disaster"),
    path("upload/", upload_data, name="upload_data"),
    path("edit/<path:disno>/", edit_disaster, name="edit_disaster"),
    path("delete/<path:disno>/", delete_disaster, name="delete_disaster"),
    path("clear-all/", clear_all, name="clear_all"),
    path("etl/", run_etl, name="run_etl"),
    path("export/", export_csv, name="export_csv"),
]

if __name__ == "__main__":
    if "--etl-only" in sys.argv:
        count = run_etl_pipeline()
        print(f"ETL complete. {count:,} rows loaded into '{TABLE_NAME}' and exported to '{EXPORT_CSV}'.")
    elif "--clear-only" in sys.argv:
        deleted = clear_all_disaster_data()
        print(f"Cleared {deleted:,} rows from '{TABLE_NAME}'.")
    else:
        if len(sys.argv) == 1:
            sys.argv.extend(["runserver", "127.0.0.1:8000"])
        if "runserver" in sys.argv:
            ensure_system_tables_and_admin()
        execute_from_command_line(sys.argv)import os
import sys
import json
import pandas as pd
import django
from django.conf import settings
from django.core.management import call_command, execute_from_command_line

# =============================================================================
# DATABASE & FILE CONFIGURATION
# =============================================================================
DB_USER = os.environ.get("DB_USER", "superman")
DB_PASSWORD = os.environ.get("DB_PASSWORD", "12345678")
DB_HOST = os.environ.get("DB_HOST", "localhost")
DB_PORT = os.environ.get("DB_PORT", "5432")
DB_NAME = os.environ.get("DB_NAME", "superdb")
TABLE_NAME = "climate_change_disaster"
DEFAULT_EXCEL = "emdat_20261224(raw).xlsx"
EXPORT_CSV = "Climate_Change_Disaster.csv"

# =============================================================================
# 1. DJANGO SETTINGS CONFIGURATION
# =============================================================================
if not settings.configured:
    settings.configure(
        DEBUG=True,
        SECRET_KEY=os.environ.get("DJANGO_SECRET_KEY", "emdat_django_super_secret_key"),
        ALLOWED_HOSTS=["*"],
        ROOT_URLCONF=__name__,
        INSTALLED_APPS=[
            "django.contrib.admin",
            "django.contrib.auth",
            "django.contrib.contenttypes",
            "django.contrib.sessions",
            "django.contrib.messages",
            "django.contrib.staticfiles",
            "django.contrib.humanize",
        ],
        MIDDLEWARE=[
            "django.middleware.security.SecurityMiddleware",
            "django.contrib.sessions.middleware.SessionMiddleware",
            "django.middleware.common.CommonMiddleware",
            "django.middleware.csrf.CsrfViewMiddleware",
            "django.contrib.auth.middleware.AuthenticationMiddleware",
            "django.contrib.messages.middleware.MessageMiddleware",
            "django.middleware.clickjacking.XFrameOptionsMiddleware",
        ],
        TEMPLATES=[
            {
                "BACKEND": "django.template.backends.django.DjangoTemplates",
                "DIRS": [],
                "APP_DIRS": True,
                "OPTIONS": {
                    "context_processors": [
                        "django.template.context_processors.debug",
                        "django.template.context_processors.request",
                        "django.contrib.auth.context_processors.auth",
                        "django.contrib.messages.context_processors.messages",
                    ],
                },
            },
        ],
        DATABASES={
            "default": {
                "ENGINE": "django.db.backends.postgresql",
                "NAME": DB_NAME,
                "USER": DB_USER,
                "PASSWORD": DB_PASSWORD,
                "HOST": DB_HOST,
                "PORT": DB_PORT,
            }
        },
        STATIC_URL="/static/",
        DEFAULT_AUTO_FIELD="django.db.models.BigAutoField",
        USE_TZ=True,
        USE_THOUSAND_SEPARATOR=True,
        DATA_UPLOAD_MAX_MEMORY_SIZE=52428800,
        FILE_UPLOAD_MAX_MEMORY_SIZE=52428800,
    )

django.setup()

from django.db import models, connection
from django.db.models import Q, Count, Sum
from django.core.paginator import Paginator
from django.http import HttpResponse
from django.shortcuts import render, redirect, get_object_or_404
from django.template import engines
from django.urls import path
from django.contrib import admin, messages
from django.contrib.auth import get_user_model
from django.views.decorators.http import require_POST
from django import forms

# =============================================================================
# 2. DJANGO ORM MODEL MAPPED TO climate_change_disaster
# =============================================================================
class ClimateChangeDisaster(models.Model):
    disno = models.CharField(max_length=100, primary_key=True, db_column="disno", verbose_name="DisNo")
    disaster_group = models.CharField(max_length=100, null=True, blank=True, db_column="disaster_group")
    disaster_subgroup = models.CharField(max_length=100, null=True, blank=True, db_column="disaster_subgroup")
    disaster_type = models.CharField(max_length=100, null=True, blank=True, db_column="disaster_type")
    disaster_subtype = models.CharField(max_length=100, null=True, blank=True, db_column="disaster_subtype")
    iso = models.CharField(max_length=10, null=True, blank=True, db_column="iso", verbose_name="ISO")
    country = models.CharField(max_length=150, null=True, blank=True, db_column="country")
    subregion = models.CharField(max_length=150, null=True, blank=True, db_column="subregion")
    region = models.CharField(max_length=150, null=True, blank=True, db_column="region")
    start_year = models.IntegerField(null=True, blank=True, db_column="start_year")
    start_month = models.IntegerField(null=True, blank=True, db_column="start_month")
    total_deaths = models.FloatField(default=0, null=True, blank=True, db_column="total_deaths")
    total_affected = models.FloatField(default=0, null=True, blank=True, db_column="total_affected")
    total_economic_loss = models.FloatField(default=0, null=True, blank=True, db_column="total_economic_loss")
    cpi = models.FloatField(null=True, blank=True, db_column="cpi", verbose_name="CPI")

    class Meta:
        app_label = "emdat_app"
        db_table = TABLE_NAME
        managed = False
        ordering = ["-start_year", "disno"]
        verbose_name = "Climate Change Disaster"
        verbose_name_plural = "Climate Change Disasters"

    def __str__(self):
        return f"{self.disno} - {self.country} ({self.disaster_type})"


# =============================================================================
# 3. DJANGO ADMIN REGISTRATION & CUSTOM ACTIONS
# =============================================================================
@admin.action(description="Export selected disaster records to CSV")
def export_selected_to_csv(modeladmin, request, queryset):
    df = pd.DataFrame(list(queryset.values()))
    response = HttpResponse(content_type="text/csv; charset=utf-8")
    response["Content-Disposition"] = f'attachment; filename="selected_{EXPORT_CSV}"'
    df.to_csv(path_or_buf=response, index=False, encoding="utf-8")
    return response


class ClimateChangeDisasterAdmin(admin.ModelAdmin):
    list_display = (
        "disno",
        "disaster_subgroup",
        "disaster_type",
        "country",
        "iso",
        "region",
        "start_year",
        "start_month",
        "total_deaths",
        "total_affected",
        "total_economic_loss",
    )
    list_filter = (
        "disaster_subgroup",
        "disaster_type",
        "region",
        "start_year",
    )
    search_fields = (
        "disno",
        "country",
        "iso",
        "disaster_type",
        "disaster_subtype",
        "subregion",
    )
    ordering = ("-start_year", "disno")
    list_per_page = 25
    actions = [export_selected_to_csv]

    fieldsets = (
        ("Identification & Classification", {
            "fields": (
                "disno",
                "disaster_group",
                "disaster_subgroup",
                "disaster_type",
                "disaster_subtype",
            )
        }),
        ("Location", {
            "fields": (
                "country",
                "iso",
                "subregion",
                "region",
            )
        }),
        ("Timeline", {
            "fields": (
                "start_year",
                "start_month",
            )
        }),
        ("Impact & Economic Metrics", {
            "fields": (
                "total_deaths",
                "total_affected",
                "total_economic_loss",
                "cpi",
            )
        }),
    )

    def get_readonly_fields(self, request, obj=None):
        if obj:
            return ("disno",)
        return ()


admin.site.site_header = "EM-DAT Climate Disaster Administration"
admin.site.site_title = "EM-DAT Admin Portal"
admin.site.index_title = "Disaster Dataset Management"
admin.site.register(ClimateChangeDisaster, ClimateChangeDisasterAdmin)


# =============================================================================
# 4. AUTO-MIGRATION & DEFAULT SUPERUSER BOOTSTRAP
# =============================================================================
def ensure_system_tables_and_admin():
    try:
        call_command("migrate", interactive=False, verbosity=0)
        User = get_user_model()
        admin_user = os.environ.get("DJANGO_ADMIN_USER", "admin")
        admin_pass = os.environ.get("DJANGO_ADMIN_PASSWORD", "admin1234")
        admin_email = os.environ.get("DJANGO_ADMIN_EMAIL", "admin@example.com")
        if not User.objects.filter(is_superuser=True).exists():
            User.objects.create_superuser(
                username=admin_user,
                email=admin_email,
                password=admin_pass,
            )
            print(f"[Startup] Created default superuser -> username: '{admin_user}' | password: '{admin_pass}'")
    except Exception as exc:
        print(f"[Startup Warning] Could not auto-run migrations: {exc}")


# =============================================================================
# 5. DJANGO MODELFORM & FILE UPLOAD FORM
# =============================================================================
SUBGROUP_CHOICES = [
    ("Climatological", "Climatological"),
    ("Hydrological", "Hydrological"),
    ("Geophysical", "Geophysical"),
    ("Meteorological", "Meteorological"),
]

class DisasterForm(forms.ModelForm):
    disaster_subgroup = forms.ChoiceField(choices=SUBGROUP_CHOICES)

    class Meta:
        model = ClimateChangeDisaster
        fields = [
            "disno", "disaster_group", "disaster_subgroup", "disaster_type",
            "disaster_subtype", "iso", "country", "subregion", "region",
            "start_year", "start_month", "total_deaths", "total_affected",
            "total_economic_loss", "cpi",
        ]

    def __init__(self, *args, is_edit=False, **kwargs):
        super().__init__(*args, **kwargs)
        if is_edit:
            self.fields["disno"].disabled = True


class DataUploadForm(forms.Form):
    IMPORT_MODES = [
        ("replace", "Replace All Data (Drop & Reload Table)"),
        ("upsert", "Merge / Upsert Records (Update Existing & Add New)"),
    ]
    data_file = forms.FileField(
        label="Select EM-DAT Excel (.xlsx / .xls) or CSV (.csv) File",
        widget=forms.ClearableFileInput(attrs={"accept": ".xlsx,.xls,.csv"})
    )
    import_mode = forms.ChoiceField(
        choices=IMPORT_MODES,
        initial="replace",
        label="Import Mode"
    )


# =============================================================================
# 6. ETL & DATA CLEANING PIPELINE (SUPPORTS FILE PATH OR UPLOADED FILE)
# =============================================================================
def clean_col(c):
    return (
        str(c).strip()
         .replace(" ", "_")
         .replace(",", "")
         .replace("(", "")
         .replace(")", "")
         .replace("'", "")
         .replace("%", "pct")
         .replace(".", "")
         .lower()
    )

def map_americas(region, iso):
    north_america_isos = ["USA", "CAN", "MEX"]
    central_america_isos = ["BLZ", "CRI", "SLV", "GTM", "HND", "NIC", "PAN"]
    caribbean_isos = [
        "AIA", "ATG", "ABW", "BHS", "BRB", "VGB", "CYM", "CUB", "DMA", "DOM",
        "GRD", "GLP", "HTI", "JAM", "MTQ", "MSR", "ANT", "PRI", "KNA", "LCA",
        "VCT", "TTO", "TCA", "VIR", "BMU", "BLM", "MAF", "SXM"
    ]
    south_america_isos = [
        "ARG", "BOL", "BRA", "CHL", "COL", "ECU", "FLK", "GUF", "GUY", "PRY",
        "PER", "SUR", "URY", "VEN"
    ]
    if region == "Americas":
        if iso in north_america_isos or iso in central_america_isos or iso in caribbean_isos:
            return "North America"
        elif iso in south_america_isos:
            return "South America"
    return region

def ensure_disaster_table_exists():
    with connection.cursor() as cursor:
        cursor.execute(f"""
            CREATE TABLE IF NOT EXISTS {TABLE_NAME} (
                disno VARCHAR(100) PRIMARY KEY,
                disaster_group VARCHAR(100),
                disaster_subgroup VARCHAR(100),
                disaster_type VARCHAR(100),
                disaster_subtype VARCHAR(100),
                iso VARCHAR(10),
                country VARCHAR(150),
                subregion VARCHAR(150),
                region VARCHAR(150),
                start_year INTEGER,
                start_month INTEGER,
                total_deaths DOUBLE PRECISION DEFAULT 0,
                total_affected DOUBLE PRECISION DEFAULT 0,
                total_economic_loss DOUBLE PRECISION DEFAULT 0,
                cpi DOUBLE PRECISION
            );
        """)

def clear_all_disaster_data():
    ensure_disaster_table_exists()
    deleted_count, _ = ClimateChangeDisaster.objects.all().delete()
    return deleted_count

def clean_emdat_dataframe(raw_df):
    df = raw_df.copy()

    raw_to_standard = {
        "disno": "DisNo.",
        "disaster_group": "Disaster Group",
        "disaster_subgroup": "Disaster Subgroup",
        "disaster_type": "Disaster Type",
        "disaster_subtype": "Disaster Subtype",
        "iso": "ISO",
        "country": "Country",
        "subregion": "Subregion",
        "region": "Region",
        "start_year": "Start Year",
        "start_month": "Start Month",
        "total_deaths": "Total Deaths",
        "total_affected": "Total Affected",
        "total_economic_loss": "Total Damage, Adjusted ('000 US$)",
        "total_damage_adjusted_000_us": "Total Damage, Adjusted ('000 US$)",
        "cpi": "CPI",
    }
    rename_map = {}
    for col in df.columns:
        sanitized = clean_col(col)
        if col not in raw_to_standard.values() and sanitized in raw_to_standard:
            rename_map[col] = raw_to_standard[sanitized]
    if rename_map:
        df = df.rename(columns=rename_map)

    required_cols = [
        "DisNo.", "Disaster Group", "Disaster Subgroup", "Disaster Type",
        "Disaster Subtype", "ISO", "Country", "Subregion", "Region",
        "Start Year", "Start Month", "Total Deaths", "Total Affected",
        "Total Damage, Adjusted ('000 US$)", "CPI"
    ]
    missing_cols = [c for c in required_cols if c not in df.columns]
    if missing_cols:
        raise ValueError(f"Uploaded file is missing required columns: {', '.join(missing_cols)}")

    country_mapping = {
        "T??rkyie": "Türkiye",
        "T_rkiye": "Türkiye",
        "Türkiye": "Turkiye",
    }
    df["Country"] = df["Country"].replace(country_mapping)

    filtered_2 = df[required_cols].copy()

    filtered_2 = filtered_2[
        filtered_2["Disaster Subgroup"].isin(
            ["Climatological", "Hydrological", "Geophysical", "Meteorological"]
        )
    ].copy()

    filtered_2 = filtered_2.rename(
        columns={"Total Damage, Adjusted ('000 US$)": "Total Economic Loss"}
    )

    filtered_2["Disaster Type"] = filtered_2["Disaster Type"].replace({
        "Mass movement (wet)": "Mass movement",
        "Mass movement (dry)": "Mass movement"
    })

    filtered_2["Region"] = filtered_2.apply(
        lambda row: map_americas(row["Region"], row["ISO"]), axis=1
    )

    numerical_columns = ["Total Deaths", "Total Affected", "Total Economic Loss"]
    for col in numerical_columns:
        if col in filtered_2.columns:
            filtered_2[col] = pd.to_numeric(filtered_2[col], errors="coerce").fillna(0)

    filtered_2["Start Year"] = pd.to_numeric(filtered_2["Start Year"], errors="coerce")
    filtered_2["Start Month"] = pd.to_numeric(filtered_2["Start Month"], errors="coerce")
    filtered_2["CPI"] = pd.to_numeric(filtered_2["CPI"], errors="coerce")

    filtered_2.columns = [clean_col(c) for c in filtered_2.columns]
    filtered_2 = filtered_2.dropna(subset=["disno"]).drop_duplicates(subset=["disno"], keep="last")
    return filtered_2

def load_dataframe_to_postgres(cleaned_df, mode="replace"):
    cleaned_df.to_csv(EXPORT_CSV, index=False, encoding="utf-8")

    if mode == "replace":
        with connection.cursor() as cursor:
            cursor.execute(f"DROP TABLE IF EXISTS {TABLE_NAME};")
        ensure_disaster_table_exists()
    else:
        ensure_disaster_table_exists()

    records = [
        ClimateChangeDisaster(
            disno=str(row["disno"]).strip(),
            disaster_group=None if pd.isna(row["disaster_group"]) else str(row["disaster_group"]),
            disaster_subgroup=None if pd.isna(row["disaster_subgroup"]) else str(row["disaster_subgroup"]),
            disaster_type=None if pd.isna(row["disaster_type"]) else str(row["disaster_type"]),
            disaster_subtype=None if pd.isna(row["disaster_subtype"]) else str(row["disaster_subtype"]),
            iso=None if pd.isna(row["iso"]) else str(row["iso"]),
            country=None if pd.isna(row["country"]) else str(row["country"]),
            subregion=None if pd.isna(row["subregion"]) else str(row["subregion"]),
            region=None if pd.isna(row["region"]) else str(row["region"]),
            start_year=None if pd.isna(row["start_year"]) else int(row["start_year"]),
            start_month=None if pd.isna(row["start_month"]) else int(row["start_month"]),
            total_deaths=0.0 if pd.isna(row["total_deaths"]) else float(row["total_deaths"]),
            total_affected=0.0 if pd.isna(row["total_affected"]) else float(row["total_affected"]),
            total_economic_loss=0.0 if pd.isna(row["total_economic_loss"]) else float(row["total_economic_loss"]),
            cpi=None if pd.isna(row["cpi"]) else float(row["cpi"]),
        )
        for _, row in cleaned_df.iterrows()
    ]

    if mode == "replace":
        ClimateChangeDisaster.objects.bulk_create(records, batch_size=1000)
    else:
        update_fields = [
            "disaster_group", "disaster_subgroup", "disaster_type",
            "disaster_subtype", "iso", "country", "subregion", "region",
            "start_year", "start_month", "total_deaths", "total_affected",
            "total_economic_loss", "cpi"
        ]
        ClimateChangeDisaster.objects.bulk_create(
            records,
            batch_size=1000,
            update_conflicts=True,
            unique_fields=["disno"],
            update_fields=update_fields,
        )
    return len(records)

def run_etl_pipeline(excel_path=DEFAULT_EXCEL):
    if not os.path.exists(excel_path):
        raise FileNotFoundError(f"Source file not found: {excel_path}")

    raw_df = pd.read_excel(excel_path, engine="openpyxl")
    cleaned_df = clean_emdat_dataframe(raw_df)
    return load_dataframe_to_postgres(cleaned_df, mode="replace")

def process_uploaded_file(uploaded_file, mode="replace"):
    filename = uploaded_file.name.lower()
    if filename.endswith(".xlsx") or filename.endswith(".xls"):
        raw_df = pd.read_excel(uploaded_file, engine="openpyxl")
    elif filename.endswith(".csv"):
        raw_df = pd.read_csv(uploaded_file)
    else:
        raise ValueError("Unsupported file format. Please upload an .xlsx, .xls, or .csv file.")

    cleaned_df = clean_emdat_dataframe(raw_df)
    return load_dataframe_to_postgres(cleaned_df, mode=mode)


# =============================================================================
# 7. NUMBER HUMANIZATION HELPER (COMMAS + MILLIONS / BILLIONS)
# =============================================================================
def format_human_scale(value):
    val = float(value or 0)
    abs_val = abs(val)
    if abs_val >= 1_000_000_000_000:
        return f"{val / 1_000_000_000_000:,.2f} Trillion"
    elif abs_val >= 1_000_000_000:
        return f"{val / 1_000_000_000:,.2f} Billion"
    elif abs_val >= 1_000_000:
        return f"{val / 1_000_000:,.2f} Million"
    else:
        return f"{val:,.0f}"


# =============================================================================
# 8. DJANGO HTML TEMPLATES (6 CHARTS + REGION & YEAR RANGE FILTERS)
# =============================================================================
BASE_HTML = """
{% load humanize %}
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>EM-DAT Django CRUD & Analytics Dashboard</title>
    <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
    <style>
        :root { --primary: #0f4c3a; --secondary: #15803d; --danger: #dc2626; --accent: #2563eb; --purple: #7c3aed; --bg: #f8fafc; --border: #e2e8f0; }
        body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; background: var(--bg); color: #1e293b; margin: 0; padding: 0; }
        header { background: var(--primary); color: white; padding: 1rem 2rem; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 0.75rem; }
        header h1 { margin: 0; font-size: 1.25rem; }
        .nav-actions a, .nav-actions form { display: inline-block; margin-left: 0.4rem; }
        .container { max-width: 1380px; margin: 1.5rem auto; padding: 0 1rem; }
        .btn { padding: 0.5rem 0.9rem; border: none; border-radius: 5px; cursor: pointer; font-size: 0.875rem; text-decoration: none; display: inline-block; font-weight: 500; }
        .btn-primary { background: var(--accent); color: white; }
        .btn-success { background: var(--secondary); color: white; }
        .btn-purple { background: var(--purple); color: white; }
        .btn-danger { background: var(--danger); color: white; }
        .btn-outline { background: white; color: #334155; border: 1px solid var(--border); }
        .btn-sm { padding: 0.35rem 0.65rem; font-size: 0.8rem; }
        .alert { padding: 0.75rem 1rem; border-radius: 5px; margin-bottom: 1rem; background: #dcfce7; color: #166534; border: 1px solid #86efac; }
        .alert-error { background: #fee2e2; color: #991b1b; border-color: #fca5a5; }
        .card { background: white; border: 1px solid var(--border); border-radius: 8px; padding: 1.25rem; box-shadow: 0 1px 2px rgba(0,0,0,0.04); margin-bottom: 1.25rem; }
        .kpi-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 1rem; margin-bottom: 1.25rem; }
        .kpi-card { background: white; border: 1px solid var(--border); border-radius: 8px; padding: 1rem 1.25rem; border-left: 4px solid var(--primary); }
        .kpi-label { font-size: 0.78rem; text-transform: uppercase; letter-spacing: 0.04em; color: #64748b; font-weight: 600; }
        .kpi-value { font-size: 1.45rem; font-weight: 700; color: #0f172a; margin-top: 0.25rem; font-variant-numeric: tabular-nums; }
        .kpi-sub { font-size: 0.78rem; color: #64748b; margin-top: 0.2rem; font-variant-numeric: tabular-nums; }
        .charts-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(400px, 1fr)); gap: 1.25rem; margin-bottom: 1.25rem; }
        .chart-card { background: white; border: 1px solid var(--border); border-radius: 8px; padding: 1.25rem; box-shadow: 0 1px 2px rgba(0,0,0,0.04); }
        .chart-card h3 { margin: 0 0 0.75rem 0; font-size: 0.95rem; color: #334155; }
        .chart-wrap { position: relative; height: 260px; width: 100%; }
        .filter-bar { display: flex; gap: 0.65rem; flex-wrap: wrap; align-items: center; }
        .filter-bar label { font-size: 0.78rem; font-weight: 600; color: #475569; }
        input, select { padding: 0.45rem 0.6rem; border: 1px solid var(--border); border-radius: 5px; font-size: 0.85rem; }
        .year-input { width: 95px; }
        table { width: 100%; border-collapse: collapse; font-size: 0.85rem; }
        th, td { padding: 0.65rem 0.75rem; text-align: left; border-bottom: 1px solid var(--border); }
        th { background: #f1f5f9; font-weight: 600; color: #475569; }
        tr:hover { background: #f8fafc; }
        .num { text-align: right; font-variant-numeric: tabular-nums; }
        .pagination { display: flex; justify-content: space-between; align-items: center; margin-top: 1rem; font-size: 0.875rem; }
        .form-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(240px, 1fr)); gap: 1rem; }
        .form-group { display: flex; flex-direction: column; }
        .form-group label { font-size: 0.8rem; font-weight: 600; margin-bottom: 0.3rem; color: #475569; }
        .errorlist { color: #dc2626; font-size: 0.78rem; margin: 0.25rem 0 0; padding-left: 1rem; }
        .upload-box { border: 2px dashed #cbd5e1; border-radius: 8px; padding: 1.5rem; background: #f8fafc; margin-bottom: 1rem; }
    </style>
</head>
<body>
<header>
    <h1>EM-DAT Climate Disaster Dashboard</h1>
    <div class="nav-actions">
        <a href="{% url 'index' %}" class="btn btn-outline btn-sm">Dashboard</a>
        <a href="{% url 'create_disaster' %}" class="btn btn-success btn-sm">+ Add Record</a>
        <a href="{% url 'upload_data' %}" class="btn btn-purple btn-sm">Upload Excel / CSV</a>
        <a href="{% url 'export_csv' %}" class="btn btn-outline btn-sm">Export CSV</a>
        <form action="{% url 'run_etl' %}" method="POST" onsubmit="return confirm('Re-import from default local Excel file? This replaces the existing PostgreSQL table.');">
            {% csrf_token %}
            <button type="submit" class="btn btn-primary btn-sm">Run Default ETL</button>
        </form>
        <form action="{% url 'clear_all' %}" method="POST" onsubmit="return confirm('WARNING: Are you sure you want to permanently delete ALL disaster records from the database?');">
            {% csrf_token %}
            <button type="submit" class="btn btn-danger btn-sm">Clear All Data</button>
        </form>
    </div>
</header>
<div class="container">
    {% if messages %}
        {% for message in messages %}
            <div class="alert {% if 'error' in message.tags %}alert-error{% endif %}">{{ message }}</div>
        {% endfor %}
    {% endif %}
    {{ body_html|safe }}
</div>
</body>
</html>
"""

INDEX_HTML = """
{% load humanize %}
<!-- TOP GLOBAL FILTER BAR (SLICES KPIs, ALL 6 CHARTS & TABLE) -->
<div class="card" style="padding: 0.9rem 1.25rem;">
    <form method="GET" action="{% url 'index' %}" class="filter-bar">
        <input type="text" name="search" placeholder="Search DisNo, Country, ISO, Type..." value="{{ search }}" style="min-width: 220px;">
        <select name="subgroup">
            <option value="">All Subgroups</option>
            {% for sg in subgroups %}
                <option value="{{ sg }}" {% if subgroup == sg %}selected{% endif %}>{{ sg }}</option>
            {% endfor %}
        </select>
        <select name="region">
            <option value="">All Regions</option>
            {% for reg in regions %}
                <option value="{{ reg }}" {% if region == reg %}selected{% endif %}>{{ reg }}</option>
            {% endfor %}
        </select>
        <label for="year_from">From:</label>
        <input type="number" id="year_from" name="year_from" class="year-input" placeholder="{{ min_year_hint|default:'1900' }}" value="{{ year_from }}">
        <label for="year_to">To:</label>
        <input type="number" id="year_to" name="year_to" class="year-input" placeholder="{{ max_year_hint|default:'2026' }}" value="{{ year_to }}">
        <button type="submit" class="btn btn-primary">Apply Filters</button>
        {% if search or subgroup or region or year_from or year_to %}
            <a href="{% url 'index' %}" class="btn btn-outline">Reset</a>
        {% endif %}
        <span style="margin-left: auto; color: #64748b; font-size: 0.85rem;">Showing <strong>{{ kpi.total_events_fmt }}</strong> records</span>
    </form>
</div>

<!-- KPI SUMMARY CARDS -->
<div class="kpi-grid">
    <div class="kpi-card">
        <div class="kpi-label">Filtered Events</div>
        <div class="kpi-value">{{ kpi.total_events_human }}</div>
        <div class="kpi-sub">Exact: {{ kpi.total_events_fmt }}</div>
    </div>
    <div class="kpi-card" style="border-left-color: #dc2626;">
        <div class="kpi-label">Total Deaths</div>
        <div class="kpi-value">{{ kpi.total_deaths_human }}</div>
        <div class="kpi-sub">Exact: {{ kpi.total_deaths_fmt }}</div>
    </div>
    <div class="kpi-card" style="border-left-color: #d97706;">
        <div class="kpi-label">Total Affected</div>
        <div class="kpi-value">{{ kpi.total_affected_human }}</div>
        <div class="kpi-sub">Exact: {{ kpi.total_affected_fmt }}</div>
    </div>
    <div class="kpi-card" style="border-left-color: #2563eb;">
        <div class="kpi-label">Economic Loss ('000 US$)</div>
        <div class="kpi-value">{{ kpi.total_loss_human }}</div>
        <div class="kpi-sub">Exact: {{ kpi.total_loss_fmt }}</div>
    </div>
</div>

<!-- INTERACTIVE CHART VISUALIZATIONS (6 CHARTS) -->
<div class="charts-grid">
    <div class="chart-card">
        <h3>1. Events by Disaster Subgroup</h3>
        <div class="chart-wrap"><canvas id="subgroupChart"></canvas></div>
    </div>
    <div class="chart-card">
        <h3>2. Monthly Disaster Trend (Events &amp; Deaths)</h3>
        <div class="chart-wrap"><canvas id="monthlyTrendChart"></canvas></div>
    </div>
    <div class="chart-card">
        <h3>3. Economic Loss by Region ('000 US$)</h3>
        <div class="chart-wrap"><canvas id="regionLossChart"></canvas></div>
    </div>
    <div class="chart-card">
        <h3>4. Top 10 Disaster Types by Frequency</h3>
        <div class="chart-wrap"><canvas id="topTypesChart"></canvas></div>
    </div>
    <div class="chart-card">
        <h3>5. Top 10 Countries by Total Deaths</h3>
        <div class="chart-wrap"><canvas id="topCountriesDeathsChart"></canvas></div>
    </div>
    <div class="chart-card">
        <h3>6. Monthly Seasonality (Affected &amp; Events)</h3>
        <div class="chart-wrap"><canvas id="monthlySeasonalityChart"></canvas></div>
    </div>
</div>

<!-- CRUD DATA TABLE -->
<div class="card">
    <div style="overflow-x: auto;">
        <table>
            <thead>
                <tr>
                    <th>DisNo</th>
                    <th>Subgroup</th>
                    <th>Disaster Type</th>
                    <th>Country (ISO)</th>
                    <th>Region</th>
                    <th>Year / Month</th>
                    <th class="num">Deaths</th>
                    <th class="num">Affected</th>
                    <th class="num">Economic Loss ('000 US$)</th>
                    <th>Actions</th>
                </tr>
            </thead>
            <tbody>
                {% for r in page_obj %}
                <tr>
                    <td><strong>{{ r.disno }}</strong></td>
                    <td>{{ r.disaster_subgroup|default:"-" }}</td>
                    <td>{{ r.disaster_type|default:"-" }}</td>
                    <td>{{ r.country|default:"-" }} ({{ r.iso|default:"-" }})</td>
                    <td>{{ r.region|default:"-" }}</td>
                    <td>{{ r.start_year|default:"-" }} / {{ r.start_month|default:"-" }}</td>
                    <td class="num">{{ r.total_deaths|floatformat:0|intcomma }}</td>
                    <td class="num">{{ r.total_affected|floatformat:0|intcomma }}</td>
                    <td class="num">{{ r.total_economic_loss|floatformat:2|intcomma }}</td>
                    <td style="white-space: nowrap;">
                        <a href="{% url 'edit_disaster' r.disno %}" class="btn btn-outline btn-sm">Edit</a>
                        <form action="{% url 'delete_disaster' r.disno %}" method="POST" style="display:inline;" onsubmit="return confirm('Delete {{ r.disno }}?');">
                            {% csrf_token %}
                            <button type="submit" class="btn btn-danger btn-sm">Delete</button>
                        </form>
                    </td>
                </tr>
                {% empty %}
                <tr><td colspan="10" style="text-align:center; padding: 2rem; color: #64748b;">No records found matching the active filters.</td></tr>
                {% endfor %}
            </tbody>
        </table>
    </div>

    <div class="pagination">
        <div>Page {{ page_obj.number|intcomma }} of {{ page_obj.paginator.num_pages|intcomma }}</div>
        <div>
            {% if page_obj.has_previous %}
                <a href="?page={{ page_obj.previous_page_number }}&search={{ search }}&subgroup={{ subgroup }}&region={{ region }}&year_from={{ year_from }}&year_to={{ year_to }}" class="btn btn-outline btn-sm">Previous</a>
            {% endif %}
            {% if page_obj.has_next %}
                <a href="?page={{ page_obj.next_page_number }}&search={{ search }}&subgroup={{ subgroup }}&region={{ region }}&year_from={{ year_from }}&year_to={{ year_to }}" class="btn btn-outline btn-sm">Next</a>
            {% endif %}
        </div>
    </div>
</div>

<script>
const chartData = {{ chart_json|safe }};
const palette = ['#0f4c3a', '#2563eb', '#d97706', '#dc2626', '#7c3aed', '#0891b2', '#16a34a', '#ea580c', '#4f46e5', '#db2777'];

const formatHumanScale = (val) => {
    const num = Number(val);
    const absVal = Math.abs(num);
    if (absVal >= 1e12) return (num / 1e12).toLocaleString('en-US', { maximumFractionDigits: 2 }) + ' Trillion';
    if (absVal >= 1e9) return (num / 1e9).toLocaleString('en-US', { maximumFractionDigits: 2 }) + ' Billion';
    if (absVal >= 1e6) return (num / 1e6).toLocaleString('en-US', { maximumFractionDigits: 2 }) + ' Million';
    return num.toLocaleString('en-US');
};

const formatTooltipValue = (val) => {
    const num = Number(val);
    if (Math.abs(num) >= 1e6) {
        return `${formatHumanScale(num)} (${num.toLocaleString('en-US')})`;
    }
    return num.toLocaleString('en-US');
};

// 1. Events by Disaster Subgroup
new Chart(document.getElementById('subgroupChart'), {
    type: 'doughnut',
    data: {
        labels: chartData.subgroup.labels,
        datasets: [{
            data: chartData.subgroup.counts,
            backgroundColor: ['#0f4c3a', '#2563eb', '#d97706', '#0891b2'],
            borderWidth: 1
        }]
    },
    options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
            legend: { position: 'right' },
            tooltip: {
                callbacks: {
                    label: (ctx) => `${ctx.label}: ${formatTooltipValue(ctx.parsed)}`
                }
            }
        }
    }
});

// 2. Monthly Disaster Trend (Events & Deaths grouped by Month Jan - Dec)
new Chart(document.getElementById('monthlyTrendChart'), {
    type: 'line',
    data: {
        labels: chartData.monthly.labels,
        datasets: [
            {
                label: 'Event Count',
                data: chartData.monthly.counts,
                borderColor: '#2563eb',
                backgroundColor: 'rgba(37, 99, 235, 0.12)',
                pointBackgroundColor: '#1d4ed8',
                pointRadius: 4,
                tension: 0.25,
                fill: true,
                yAxisID: 'y'
            },
            {
                label: 'Total Deaths',
                data: chartData.monthly.deaths,
                borderColor: '#dc2626',
                backgroundColor: 'rgba(220, 38, 38, 0.08)',
                pointBackgroundColor: '#b91c1c',
                pointRadius: 4,
                tension: 0.25,
                yAxisID: 'y1'
            }
        ]
    },
    options: {
        responsive: true,
        maintainAspectRatio: false,
        interaction: { mode: 'index', intersect: false },
        plugins: {
            tooltip: {
                callbacks: {
                    label: (ctx) => `${ctx.dataset.label}: ${formatTooltipValue(ctx.parsed.y)}`
                }
            }
        },
        scales: {
            y: {
                type: 'linear',
                position: 'left',
                beginAtZero: true,
                title: { display: true, text: 'Events' },
                ticks: { callback: (v) => formatHumanScale(v) }
            },
            y1: {
                type: 'linear',
                position: 'right',
                beginAtZero: true,
                grid: { drawOnChartArea: false },
                title: { display: true, text: 'Deaths' },
                ticks: { callback: (v) => formatHumanScale(v) }
            }
        }
    }
});

// 3. Economic Loss by Region (Distinct Color for Each Bar)
const regionBarColors = [
    '#2563eb', '#0d9488', '#d97706', '#7c3aed', '#e11d48', '#16a34a', '#0284c7', '#ea580c'
];
new Chart(document.getElementById('regionLossChart'), {
    type: 'bar',
    data: {
        labels: chartData.region.labels,
        datasets: [{
            label: "Economic Loss ('000 US$)",
            data: chartData.region.losses,
            backgroundColor: chartData.region.labels.map((_, i) => regionBarColors[i % regionBarColors.length]),
            borderRadius: 4
        }]
    },
    options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
            legend: { display: false },
            tooltip: {
                callbacks: {
                    label: (ctx) => `Economic Loss: ${formatTooltipValue(ctx.parsed.y)}`
                }
            }
        },
        scales: {
            y: {
                beginAtZero: true,
                ticks: { callback: (v) => formatHumanScale(v) }
            }
        }
    }
});

// 4. Top 10 Disaster Types by Frequency
new Chart(document.getElementById('topTypesChart'), {
    type: 'bar',
    data: {
        labels: chartData.types.labels,
        datasets: [{
            label: 'Events',
            data: chartData.types.counts,
            backgroundColor: palette,
            borderRadius: 4
        }]
    },
    options: {
        indexAxis: 'y',
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
            legend: { display: false },
            tooltip: {
                callbacks: {
                    label: (ctx) => `Events: ${formatTooltipValue(ctx.parsed.x)}`
                }
            }
        },
        scales: {
            x: {
                beginAtZero: true,
                ticks: { callback: (v) => formatHumanScale(v) }
            }
        }
    }
});

// 5. Top 10 Countries by Total Deaths (Purple/Magenta Palette)
const countryPalette = [
    '#581c87', '#6b21a8', '#7e22ce', '#9333ea', '#a855f7',
    '#c026d3', '#d946ef', '#db2777', '#e11d48', '#f43f5e'
];
new Chart(document.getElementById('topCountriesDeathsChart'), {
    type: 'bar',
    data: {
        labels: chartData.countries.labels,
        datasets: [{
            label: 'Total Deaths',
            data: chartData.countries.deaths,
            backgroundColor: countryPalette,
            borderRadius: 4
        }]
    },
    options: {
        indexAxis: 'y',
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
            legend: { display: false },
            tooltip: {
                callbacks: {
                    label: (ctx) => `Total Deaths: ${formatTooltipValue(ctx.parsed.x)}`
                }
            }
        },
        scales: {
            x: {
                beginAtZero: true,
                ticks: { callback: (v) => formatHumanScale(v) }
            }
        }
    }
});

// 6. Monthly Seasonality (Line Chart Rendered Before / On Top of 12 Distinct Bar Colors)
const monthlyBarColors = [
    '#0ea5e9', '#14b8a6', '#10b981', '#84cc16',
    '#eab308', '#f59e0b', '#f97316', '#ef4444',
    '#ec4899', '#8b5cf6', '#6366f1', '#3b82f6'
];
new Chart(document.getElementById('monthlySeasonalityChart'), {
    type: 'bar',
    data: {
        labels: chartData.monthly.labels,
        datasets: [
            {
                type: 'line',
                label: 'Total Affected',
                data: chartData.monthly.affected,
                borderColor: '#1e293b',
                backgroundColor: 'rgba(30, 41, 59, 0.10)',
                pointBackgroundColor: '#0f172a',
                pointBorderColor: '#ffffff',
                pointRadius: 4,
                borderWidth: 2.5,
                tension: 0.3,
                fill: false,
                order: 0,
                yAxisID: 'y1'
            },
            {
                type: 'bar',
                label: 'Events',
                data: chartData.monthly.counts,
                backgroundColor: monthlyBarColors,
                borderRadius: 4,
                order: 1,
                yAxisID: 'y'
            }
        ]
    },
    options: {
        responsive: true,
        maintainAspectRatio: false,
        interaction: { mode: 'index', intersect: false },
        plugins: {
            tooltip: {
                callbacks: {
                    label: (ctx) => `${ctx.dataset.label}: ${formatTooltipValue(ctx.parsed.y)}`
                }
            }
        },
        scales: {
            y: {
                type: 'linear',
                position: 'left',
                beginAtZero: true,
                title: { display: true, text: 'Events' },
                ticks: { callback: (v) => formatHumanScale(v) }
            },
            y1: {
                type: 'linear',
                position: 'right',
                beginAtZero: true,
                grid: { drawOnChartArea: false },
                title: { display: true, text: 'Affected' },
                ticks: { callback: (v) => formatHumanScale(v) }
            }
        }
    }
});
</script>
"""

FORM_HTML = """
<div class="card">
    <h2 style="margin-top:0;">{% if is_edit %}Edit Disaster Record: {{ record.disno }}{% else %}Add New Disaster Record{% endif %}</h2>
    <form method="POST">
        {% csrf_token %}
        <div class="form-grid">
            {% for field in form %}
            <div class="form-group">
                <label for="{{ field.id_for_label }}">{{ field.label }}{% if field.field.required %} *{% endif %}</label>
                {{ field }}
                {{ field.errors }}
            </div>
            {% endfor %}
        </div>
        <div style="margin-top: 1.5rem;">
            <button type="submit" class="btn btn-primary">{% if is_edit %}Update Record{% else %}Create Record{% endif %}</button>
            <a href="{% url 'index' %}" class="btn btn-outline">Cancel</a>
        </div>
    </form>
</div>
"""

UPLOAD_HTML = """
<div class="card" style="max-width: 720px; margin: 0 auto;">
    <h2 style="margin-top:0;">Upload EM-DAT Excel or CSV File</h2>
    <p style="color: #475569; font-size: 0.9rem; line-height: 1.5;">
        Upload either a raw EM-DAT Excel workbook (<code>.xlsx</code> / <code>.xls</code>) or a previously exported CSV file (<code>.csv</code>).
        The cleaning pipeline will automatically normalize country names, categorize Americas regions, group mass movement subtypes, and load the records into PostgreSQL.
    </p>
    <form method="POST" enctype="multipart/form-data">
        {% csrf_token %}
        <div class="upload-box">
            <div class="form-group" style="margin-bottom: 1rem;">
                <label for="{{ form.data_file.id_for_label }}">{{ form.data_file.label }} *</label>
                {{ form.data_file }}
                {{ form.data_file.errors }}
            </div>
            <div class="form-group">
                <label for="{{ form.import_mode.id_for_label }}">{{ form.import_mode.label }}</label>
                {{ form.import_mode }}
                {{ form.import_mode.errors }}
            </div>
        </div>
        <div>
            <button type="submit" class="btn btn-purple">Upload &amp; Import Data</button>
            <a href="{% url 'index' %}" class="btn btn-outline">Cancel</a>
        </div>
    </form>
</div>
"""

def render_django_page(request, inner_template_str, context):
    django_engine = engines["django"]
    body_html = django_engine.from_string(inner_template_str).render(context, request)
    full_html = django_engine.from_string(BASE_HTML).render({"body_html": body_html}, request)
    return HttpResponse(full_html)


# =============================================================================
# 9. DJANGO CRUD, UPLOAD, ANALYTICS AGGREGATION & EXPORT VIEWS
# =============================================================================
def build_dashboard_analytics(queryset):
    agg = queryset.aggregate(
        total_events=Count("disno"),
        total_deaths=Sum("total_deaths"),
        total_affected=Sum("total_affected"),
        total_loss=Sum("total_economic_loss"),
    )
    total_events = int(agg["total_events"] or 0)
    total_deaths = float(agg["total_deaths"] or 0)
    total_affected = float(agg["total_affected"] or 0)
    total_loss = float(agg["total_loss"] or 0)

    kpi = {
        "total_events": total_events,
        "total_deaths": total_deaths,
        "total_affected": total_affected,
        "total_loss": total_loss,
        "total_events_fmt": f"{total_events:,}",
        "total_deaths_fmt": f"{total_deaths:,.0f}",
        "total_affected_fmt": f"{total_affected:,.0f}",
        "total_loss_fmt": f"{total_loss:,.0f}",
        "total_events_human": format_human_scale(total_events),
        "total_deaths_human": format_human_scale(total_deaths),
        "total_affected_human": format_human_scale(total_affected),
        "total_loss_human": format_human_scale(total_loss),
    }

    # Chart 1: Subgroup breakdown
    sg_qs = (
        queryset.exclude(disaster_subgroup__isnull=True)
        .values("disaster_subgroup")
        .annotate(count=Count("disno"))
        .order_by("-count")
    )
    subgroup_data = {
        "labels": [row["disaster_subgroup"] for row in sg_qs],
        "counts": [row["count"] for row in sg_qs],
    }

    # Chart 2 & Chart 6: Grouped by Month (Jan - Dec)
    month_names = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    month_qs = (
        queryset.filter(start_month__gte=1, start_month__lte=12)
        .values("start_month")
        .annotate(
            count=Count("disno"),
            deaths=Sum("total_deaths"),
            affected=Sum("total_affected"),
        )
        .order_by("start_month")
    )
    month_map = {row["start_month"]: row for row in month_qs}
    monthly_data = {
        "labels": month_names,
        "counts": [month_map.get(m, {}).get("count", 0) for m in range(1, 13)],
        "deaths": [float(month_map.get(m, {}).get("deaths") or 0) for m in range(1, 13)],
        "affected": [float(month_map.get(m, {}).get("affected") or 0) for m in range(1, 13)],
    }

    # Chart 3: Region economic loss
    reg_qs = (
        queryset.exclude(region__isnull=True)
        .exclude(region="")
        .values("region")
        .annotate(loss=Sum("total_economic_loss"))
        .order_by("-loss")
    )
    region_data = {
        "labels": [row["region"] for row in reg_qs],
        "losses": [round(float(row["loss"] or 0), 2) for row in reg_qs],
    }

    # Chart 4: Top 10 disaster types
    type_qs = (
        queryset.exclude(disaster_type__isnull=True)
        .exclude(disaster_type="")
        .values("disaster_type")
        .annotate(count=Count("disno"))
        .order_by("-count")[:10]
    )
    types_data = {
        "labels": [row["disaster_type"] for row in type_qs],
        "counts": [row["count"] for row in type_qs],
    }

    # Chart 5: Top 10 countries by total deaths
    country_qs = (
        queryset.exclude(country__isnull=True)
        .exclude(country="")
        .values("country")
        .annotate(deaths=Sum("total_deaths"))
        .order_by("-deaths")[:10]
    )
    countries_data = {
        "labels": [row["country"] for row in country_qs],
        "deaths": [float(row["deaths"] or 0) for row in country_qs],
    }

    chart_payload = {
        "subgroup": subgroup_data,
        "monthly": monthly_data,
        "region": region_data,
        "types": types_data,
        "countries": countries_data,
    }
    return kpi, json.dumps(chart_payload)


def index(request):
    search = request.GET.get("search", "").strip()
    subgroup = request.GET.get("subgroup", "").strip()
    region = request.GET.get("region", "").strip()
    year_from = request.GET.get("year_from", "").strip()
    year_to = request.GET.get("year_to", "").strip()
    page_number = request.GET.get("page", 1)

    base_qs = ClimateChangeDisaster.objects.all()
    queryset = base_qs

    if search:
        queryset = queryset.filter(
            Q(disno__icontains=search) |
            Q(country__icontains=search) |
            Q(disaster_type__icontains=search) |
            Q(iso__icontains=search)
        )
    if subgroup:
        queryset = queryset.filter(disaster_subgroup=subgroup)
    if region:
        queryset = queryset.filter(region=region)
    if year_from.isdigit():
        queryset = queryset.filter(start_year__gte=int(year_from))
    if year_to.isdigit():
        queryset = queryset.filter(start_year__lte=int(year_to))

    try:
        distinct_regions = list(
            base_qs.exclude(region__isnull=True)
            .exclude(region="")
            .values_list("region", flat=True)
            .distinct()
            .order_by("region")
        )
        year_bounds = base_qs.aggregate(
            min_y=models.Min("start_year"),
            max_y=models.Max("start_year")
        )
        min_year_hint = year_bounds["min_y"] or ""
        max_year_hint = year_bounds["max_y"] or ""

        kpi, chart_json = build_dashboard_analytics(queryset)
        paginator = Paginator(queryset, 20)
        page_obj = paginator.get_page(page_number)
    except Exception as e:
        messages.error(request, f"Database error: {e}. Click 'Upload Excel / CSV' or 'Run Default ETL' to populate the table.")
        distinct_regions = []
        min_year_hint = ""
        max_year_hint = ""
        kpi = {
            "total_events": 0,
            "total_deaths": 0,
            "total_affected": 0,
            "total_loss": 0,
            "total_events_fmt": "0",
            "total_deaths_fmt": "0",
            "total_affected_fmt": "0",
            "total_loss_fmt": "0",
            "total_events_human": "0",
            "total_deaths_human": "0",
            "total_affected_human": "0",
            "total_loss_human": "0",
        }
        chart_json = json.dumps({
            "subgroup": {"labels": [], "counts": []},
            "monthly": {"labels": [], "counts": [], "deaths": [], "affected": []},
            "region": {"labels": [], "losses": []},
            "types": {"labels": [], "counts": []},
            "countries": {"labels": [], "deaths": []},
        })
        page_obj = Paginator([], 20).get_page(1)

    return render_django_page(request, INDEX_HTML, {
        "page_obj": page_obj,
        "kpi": kpi,
        "chart_json": chart_json,
        "search": search,
        "subgroup": subgroup,
        "region": region,
        "year_from": year_from,
        "year_to": year_to,
        "min_year_hint": min_year_hint,
        "max_year_hint": max_year_hint,
        "regions": distinct_regions,
        "subgroups": ["Climatological", "Hydrological", "Geophysical", "Meteorological"],
    })

def create_disaster(request):
    if request.method == "POST":
        form = DisasterForm(request.POST, is_edit=False)
        if form.is_valid():
            obj = form.save()
            messages.success(request, f"Record {obj.disno} created successfully.")
            return redirect("index")
    else:
        form = DisasterForm(initial={"disaster_group": "Natural"}, is_edit=False)

    return render_django_page(request, FORM_HTML, {"form": form, "is_edit": False})

def edit_disaster(request, disno):
    record = get_object_or_404(ClimateChangeDisaster, disno=disno)
    if request.method == "POST":
        form = DisasterForm(request.POST, instance=record, is_edit=True)
        if form.is_valid():
            form.save()
            messages.success(request, f"Record {disno} updated successfully.")
            return redirect("index")
    else:
        form = DisasterForm(instance=record, is_edit=True)

    return render_django_page(request, FORM_HTML, {"form": form, "record": record, "is_edit": True})

def upload_data(request):
    if request.method == "POST":
        form = DataUploadForm(request.POST, request.FILES)
        if form.is_valid():
            uploaded_file = form.cleaned_data["data_file"]
            mode = form.cleaned_data["import_mode"]
            try:
                count = process_uploaded_file(uploaded_file, mode=mode)
                action_label = "replaced with" if mode == "replace" else "merged/upserted with"
                messages.success(
                    request,
                    f"Upload complete: PostgreSQL table {action_label} {count:,} cleaned records from '{uploaded_file.name}'."
                )
                return redirect("index")
            except Exception as e:
                messages.error(request, f"File import failed: {e}")
    else:
        form = DataUploadForm()

    return render_django_page(request, UPLOAD_HTML, {"form": form})

@require_POST
def delete_disaster(request, disno):
    record = get_object_or_404(ClimateChangeDisaster, disno=disno)
    record.delete()
    messages.success(request, f"Record {disno} deleted.")
    return redirect("index")

@require_POST
def clear_all(request):
    try:
        deleted_count = clear_all_disaster_data()
        messages.success(request, f"All disaster data cleared ({deleted_count:,} records deleted).")
    except Exception as e:
        messages.error(request, f"Failed to clear data: {e}")
    return redirect("index")

@require_POST
def run_etl(request):
    try:
        count = run_etl_pipeline()
        messages.success(request, f"Default ETL completed: {count:,} records imported into PostgreSQL and saved to {EXPORT_CSV}.")
    except Exception as e:
        messages.error(request, f"ETL failed: {e}")
    return redirect("index")

def export_csv(request):
    try:
        qs = ClimateChangeDisaster.objects.all().values()
        df = pd.DataFrame(list(qs))
        response = HttpResponse(content_type="text/csv; charset=utf-8")
        response["Content-Disposition"] = f'attachment; filename="{EXPORT_CSV}"'
        df.to_csv(path_or_buf=response, index=False, encoding="utf-8")
        return response
    except Exception as e:
        messages.error(request, f"CSV export failed: {e}")
        return redirect("index")


# =============================================================================
# 10. URL ROUTING & CLI ENTRYPOINT
# =============================================================================
urlpatterns = [
    path("admin/", admin.site.urls),
    path("", index, name="index"),
    path("add/", create_disaster, name="create_disaster"),
    path("upload/", upload_data, name="upload_data"),
    path("edit/<path:disno>/", edit_disaster, name="edit_disaster"),
    path("delete/<path:disno>/", delete_disaster, name="delete_disaster"),
    path("clear-all/", clear_all, name="clear_all"),
    path("etl/", run_etl, name="run_etl"),
    path("export/", export_csv, name="export_csv"),
]

if __name__ == "__main__":
    if "--etl-only" in sys.argv:
        count = run_etl_pipeline()
        print(f"ETL complete. {count:,} rows loaded into '{TABLE_NAME}' and exported to '{EXPORT_CSV}'.")
    elif "--clear-only" in sys.argv:
        deleted = clear_all_disaster_data()
        print(f"Cleared {deleted:,} rows from '{TABLE_NAME}'.")
    else:
        if len(sys.argv) == 1:
            sys.argv.extend(["runserver", "127.0.0.1:8000"])
        if "runserver" in sys.argv:
            ensure_system_tables_and_admin()
        execute_from_command_line(sys.argv)
