import requests
import pandas as pd
import time

from bs4 import BeautifulSoup
from pathlib import Path
from datetime import datetime

# =====================================
# 1. إعدادات المشروع
# =====================================

BASE_URL = "https://egypt.tanqeeb.com"

DESKTOP = Path.home() / "Desktop"
MASTER_FILE = DESKTOP / "Data_Analyst_Jobs_Egypt_Cleaned.xlsx"

PARAMS = {
    "keywords": "Data Analyst",
    "country": 213,
    "state": 0,
    "category": -1,
    "workplace": 0,
    "search_period": 0,
    "lang": "all"
}

MAX_PAGES = 6

# =====================================
# 2. قراءة البيانات القديمة
# =====================================

if MASTER_FILE.exists():
    df_old = pd.read_excel(MASTER_FILE)
    print("Existing rows:", len(df_old))
else:
    df_old = pd.DataFrame(columns=[
        "Job Title",
        "Company",
        "Employment Type",
        "Workplace",
        "Location",
        "Posted Date",
        "Job URL",
        "Posted Date Parsed"
    ])

# التأكد من وجود الأعمدة المطلوبة
required_columns = [
    "Job Title",
    "Company",
    "Employment Type",
    "Workplace",
    "Location",
    "Posted Date",
    "Job URL",
    "Posted Date Parsed"
]

for col in required_columns:
    if col not in df_old.columns:
        df_old[col] = pd.NA

# توحيد شكل الروابط قبل المقارنة
df_old["Job URL"] = df_old["Job URL"].astype("string").str.strip()

# =====================================
# 3. جمع الوظائف من الموقع
# =====================================

session = requests.Session()

session.headers.update({
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    )
})

all_jobs = []

for page in range(1, MAX_PAGES + 1):

    if page == 1:
        url = f"{BASE_URL}/ar/jobs/search"
    else:
        url = f"{BASE_URL}/ar/jobs/search/page/{page}"

    print(f"Checking page {page}...")

    try:
        response = session.get(
            url,
            params=PARAMS,
            timeout=30
        )
        response.raise_for_status()

    except requests.RequestException as error:
        print(f"Could not retrieve page {page}: {error}")
        time.sleep(3)
        continue

    soup = BeautifulSoup(response.text, "html.parser")
    job_cards = soup.select("article[data-job-id]")

    print("Cards found:", len(job_cards))

    for job in job_cards:

        job_url = (
            job.get("data-job-share-url")
            or job.get("data-job-url")
        )

        if not job_url:
            link = job.select_one("a[href]")
            if link:
                job_url = link.get("href")

        if not job_url:
            continue

        if job_url.startswith("/"):
            job_url = BASE_URL + job_url

        elif not job_url.startswith("http"):
            continue

        job_data = {
            "Job Title": (
                job.get("data-job-name-alt")
                or job.get("data-job-name")
            ),
            "Company": job.get("data-job-company"),
            "Employment Type": job.get("data-job-type"),
            "Workplace": job.get("data-job-workplace"),
            "Location": job.get("data-job-location"),
            "Posted Date": job.get("data-job-date"),
            "Job URL": job_url.strip(),
            "Posted Date Parsed": pd.NaT
        }

        all_jobs.append(job_data)

    if page < MAX_PAGES:
        time.sleep(3)

# =====================================
# 4. تحويل النتائج إلى DataFrame
# =====================================

df_new = pd.DataFrame(
    all_jobs,
    columns=required_columns
)

# تنظيف النصوص الأساسية
for col in [
    "Job Title",
    "Company",
    "Employment Type",
    "Workplace",
    "Location",
    "Posted Date",
    "Job URL"
]:
    df_new[col] = (
        df_new[col]
        .astype("string")
        .str.strip()
    )

# حذف التكرار داخل نتائج التشغيل نفسه
df_new = df_new.drop_duplicates(
    subset=["Job URL"],
    keep="first"
)

# =====================================
# 5. اكتشاف الوظائف الجديدة
# =====================================

existing_urls = set(
    df_old["Job URL"].dropna().astype(str)
)

df_added = df_new[
    ~df_new["Job URL"].isin(existing_urls)
].copy()

print("Unique jobs found:", len(df_new))
print("New jobs to add:", len(df_added))

# وقت اكتشاف الوظيفة لأول مرة
if "Scraped At" not in df_old.columns:
    df_old["Scraped At"] = pd.NaT

df_added["Scraped At"] = datetime.now().strftime(
    "%Y-%m-%d %H:%M:%S"
)

# =====================================
# 6. دمج البيانات وحفظها
# =====================================

df_final = pd.concat(
    [df_old, df_added],
    ignore_index=True
)

# ضمان عدم تكرار الروابط في الملف النهائي
df_final["Job URL"] = (
    df_final["Job URL"]
    .astype("string")
    .str.strip()
)

df_final = df_final.drop_duplicates(
    subset=["Job URL"],
    keep="first"
)

# إنشاء مجلد Desktop عند الحاجة
DESKTOP.mkdir(parents=True, exist_ok=True)

# الحفظ في نفس الملف الذي سيقرأه Power BI
df_final.to_excel(
    MASTER_FILE,
    sheet_name="Cleaned Jobs",
    index=False
)

# =====================================
# 7. تقرير التشغيل
# =====================================

print("\nAutomation run completed.")
print("New jobs added:", len(df_added))
print("Total unique jobs:", len(df_final))
print("Saved to:", MASTER_FILE)

