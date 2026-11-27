import io
import json
import re
import threading
import time
import uuid
from typing import Dict, List
from urllib.parse import parse_qs, urlparse

import httpx
import openpyxl
import pandas as pd
from bs4 import BeautifulSoup
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import HTMLResponse, StreamingResponse
from google_play_scraper import Sort, reviews as gplay_reviews

app = FastAPI(title="OSINT Reviews Collector")

# Хранилище статуса задач в памяти сервера
TASKS: Dict[str, Dict] = {}


# --- ПАРСЕРЫ ПЛОЩАДОК ---
def scrape_trustpilot(url: str, limit: int) -> List[Dict]:
    results, page = [], 1
    base_url = url.split("?")[0]
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/124.0.0.0 Safari/537.36",
        "Accept-Language": "en-US,en;q=0.9",
    }
    with httpx.Client(headers=headers, timeout=15.0, follow_redirects=True) as client:
        while len(results) < limit:
            resp = client.get(f"{base_url}?page={page}")
            if resp.status_code != 200:
                break
            soup = BeautifulSoup(resp.text, "html.parser")
            script = soup.find("script", id="__NEXT_DATA__")
            if not script:
                break
            data = json.loads(script.string)
            raw_reviews = data.get("props", {}).get("pageProps", {}).get("reviews", [])
            if not raw_reviews:
                break
            for item in raw_reviews:
                if len(results) >= limit:
                    break
                results.append({
                    "Автор": item.get("consumer", {}).get("displayName", "Anonymous"),
                    "Оценка": item.get("rating"),
                    "Дата": item.get("dates", {}).get("publishedDate", "")[:10],
                    "Заголовок": item.get("title", ""),
                    "Текст отзыва": item.get("text", "").replace("\n", " ").strip(),
                })
            page += 1
            time.sleep(0.3)
    return results


def scrape_google_play(url: str, limit: int) -> List[Dict]:
    app_id = parse_qs(urlparse(url).query).get("id", [None])[0]
    if not app_id:
        return []
    raw_reviews, _ = gplay_reviews(app_id, lang="en", country="us", sort=Sort.NEWEST, count=limit)
    return [
        {
            "Автор": item.get("userName", "Anonymous"),
            "Оценка": item.get("score"),
            "Дата": item["at"].strftime("%Y-%m-%d") if item.get("at") else "",
            "Заголовок": "",
            "Текст отзыва": (item.get("content") or "").replace("\n", " ").strip(),
        }
        for item in raw_reviews[:limit]
    ]


def scrape_app_store(url: str, limit: int) -> List[Dict]:
    match = re.search(r"/id(\d+)", url)
    if not match:
        return []
    app_id = match.group(1)
    results, page = [], 1
    with httpx.Client(timeout=15.0) as client:
        while len(results) < limit and page <= 10:
            rss_url = f"https://itunes.apple.com/us/rss/customerreviews/page={page}/id={app_id}/sortby=mostrecent/json"
            resp = client.get(rss_url)
            if resp.status_code != 200:
                break
            entries = resp.json().get("feed", {}).get("entry", [])
            if not entries:
                break
            for entry in entries:
                if len(results) >= limit:
                    break
                if "im:rating" not in entry:
                    continue
                results.append({
                    "Автор": entry.get("author", {}).get("name", {}).get("label", "Anonymous"),
                    "Оценка": int(entry.get("im:rating", {}).get("label", 0)),
                    "Дата": entry.get("updated", {}).get("label", "")[:10],
                    "Заголовок": entry.get("title", {}).get("label", ""),
                    "Текст отзыва": entry.get("content", {}).get("label", "").replace("\n", " ").strip(),
                })
            page += 1
            time.sleep(0.2)
    return results


def scrape_protected_via_api(url: str, api_key: str, limit: int) -> List[Dict]:
    if not api_key:
        return []
    params = {"url": url, "apikey": api_key, "js_render": "true", "premium_proxy": "true"}
    resp = httpx.get("https://api.zenrows.com/v1/", params=params, timeout=45.0)
    if resp.status_code != 200:
        return []
    soup = BeautifulSoup(resp.text, "html.parser")
    results = []
    for script in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(script.string)
            items = data if isinstance(data, list) else [data]
            for obj in items:
                reviews_list = obj.get("review", [])
                if isinstance(reviews_list, dict):
                    reviews_list = [reviews_list]
                for r in reviews_list:
                    if len(results) >= limit:
                        break
                    author = r.get("author", {})
                    results.append({
                        "Автор": author.get("name") if isinstance(author, dict) else str(author or "Anonymous"),
                        "Оценка": r.get("reviewRating", {}).get("ratingValue"),
                        "Дата": str(r.get("datePublished", ""))[:10],
                        "Заголовок": r.get("name", ""),
                        "Текст отзыва": str(r.get("reviewBody", "")).replace("\n", " ").strip(),
                    })
        except Exception:
            continue
    return results


# --- ФОНОВАЯ ОБРАБОТКА EXCEL ---
def run_scraping_job(task_id: str, file_bytes: bytes, limit: int, zenrows_key: str):
    task = TASKS[task_id]
    try:
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=False)
        ws = wb.active

        links = []
        for row_idx in range(4, ws.max_row + 1):
            priority = ws.cell(row=row_idx, column=1).value
            competitor = ws.cell(row=row_idx, column=2).value
            platform = ws.cell(row=row_idx, column=3).value
            raw_link = ws.cell(row=row_idx, column=4).value
            page_type = ws.cell(row=row_idx, column=5).value

            if not competitor or platform == "Площадка" or page_type == "Профиль без отзывов":
                continue

            url = None
            if isinstance(raw_link, str):
                match = re.search(r'HYPERLINK\("([^"]+)"', raw_link)
                url = match.group(1) if match else (raw_link if raw_link.startswith("http") else None)

            if url:
                links.append({
                    "priority": priority,
                    "competitor": competitor,
                    "platform": platform,
                    "url": url,
                    "page_type": page_type,
                })

        task["total"] = len(links)
        all_reviews, logs = [], []

        for idx, item in enumerate(links, 1):
            task["current_item"] = f"{item['competitor']} ({item['platform']})"
            platform = item["platform"]
            url = item["url"]

            try:
                if platform == "Trustpilot":
                    reviews = scrape_trustpilot(url, limit)
                elif platform == "Google Play":
                    reviews = scrape_google_play(url, limit)
                elif platform == "App Store":
                    reviews = scrape_app_store(url, limit)
                else:
                    reviews = scrape_protected_via_api(url, zenrows_key, limit)
            except Exception:
                reviews = []

            for r in reviews:
                all_reviews.append({
                    "Приоритет": item["priority"],
                    "Конкурент": item["competitor"],
                    "Площадка": platform,
                    "Тип страницы": item["page_type"],
                    **r,
                    "Ссылка": url,
                })

            logs.append({
                "Конкурент": item["competitor"],
                "Площадка": platform,
                "Собрано": len(reviews),
                "Статус": "OK" if reviews else ("Нужен ZenRows API" if platform not in ["Trustpilot", "Google Play", "App Store"] and not zenrows_key else "0 отзывов / Блок"),
                "URL": url,
            })

            task["processed"] = idx
            task["reviews_count"] = len(all_reviews)

        # Формируем готовый Excel в памяти
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            pd.DataFrame(all_reviews).to_excel(writer, sheet_name="Все отзывы", index=False)
            pd.DataFrame(logs).to_excel(writer, sheet_name="Отчет по ссылкам", index=False)
        output.seek(0)

        task["excel_bytes"] = output.getvalue()
        task["status"] = "done"

    except Exception as e:
        task["status"] = "error"
        task["error"] = str(e)


# --- ВЕБ-ИНТЕРФЕЙС САЙТА ---
@app.get("/", response_class=HTMLResponse)
def home_page():
    return """
    <!DOCTYPE html>
    <html lang="ru">
    <head>
        <meta charset="UTF-8">
        <title>OSINT Reviews Extractor</title>
        <style>
            body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; background: #f4f6f9; color: #1f2937; display: flex; justify-content: center; padding: 50px 20px; }
            .card { background: white; padding: 36px; border-radius: 16px; box-shadow: 0 10px 25px rgba(0,0,0,0.06); max-width: 540px; width: 100%; }
            h1 { font-size: 22px; margin-top: 0; margin-bottom: 8px; }
            p.sub { color: #6b7280; font-size: 14px; margin-bottom: 24px; }
            label { display: block; font-weight: 600; font-size: 14px; margin-bottom: 6px; margin-top: 16px; }
            input[type="file"], input[type="number"], input[type="text"] { width: 100%; padding: 10px; border: 1px solid #d1d5db; border-radius: 8px; box-sizing: border-box; font-size: 14px; }
            button { margin-top: 24px; width: 100%; padding: 14px; background: #2563eb; color: white; border: none; border-radius: 8px; font-size: 16px; font-weight: 600; cursor: pointer; transition: 0.2s; }
            button:hover { background: #1d4ed8; }
            button:disabled { background: #93c5fd; cursor: not-allowed; }
            #progressBox { display: none; margin-top: 24px; padding: 16px; background: #f8fafc; border-radius: 10px; border: 1px solid #e2e8f0; }
            .bar-bg { width: 100%; height: 10px; background: #e2e8f0; border-radius: 99px; overflow: hidden; margin: 10px 0; }
            .bar-fill { height: 100%; width: 0%; background: #2563eb; transition: width 0.3s; }
            .download-btn { display: none; margin-top: 16px; text-align: center; background: #10b981; color: white; padding: 12px; border-radius: 8px; text-decoration: none; font-weight: 600; }
        </style>
    </head>
    <body>
        <div class="card">
            <h1>Выгрузка отзывов конкурентов</h1>
            <p class="sub">Загрузите Excel-таблицу со ссылками — сервис соберет до 250 отзывов с каждой площадки и объединит их в один файл.</p>
            
            <form id="uploadForm">
                <label>1. Файл со ссылками (.xlsx)</label>
                <input type="file" id="fileInput" accept=".xlsx" required>

                <label>2. Максимум отзывов с одной ссылки</label>
                <input type="number" id="limitInput" value="250" min="1" max="250">

                <label>3. Ключ ZenRows API (необязательно — для G2, BBB, Capterra)</label>
                <input type="text" id="apiKeyInput" placeholder="Оставьте пустым для сбора Trustpilot, App Store и Google Play">

                <button type="submit" id="submitBtn">Запустить сбор отзывов</button>
            </form>

            <div id="progressBox">
                <div id="statusText" style="font-weight: 600; font-size: 14px;">Подготовка...</div>
                <div class="bar-bg"><div class="bar-fill" id="barFill"></div></div>
                <div id="detailsText" style="font-size: 13px; color: #6b7280;"></div>
                <a id="downloadLink" class="download-btn" href="#">Скачать единый Excel-файл</a>
            </div>
        </div>

        <script>
            document.getElementById('uploadForm').onsubmit = async (e) => {
                e.preventDefault();
                const file = document.getElementById('fileInput').files[0];
                if (!file) return;

                const formData = new FormData();
                formData.append('file', file);
                formData.append('limit', document.getElementById('limitInput').value);
                formData.append('zenrows_key', document.getElementById('apiKeyInput').value);

                document.getElementById('submitBtn').disabled = true;
                document.getElementById('progressBox').style.display = 'block';
                document.getElementById('downloadLink').style.display = 'none';

                const res = await fetch('/start', { method: 'POST', body: formData });
                const { task_id } = await res.json();

                const timer = setInterval(async () => {
                    const statusRes = await fetch(`/status/${task_id}`);
                    const data = await statusRes.json();

                    if (data.total > 0) {
                        const pct = Math.round((data.processed / data.total) * 100);
                        document.getElementById('barFill').style.width = pct + '%';
                        document.getElementById('statusText').innerText = `Обработано ${data.processed} из ${data.total} ссылок (${pct}%)`;
                        document.getElementById('detailsText').innerText = `Сейчас: ${data.current_item} | Собрано отзывов: ${data.reviews_count}`;
                    }

                    if (data.status === 'done') {
                        clearInterval(timer);
                        document.getElementById('statusText').innerText = `Готово! Собрано ${data.reviews_count} отзывов.`;
                        document.getElementById('detailsText').innerText = '';
                        const dl = document.getElementById('downloadLink');
                        dl.href = `/download/${task_id}`;
                        dl.style.display = 'block';
                        document.getElementById('submitBtn').disabled = false;
                    } else if (data.status === 'error') {
                        clearInterval(timer);
                        document.getElementById('statusText').innerText = 'Ошибка: ' + data.error;
                        document.getElementById('submitBtn').disabled = false;
                    }
                }, 1500);
            };
        </script>
    </body>
    </html>
    """


@app.post("/start")
async def start_job(
    file: UploadFile = File(...),
    limit: int = Form(250),
    zenrows_key: str = Form(""),
):
    file_bytes = await file.read()
    task_id = str(uuid.uuid4())
    TASKS[task_id] = {
        "status": "running",
        "processed": 0,
        "total": 0,
        "reviews_count": 0,
        "current_item": "Чтение файла...",
    }
    thread = threading.Thread(target=run_scraping_job, args=(task_id, file_bytes, limit, zenrows_key.strip()))
    thread.start()
    return {"task_id": task_id}


@app.get("/status/{task_id}")
def get_status(task_id: str):
    task = TASKS.get(task_id)
    if not task:
        raise HTTPException(status_code=404, detail="Задача не найдена")
    return {
        "status": task["status"],
        "processed": task["processed"],
        "total": task["total"],
        "reviews_count": task["reviews_count"],
        "current_item": task["current_item"],
        "error": task.get("error"),
    }


@app.get("/download/{task_id}")
def download_result(task_id: str):
    task = TASKS.get(task_id)
    if not task or task["status"] != "done":
        raise HTTPException(status_code=404, detail="Файл еще не готов")
    return StreamingResponse(
        io.BytesIO(task["excel_bytes"]),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": "attachment; filename=all_osint_reviews.xlsx"},
    )
