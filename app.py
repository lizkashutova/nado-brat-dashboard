import os
import json
import re
from datetime import datetime, timedelta
import random
from pathlib import Path
from fastapi import FastAPI, UploadFile, File, Query, Response
from fastapi.responses import HTMLResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
import pandas as pd
import openpyxl

app = FastAPI(
    title="BI Dashboard Надо Брать",
    description="Высокопроизводительный BI-дашборд для агентства недвижимости «Надо Брать»",
    version="1.0.0"
)

# Active database path
UPLOAD_DIR = Path("uploads")
UPLOAD_DIR.mkdir(exist_ok=True)
SAMPLE_FILE_PATH = Path("sample_data.xlsx")
ACTIVE_FILE_VAR = "active_dataset.json"

def get_active_filepath():
    """Gets the path of the currently active Excel dataset."""
    config_path = Path(ACTIVE_FILE_VAR)
    if config_path.exists():
        try:
            with open(config_path, "r", encoding="utf-8") as f:
                data = json.load(f)
                path = Path(data.get("path", str(SAMPLE_FILE_PATH)))
                if path.exists():
                    return path
        except Exception:
            pass
    return SAMPLE_FILE_PATH

def set_active_filepath(path: Path):
    """Sets the path of the currently active Excel dataset."""
    with open(ACTIVE_FILE_VAR, "w", encoding="utf-8") as f:
        json.dump({"path": str(path)}, f, ensure_ascii=False)

def generate_sample_excel():
    """Generates a highly realistic real estate dataset and saves it as an Excel file."""
    if SAMPLE_FILE_PATH.exists():
        return

    random.seed(42)
    districts = [
        "Пресненский", "Раменки", "Таганский", "Даниловский", 
        "Сокольники", "Хорошево-Мневники", "Замоскворечье", "Арбат"
    ]
    property_types = ["Квартира", "Апартаменты", "Загородный дом", "Коммерческая"]
    agents = ["Петров А.С.", "Иванова М.В.", "Смирнов Д.А.", "Козлова Е.Н.", "Волков К.И."]
    statuses = ["Продано", "В процессе", "Отменено"]
    status_weights = [0.75, 0.20, 0.05]

    data = []
    start_date = datetime.now() - timedelta(days=365)

    for i in range(1, 501):
        deal_id = f"TR-{1000 + i}"
        date = start_date + timedelta(days=random.randint(0, 360), hours=random.randint(0, 23))
        district = random.choice(districts)
        prop_type = random.choice(property_types)
        
        # Room setup based on property type
        if prop_type == "Коммерческая":
            rooms = "Свободная"
            area = round(random.uniform(50.0, 600.0), 1)
        elif prop_type == "Загородный дом":
            rooms = f"{random.randint(4, 8)}"
            area = round(random.uniform(120.0, 500.0), 1)
        else:
            rooms = f"{random.randint(1, 4)}"
            area = round(random.uniform(28.0, 160.0), 1)

        # Base price per sq.m in rubles depending on district
        # Premium: Арбат, Пресненский, Замоскворечье
        # Mid-high: Раменки, Таганский
        # Mid: Хорошево-Мневники, Сокольники, Даниловский
        if district in ["Арбат", "Пресненский", "Замоскворечье"]:
            base_sqm_price = random.uniform(650000, 1200000)
        elif district in ["Раменки", "Таганский"]:
            base_sqm_price = random.uniform(450000, 750000)
        else:
            base_sqm_price = random.uniform(300000, 500000)

        # Price modifiers based on type
        if prop_type == "Апартаменты":
            base_sqm_price *= 0.9  # usually cheaper than standard apartments
        elif prop_type == "Коммерческая":
            base_sqm_price *= 1.1

        price = int(area * base_sqm_price)
        # Round price to nearest thousand
        price = (price // 1000) * 1000

        agent = random.choice(agents)
        status = random.choices(statuses, weights=status_weights)[0]
        
        if status == "Продано":
            days_on_market = random.randint(14, 150)
        elif status == "В процессе":
            days_on_market = random.randint(5, 45)
        else:
            days_on_market = random.randint(30, 180)

        data.append({
            "ID сделки": deal_id,
            "Дата сделки": date.strftime("%Y-%m-%d"),
            "Район": district,
            "Тип недвижимости": prop_type,
            "Количество комнат": rooms,
            "Площадь (кв. м)": area,
            "Цена (руб)": price,
            "Агент": agent,
            "Статус": status,
            "Срок экспозиции (дней)": days_on_market
        })

    df = pd.DataFrame(data)
    
    # Save using openpyxl
    df.to_excel(SAMPLE_FILE_PATH, index=False, sheet_name="Сделки")

# Ensure sample data exists
generate_sample_excel()

# Serve static files if they exist (custom styles, JS etc)
# Since we write everything in a single template for simplicity and speed, we will mount static just in case
app.mount("/static", StaticFiles(directory="static", check_dir=False), name="static")

@app.get("/", response_class=HTMLResponse)
async def read_index():
    template_path = Path("templates/index.html")
    if not template_path.exists():
        return HTMLResponse("Frontend template is currently generating. Please reload in a moment.", status_code=503)
    with open(template_path, "r", encoding="utf-8") as f:
        html = f.read()
    return HTMLResponse(content=html, status_code=200)

@app.get("/api/data")
async def get_data(
    district: list[str] = Query(None),
    property_type: list[str] = Query(None),
    rooms: list[str] = Query(None),
    agent: list[str] = Query(None),
    status: list[str] = Query(None),
    date_start: str = Query(None),
    date_end: str = Query(None)
):
    filepath = get_active_filepath()
    if not filepath.exists():
        return JSONResponse({"error": "Dataset not found. Please reset or upload a file."}, status_code=404)

    try:
        df = pd.read_excel(filepath)
    except Exception as e:
        return JSONResponse({"error": f"Failed to read Excel file: {str(e)}"}, status_code=500)

    # Required columns validation
    required_cols = ["ID сделки", "Дата сделки", "Район", "Тип недвижимости", "Количество комнат", "Площадь (кв. м)", "Цена (руб)", "Агент", "Статус", "Срок экспозиции (дней)"]
    for col in required_cols:
        if col not in df.columns:
            # Try to auto-map columns if slightly different names
            mapping = {
                "id": "ID сделки", "date": "Дата сделки", "district": "Район", "type": "Тип недвижимости",
                "area": "Площадь (кв. м)", "price": "Цена (руб)", "status": "Статус", "agent": "Агент"
            }
            # Fallback for simple testing or minor differences
            df.rename(columns={c: mapping[c.lower()] for c in df.columns if c.lower() in mapping}, inplace=True)
            break

    # Convert Date column to datetime
    df["Дата сделки"] = pd.to_datetime(df["Дата сделки"])

    # Extract unique filter options before applying filters
    available_districts = sorted(df["Район"].dropna().unique().tolist())
    available_types = sorted(df["Тип недвижимости"].dropna().unique().tolist())
    available_rooms = sorted(df["Количество комнат"].dropna().astype(str).unique().tolist())
    available_agents = sorted(df["Агент"].dropna().unique().tolist())
    available_statuses = sorted(df["Статус"].dropna().unique().tolist())
    min_date = df["Дата сделки"].min().strftime("%Y-%m-%d") if not df.empty else ""
    max_date = df["Дата сделки"].max().strftime("%Y-%m-%d") if not df.empty else ""

    # Apply Filters
    if district:
        df = df[df["Район"].isin(district)]
    if property_type:
        df = df[df["Тип недвижимости"].isin(property_type)]
    if rooms:
        df = df[df["Количество комнат"].astype(str).isin(rooms)]
    if agent:
        df = df[df["Агент"].isin(agent)]
    if status:
        df = df[df["Статус"].isin(status)]
    if date_start:
        df = df[df["Дата сделки"] >= pd.to_datetime(date_start)]
    if date_end:
        df = df[df["Дата сделки"] <= pd.to_datetime(date_end)]

    total_records = len(df)
    
    if df.empty:
        return {
            "metrics": {
                "total_sales": 0,
                "deals_count": 0,
                "avg_sqm_price": 0,
                "avg_area": 0,
                "avg_days_on_market": 0,
                "active_deals": 0
            },
            "charts": {
                "dynamics": [],
                "districts": [],
                "property_types": [],
                "agents": []
            },
            "table": [],
            "filters": {
                "districts": available_districts,
                "property_types": available_types,
                "rooms": available_rooms,
                "agents": available_agents,
                "statuses": available_statuses,
                "date_min": min_date,
                "date_max": max_date
            }
        }

    # Calculations for sold properties (for key metrics)
    sold_df = df[df["Статус"] == "Продано"]
    in_progress_df = df[df["Статус"] == "В процессе"]

    total_sales = int(sold_df["Цена (руб)"].sum())
    deals_count = len(sold_df)
    active_deals = len(in_progress_df)
    
    # Calculate average price per sq.m
    if not sold_df.empty:
        # Avoid division by zero
        temp_df = sold_df[sold_df["Площадь (кв. м)"] > 0]
        avg_sqm_price = int((temp_df["Цена (руб)"] / temp_df["Площадь (кв. м)"]).mean())
        avg_days_on_market = round(sold_df["Срок экспозиции (дней)"].mean(), 1)
    else:
        avg_sqm_price = 0
        avg_days_on_market = 0

    avg_area = round(df["Площадь (кв. м)"].mean(), 1)

    # --- 1. Dynamics (Sales Volume & Avg Sqm Price by Month) ---
    df["Месяц"] = df["Дата сделки"].dt.to_period("M")
    sold_by_month = df[df["Статус"] == "Продано"].groupby("Месяц")
    
    dynamics_data = []
    # Fill in all months in the dataset range to ensure smooth charts
    all_months = pd.period_range(start=df["Дата сделки"].min(), end=df["Дата сделки"].max(), freq="M")
    
    for m in all_months:
        month_str = str(m)
        if m in sold_by_month.groups:
            month_df = sold_by_month.get_group(m)
            sales_val = int(month_df["Цена (руб)"].sum())
            sqm_val = int((month_df["Цена (руб)"] / month_df["Площадь (кв. м)"]).mean())
            cnt = len(month_df)
        else:
            sales_val = 0
            sqm_val = 0
            cnt = 0
        
        dynamics_data.append({
            "month": month_str,
            "sales": sales_val,
            "avg_sqm_price": sqm_val,
            "count": cnt
        })

    # --- 2. District Distribution ---
    # Total revenue and count by district (all statuses or only sold? let's do all volume but break down)
    district_grouped = df.groupby("Район")
    district_data = []
    for name, group in district_grouped:
        sold_group = group[group["Статус"] == "Продано"]
        district_data.append({
            "district": name,
            "total_volume": int(group["Цена (руб)"].sum()),
            "sold_volume": int(sold_group["Цена (руб)"].sum()),
            "total_deals": len(group),
            "sold_deals": len(sold_group)
        })
    # Sort districts by sold volume descending
    district_data = sorted(district_data, key=lambda x: x["sold_volume"], reverse=True)

    # --- 3. Property Type Breakdown ---
    type_grouped = df.groupby("Тип недвижимости")
    type_data = []
    for name, group in type_grouped:
        sold_group = group[group["Статус"] == "Продано"]
        type_data.append({
            "type": name,
            "volume": int(sold_group["Цена (руб)"].sum()),
            "count": len(sold_group)
        })

    # --- 4. Agent Leaderboard ---
    agent_grouped = df.groupby("Агент")
    agent_data = []
    for name, group in agent_grouped:
        sold_group = group[group["Статус"] == "Продано"]
        agent_data.append({
            "agent": name,
            "total_sales": int(sold_group["Цена (руб)"].sum()),
            "deals_count": len(sold_group),
            "avg_deal": int(sold_group["Цена (руб)"].mean()) if not sold_group.empty else 0,
            "avg_days": round(sold_group["Срок экспозиции (дней)"].mean(), 1) if not sold_group.empty else 0
        })
    agent_data = sorted(agent_data, key=lambda x: x["total_sales"], reverse=True)

    # --- Table Data (latest 50 deals for display) ---
    table_df = df.sort_values(by="Дата сделки", ascending=False).head(50)
    table_data = []
    for _, row in table_df.iterrows():
        table_data.append({
            "id": row["ID сделки"],
            "date": row["Дата сделки"].strftime("%Y-%m-%d"),
            "district": row["Район"],
            "type": row["Тип недвижимости"],
            "rooms": str(row["Количество комнат"]),
            "area": row["Площадь (кв. м)"],
            "price": int(row["Цена (руб)"]),
            "agent": row["Агент"],
            "status": row["Статус"],
            "days": int(row["Срок экспозиции (дней)"])
        })

    return {
        "metrics": {
            "total_sales": total_sales,
            "deals_count": deals_count,
            "avg_sqm_price": avg_sqm_price,
            "avg_area": avg_area,
            "avg_days_on_market": avg_days_on_market,
            "active_deals": active_deals
        },
        "charts": {
            "dynamics": dynamics_data,
            "districts": district_data,
            "property_types": type_data,
            "agents": agent_data
        },
        "table": table_data,
        "filters": {
            "districts": available_districts,
            "property_types": available_types,
            "rooms": available_rooms,
            "agents": available_agents,
            "statuses": available_statuses,
            "date_min": min_date,
            "date_max": max_date
        }
    }

@app.post("/api/upload")
async def upload_file(file: UploadFile = File(...)):
    if not file.filename.endswith((".xlsx", ".xls")):
        return JSONResponse({"error": "Разрешены только файлы Excel (.xlsx, .xls)"}, status_code=400)

    file_path = UPLOAD_DIR / f"uploaded_{int(datetime.now().timestamp())}_{file.filename}"
    
    try:
        content = await file.read()
        with open(file_path, "wb") as f:
            f.write(content)
        
        # Test read to verify spreadsheet structure
        df = pd.read_excel(file_path)
        required_cols = ["ID сделки", "Дата сделки", "Район", "Тип недвижимости", "Количество комнат", "Площадь (кв. м)", "Цена (руб)", "Агент", "Статус", "Срок экспозиции (дней)"]
        
        # Simple validation
        missing = []
        for col in required_cols:
            # Check direct or lowercase versions
            if col not in df.columns and col.lower() not in [c.lower() for c in df.columns]:
                missing.append(col)
        
        if len(missing) > 3: # Allow some missing but not complete structural mismatch
            os.remove(file_path)
            return JSONResponse({
                "error": f"Неверный формат Excel. Не найдены колонки: {', '.join(missing[:3])}..."
            }, status_code=400)
            
        set_active_filepath(file_path)
        return {"success": True, "message": "Файл успешно загружен и применен!"}
        
    except Exception as e:
        if file_path.exists():
            os.remove(file_path)
        return JSONResponse({"error": f"Ошибка при загрузке: {str(e)}"}, status_code=500)

@app.post("/api/reset")
async def reset_data():
    config_path = Path(ACTIVE_FILE_VAR)
    if config_path.exists():
        try:
            os.remove(config_path)
        except Exception:
            pass
    return {"success": True, "message": "Данные сброшены к исходному шаблону!"}

@app.get("/api/export")
async def export_data(
    district: list[str] = Query(None),
    property_type: list[str] = Query(None),
    rooms: list[str] = Query(None),
    agent: list[str] = Query(None),
    status: list[str] = Query(None),
    date_start: str = Query(None),
    date_end: str = Query(None)
):
    filepath = get_active_filepath()
    if not filepath.exists():
        return JSONResponse({"error": "Dataset not found"}, status_code=404)

    try:
        df = pd.read_excel(filepath)
        df["Дата сделки"] = pd.to_datetime(df["Дата сделки"])
        
        # Apply Filters
        if district:
            df = df[df["Район"].isin(district)]
        if property_type:
            df = df[df["Тип недвижимости"].isin(property_type)]
        if rooms:
            df = df[df["Количество комнат"].astype(str).isin(rooms)]
        if agent:
            df = df[df["Агент"].isin(agent)]
        if status:
            df = df[df["Статус"].isin(status)]
        if date_start:
            df = df[df["Дата сделки"] >= pd.to_datetime(date_start)]
        if date_end:
            df = df[df["Дата сделки"] <= pd.to_datetime(date_end)]

        # Convert back date column for export format
        df["Дата сделки"] = df["Дата сделки"].dt.strftime("%Y-%m-%d")

        temp_export = UPLOAD_DIR / f"export_{int(datetime.now().timestamp())}.xlsx"
        df.to_excel(temp_export, index=False)

        with open(temp_export, "rb") as f:
            file_bytes = f.read()

        # Delete temp file
        os.remove(temp_export)

        headers = {
            "Content-Disposition": f"attachment; filename=\"Filtered_Deals_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx\""
        }
        return Response(content=file_bytes, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", headers=headers)
    except Exception as e:
        return JSONResponse({"error": f"Failed to export data: {str(e)}"}, status_code=500)

if __name__ == "__main__":
    import uvicorn
    # Make sure sample data is generated on startup
    generate_sample_excel()
    uvicorn.run(app, host="127.0.0.1", port=8086)
