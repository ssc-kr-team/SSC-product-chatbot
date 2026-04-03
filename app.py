import os
import re
import shutil
from pathlib import Path
from typing import Any, Dict, List, Optional

import pandas as pd
from fastapi import FastAPI, HTTPException, UploadFile, File, Header
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
UPLOAD_DIR = DATA_DIR / "uploads"
DATA_DIR.mkdir(exist_ok=True)
UPLOAD_DIR.mkdir(exist_ok=True)

DATA_FILE = Path(os.getenv("PRODUCT_MASTER_FILE", str(DATA_DIR / "product_master.xlsx")))
SHEET_NAME = os.getenv("PRODUCT_MASTER_SHEET", "MASTER_DB")
ADMIN_TOKEN = os.getenv("ADMIN_TOKEN", "change-this-admin-token")
ALLOWED_ORIGINS = os.getenv("ALLOWED_ORIGINS", "*").split(",")

COLUMN_ALIASES = {
    "part_number": ["Part_Number", "품번", "PN", "Part No", "PartNo"],
    "manufacturer": ["Manufacturer", "제조사"],
    "brand": ["Brand", "브랜드"],
    "series": ["Series", "시리즈"],
    "status": ["Status", "상태"],
    "category": ["Category", "카테고리"],
    "application": ["Application", "적용분야", "용도", "적용"],
    "package": ["Package", "패키지"],
    "dimension_mm": ["Dimension_mm", "크기(mm)", "사이즈", "치수"],
    "cct_k": ["CCT_K", "CCT", "색온도", "색온도(K)"],
    "cri": ["CRI", "연색성"],
    "luminous_flux_lm": ["Luminous_Flux_lm", "광속", "광속(lm)"],
    "efficacy_lm_w": ["Efficacy_lm_W", "효율", "효율(lm/W)"],
    "forward_voltage_typ_v": ["Forward_Voltage_Typ_V", "Vf Typ", "순방향전압 Typ"],
    "forward_voltage_max_v": ["Forward_Voltage_Max_V", "Vf Max", "순방향전압 Max"],
    "test_current_ma": ["Test_Current_mA", "시험전류", "전류(mA)", "Test Current"],
    "power_w": ["Power_W", "전력", "전력(W)"],
    "beam_angle_deg": ["Beam_Angle_deg", "지향각", "빔각"],
    "macadam_step": ["Macadam_Step", "맥아덤", "맥아덤스텝"],
    "price_level": ["Price_Level", "가격수준", "가격"],
    "lead_time_weeks": ["Lead_Time_weeks", "납기", "납기(주)"],
    "moq": ["MOQ", "최소주문수량"],
    "replacement_for": ["Replacement_For", "대체대상", "대체품기준"],
    "competitor_brand": ["Competitor_Brand", "경쟁사", "경쟁브랜드"],
    "datasheet_file": ["Datasheet_File", "사양서파일", "데이터시트"],
    "remark": ["Remark", "비고"],
}

COMPARE_FIELDS = [
    "manufacturer", "brand", "series", "part_number", "status", "application", "package",
    "cct_k", "cri", "luminous_flux_lm", "efficacy_lm_w", "forward_voltage_typ_v",
    "forward_voltage_max_v", "test_current_ma", "power_w", "macadam_step",
    "price_level", "lead_time_weeks", "replacement_for", "remark",
]

DISPLAY_NAME = {
    "part_number": "품번", "manufacturer": "제조사", "brand": "브랜드", "series": "시리즈",
    "status": "상태", "category": "카테고리", "application": "적용분야", "package": "패키지",
    "dimension_mm": "크기(mm)", "cct_k": "CCT(K)", "cri": "CRI", "luminous_flux_lm": "광속(lm)",
    "efficacy_lm_w": "효율(lm/W)", "forward_voltage_typ_v": "Vf Typ(V)",
    "forward_voltage_max_v": "Vf Max(V)", "test_current_ma": "시험전류(mA)",
    "power_w": "전력(W)", "beam_angle_deg": "빔각(°)", "macadam_step": "맥아덤",
    "price_level": "가격수준", "lead_time_weeks": "납기(주)", "moq": "MOQ",
    "replacement_for": "대체대상", "competitor_brand": "경쟁브랜드",
    "datasheet_file": "사양서파일", "remark": "비고",
}

app = FastAPI(title="Operational Product Chatbot API", version="2.0.0")
app.add_middleware(
    CORSMiddleware,
    allow_origins=ALLOWED_ORIGINS if ALLOWED_ORIGINS != ["*"] else ["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

_df_cache: Optional[pd.DataFrame] = None

class QueryRequest(BaseModel):
    query: str

class RecommendationRequest(BaseModel):
    query: str
    top_k: int = 5

class CompareRequest(BaseModel):
    part_numbers: List[str]

def check_admin_token(x_admin_token: Optional[str]) -> None:
    if x_admin_token != ADMIN_TOKEN:
        raise HTTPException(status_code=401, detail="관리자 토큰이 올바르지 않습니다.")

def to_number(value: Any):
    if value is None or str(value).strip() == "":
        return None
    try:
        return float(str(value).replace(",", "").strip())
    except Exception:
        return None

def detect_column(df: pd.DataFrame, aliases: List[str]):
    for alias in aliases:
        if alias in df.columns:
            return alias
    return None

def standardize_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    result = pd.DataFrame()
    for std_col, aliases in COLUMN_ALIASES.items():
        src = detect_column(df, aliases)
        result[std_col] = df[src] if src else ""
    for col in [
        "cct_k", "cri", "luminous_flux_lm", "efficacy_lm_w",
        "forward_voltage_typ_v", "forward_voltage_max_v", "test_current_ma",
        "power_w", "beam_angle_deg", "macadam_step", "lead_time_weeks", "moq",
    ]:
        result[col] = result[col].apply(to_number)
    result = result[result["part_number"].astype(str).str.strip() != ""].reset_index(drop=True)
    return result

def validate_upload_dataframe(df: pd.DataFrame) -> Dict[str, Any]:
    std = standardize_dataframe(df)
    if std.empty:
        raise HTTPException(status_code=400, detail="업로드 파일에서 유효한 품번 데이터를 찾지 못했습니다.")
    return {"rows": len(std), "preview": std.head(3).where(pd.notnull(std), None).to_dict(orient="records")}

def load_raw_file(path: Path) -> pd.DataFrame:
    if path.suffix.lower() == ".csv":
        return pd.read_csv(path)
    return pd.read_excel(path, sheet_name=SHEET_NAME)

def load_df(force_reload: bool = False) -> pd.DataFrame:
    global _df_cache
    if _df_cache is not None and not force_reload:
        return _df_cache
    if not DATA_FILE.exists():
        raise FileNotFoundError(f"데이터 파일을 찾을 수 없습니다: {DATA_FILE}")
    raw = load_raw_file(DATA_FILE)
    _df_cache = standardize_dataframe(raw)
    return _df_cache

def extract_cct(query: str):
    m = re.search(r"(\d{4,5})\s*k", query.lower())
    return int(m.group(1)) if m else None

def extract_cri(query: str):
    m1 = re.search(r"cri\s*(\d{2})", query.lower())
    if m1:
        return int(m1.group(1))
    m2 = re.search(r"(\d{2})\s*이상", query.lower())
    return int(m2.group(1)) if m2 else None

def search_by_keyword(df: pd.DataFrame, query: str) -> pd.DataFrame:
    tokens = [t.strip() for t in re.split(r"\s+|,|\n|/", query) if t.strip()]
    if not tokens:
        return df.head(20)
    mask = pd.Series(False, index=df.index)
    for token in tokens:
        token_l = token.lower()
        token_mask = (
            df["part_number"].astype(str).str.lower().str.contains(token_l, na=False)
            | df["series"].astype(str).str.lower().str.contains(token_l, na=False)
            | df["brand"].astype(str).str.lower().str.contains(token_l, na=False)
            | df["manufacturer"].astype(str).str.lower().str.contains(token_l, na=False)
            | df["replacement_for"].astype(str).str.lower().str.contains(token_l, na=False)
        )
        mask = mask | token_mask
    return df[mask].head(20)

def filter_df(df: pd.DataFrame, query: str) -> pd.DataFrame:
    q = query.lower()
    result = df.copy()
    cct = extract_cct(query)
    cri = extract_cri(query)
    if cct:
        result = result[result["cct_k"] == cct]
    if cri:
        result = result[result["cri"] >= cri]
    if "실내용" in q:
        result = result[result["application"].astype(str).str.contains("실내용", na=False)]
    if "옥외용" in q:
        result = result[result["application"].astype(str).str.contains("옥외용", na=False)]
    if "3030" in q:
        result = result[result["package"].astype(str).str.contains("3030", na=False)]
    if "2835" in q:
        result = result[result["package"].astype(str).str.contains("2835", na=False)]
    if "양산" in q:
        result = result[result["status"].astype(str).str.contains("양산", na=False)]
    if result.empty:
        result = search_by_keyword(df, query)
    return result.head(20)

def price_score(level: str) -> int:
    level = str(level).strip()
    if level == "하":
        return 100
    if level == "중":
        return 70
    if level == "상":
        return 40
    return 50

def recommend_products(df: pd.DataFrame, query: str, top_k: int = 5) -> pd.DataFrame:
    q = query.lower()
    cct = extract_cct(query)
    cri = extract_cri(query)
    wants_indoor = "실내용" in q
    wants_outdoor = "옥외용" in q
    wants_eff = "고효율" in q
    wants_price = any(word in q for word in ["가격", "가성비", "저가"])
    replacement_target = "LM561C" if "lm561c" in q else None
    rows = []
    for _, r in df.iterrows():
        score = 0
        reasons: List[str] = []
        if cct and r["cct_k"] == cct:
            score += 25; reasons.append(f"CCT {cct}K 일치")
        if cri and pd.notna(r["cri"]) and r["cri"] >= cri:
            score += 20; reasons.append(f"CRI {cri} 이상")
        if wants_indoor and "실내용" in str(r["application"]):
            score += 15; reasons.append("실내용 적합")
        if wants_outdoor and "옥외용" in str(r["application"]):
            score += 15; reasons.append("옥외용 적합")
        if wants_eff and pd.notna(r["efficacy_lm_w"]):
            score += min(20, int(r["efficacy_lm_w"] / 10)); reasons.append("효율 반영")
        if wants_price:
            score += round(price_score(r["price_level"]) / 5); reasons.append("가격수준 반영")
        if replacement_target and replacement_target.lower() in str(r["replacement_for"]).lower():
            score += 30; reasons.append(f"{replacement_target} 대체 가능성")
        if pd.notna(r["lead_time_weeks"]):
            score += max(0, min(10, int((12 - r["lead_time_weeks"]) * 1.5)))
            if r["lead_time_weeks"] <= 6:
                reasons.append("납기 상대 우수")
        rows.append({**r.to_dict(), "recommendation_score": score, "recommendation_reason": reasons})
    return pd.DataFrame(rows).sort_values(by="recommendation_score", ascending=False).head(top_k)

def rows_to_records(df: pd.DataFrame) -> List[Dict[str, Any]]:
    return df.where(pd.notnull(df), None).to_dict(orient="records")

def compare_products(df: pd.DataFrame, part_numbers: List[str]) -> Dict[str, Any]:
    if len(part_numbers) != 2:
        raise ValueError("비교는 정확히 2개 품번이 필요합니다.")
    found = []
    for pn in part_numbers:
        match = df[df["part_number"].astype(str).str.lower() == pn.lower()]
        if match.empty:
            raise ValueError(f"품번을 찾을 수 없습니다: {pn}")
        found.append(match.iloc[0])
    a, b = found
    comparison_rows = []
    summary = []
    for field in COMPARE_FIELDS:
        comparison_rows.append({
            "field": field,
            "label": DISPLAY_NAME.get(field, field),
            a["part_number"]: a.get(field, None),
            b["part_number"]: b.get(field, None),
        })
    if pd.notna(a.get("efficacy_lm_w")) and pd.notna(b.get("efficacy_lm_w")):
        if a["efficacy_lm_w"] > b["efficacy_lm_w"]:
            summary.append(f"효율은 {a['part_number']}가 우위입니다.")
        elif a["efficacy_lm_w"] < b["efficacy_lm_w"]:
            summary.append(f"효율은 {b['part_number']}가 우위입니다.")
    if pd.notna(a.get("cri")) and pd.notna(b.get("cri")):
        if a["cri"] > b["cri"]:
            summary.append(f"연색성은 {a['part_number']}가 우위입니다.")
        elif a["cri"] < b["cri"]:
            summary.append(f"연색성은 {b['part_number']}가 우위입니다.")
    if str(a.get("application")) != str(b.get("application")):
        summary.append(f"적용분야는 {a['part_number']}={a.get('application')}, {b['part_number']}={b.get('application')} 입니다.")
    return {
        "products": [a.where(pd.notnull(a), None).to_dict(), b.where(pd.notnull(b), None).to_dict()],
        "comparison_table": comparison_rows,
        "summary": summary,
        "warning": "광속 및 효율은 서로 다른 Test Current 기준일 수 있으므로 단순 비교에 주의가 필요합니다.",
    }

def answer_from_query(df: pd.DataFrame, query: str) -> Dict[str, Any]:
    q = query.lower()
    if " vs " in q or "비교" in q:
        tokens = [t for t in re.split(r"vs|비교|,|\n", query, flags=re.IGNORECASE) if t.strip()]
        part_candidates = []
        for token in tokens:
            found = search_by_keyword(df, token).drop_duplicates(subset=["part_number"]).head(1)
            if not found.empty:
                part_candidates.append(found.iloc[0]["part_number"])
        if len(part_candidates) >= 2:
            return {"intent": "compare", **compare_products(df, part_candidates[:2])}
        return {"intent": "compare", "error": "비교할 2개 품번을 찾지 못했습니다."}
    if "추천" in q or "대체" in q:
        rec = recommend_products(df, query, top_k=5)
        return {"intent": "recommend", "items": rows_to_records(rec), "note": "추천점수는 CCT, CRI, 적용처, 효율, 가격수준, 납기를 기준으로 계산한 간이 점수입니다."}
    results = filter_df(df, query)
    return {"intent": "search", "items": rows_to_records(results), "count": len(results)}

@app.get("/health")
def health_check():
    df = load_df()
    return {"ok": True, "rows": len(df), "data_file": DATA_FILE.name}

@app.post("/reload")
def reload_data(x_admin_token: Optional[str] = Header(default=None)):
    check_admin_token(x_admin_token)
    df = load_df(force_reload=True)
    return {"ok": True, "rows": len(df), "message": "데이터를 다시 불러왔습니다."}

@app.post("/query")
def query_endpoint(req: QueryRequest):
    try:
        df = load_df()
        return answer_from_query(df, req.query)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"query 처리 오류: {e}")

@app.post("/search")
def search_endpoint(req: QueryRequest):
    try:
        df = load_df()
        result = filter_df(df, req.query)
        return {"items": rows_to_records(result), "count": len(result)}
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"search 처리 오류: {e}")

@app.post("/recommend")
def recommend_endpoint(req: RecommendationRequest):
    try:
        df = load_df()
        result = recommend_products(df, req.query, top_k=req.top_k)
        return {"items": rows_to_records(result), "count": len(result), "note": "추천점수는 CCT, CRI, 적용처, 효율, 가격수준, 납기를 기준으로 계산한 간이 점수입니다."}
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"recommend 처리 오류: {e}")

@app.post("/compare")
def compare_endpoint(req: CompareRequest):
    try:
        df = load_df()
        return compare_products(df, req.part_numbers)
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"compare 처리 오류: {e}")

@app.post("/admin/upload")
async def admin_upload(file: UploadFile = File(...), x_admin_token: Optional[str] = Header(default=None)):
    check_admin_token(x_admin_token)
    ext = Path(file.filename).suffix.lower()
    if ext not in [".xlsx", ".xls", ".csv"]:
        raise HTTPException(status_code=400, detail="xlsx, xls, csv 파일만 업로드 가능합니다.")
    temp_path = UPLOAD_DIR / file.filename
    with temp_path.open("wb") as f:
        shutil.copyfileobj(file.file, f)
    try:
        raw = load_raw_file(temp_path)
        validation = validate_upload_dataframe(raw)
        backup_path = DATA_FILE.with_suffix(DATA_FILE.suffix + ".bak")
        if DATA_FILE.exists():
            shutil.copy2(DATA_FILE, backup_path)
        shutil.copy2(temp_path, DATA_FILE)
        load_df(force_reload=True)
        return {"ok": True, "message": "업로드 및 반영 완료", "rows": validation["rows"], "preview": validation["preview"], "filename": file.filename}
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"업로드 처리 오류: {e}")
    finally:
        if temp_path.exists():
            temp_path.unlink(missing_ok=True)

@app.get("/admin/sample")
def download_sample():
    sample_path = DATA_DIR / "sample_product_master.csv"
    return FileResponse(sample_path, filename="sample_product_master.csv")

FRONTEND_DIR = BASE_DIR / "frontend"
app.mount("/app", StaticFiles(directory=FRONTEND_DIR, html=True), name="frontend")

if __name__ == "__main__":
    import uvicorn
    uvicorn.run("app:app", host="0.0.0.0", port=int(os.getenv("PORT", "8000")), reload=True)