from __future__ import annotations

import io
import html
import gzip
import hashlib
import hmac
import json
import math
import os
import time
import unicodedata
import zipfile
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from dataclasses import dataclass
from typing import Iterable
from zoneinfo import ZoneInfo

import numpy as np
import pandas as pd
import shapefile
import streamlit as st
import streamlit.components.v1 as components
from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from shapely.geometry import Point, shape as shapely_shape
from cloud_storage import (
    configured as cloud_storage_configured,
    database_configured,
    delete_analysis,
    download_persisted_source,
    load_persisted_analyses,
    missing_settings,
    persist_analysis,
    sha256,
)
SKLEARN_IMPORT_ERROR = ""
try:
    from sklearn.neighbors import LocalOutlierFactor
    from sklearn.preprocessing import RobustScaler
    from sklearn.linear_model import TheilSenRegressor
    LOF_AVAILABLE = True
except Exception as exc:
    LocalOutlierFactor = None
    RobustScaler = None
    TheilSenRegressor = None
    LOF_AVAILABLE = False
    SKLEARN_IMPORT_ERROR = f"{type(exc).__name__}: {exc}"

YEAR_RE = r"^\d{4}$"
CURRENT_YEAR = "2026"
DEFAULT_RADIUS_M = 300.0
MAX_DISTANCE_M = DEFAULT_RADIUS_M  # compatibilidade com análises antigas; o cálculo usa o raio informado.
LOF_THRESHOLD_PERCENTILE = 90.0
ATTENTION_MARGIN = 0.0
MIN_LOF_NEIGHBORS = 3
TWO_CYCLE_GRID_SIZE = 10
TWO_CYCLE_BUFFER_M = 150.0
TWO_CYCLE_PH_DELTA_THRESHOLD = 0.7
MIN_REGRESSION_CYCLES = 3
AUTH_USERNAME = "brenda"
AUTH_PASSWORD_SHA256 = "28f1a40fbf66bd178682110e4842f5d05b83fa0dc6819e7fa3a3246e157cd983"
AUTH_TTL_SECONDS = 5 * 60 * 60
PROCESS_EXECUTOR = ThreadPoolExecutor(max_workers=1, thread_name_prefix="outlieria-process")
# Posições físicas do Excel, em índice zero: A, B, G, H e S–W.
# Isso não significa ignorar um elemento cujo cabeçalho seja "S" (Enxofre).
IGNORED_EXCEL_COLUMN_INDICES = {0, 1, 6, 7, *range(18, 23)}
IGNORED_FROM_INDEX = 28  # AC, zero based
IGNORED_ELEMENTS = {"H+AL", "CTC EFETIVA", "CTC", "SB", "SA", "SK", "RELEVO", "SCA", "SMG", "CA/MG"}
ELEMENT_LABELS = {
    "PH": "pH",
    "SMP": "Índice SMP",
    "P": "Fósforo",
    "K": "Potássio",
    "MO": "Matéria orgânica",
    "AL": "Alumínio",
    "CA": "Cálcio",
    "MG": "Magnésio",
    "H+Al": "Hidrogênio + alumínio",
    "CTC Efetiva": "CTC efetiva",
    "CTC": "Capacidade de troca catiônica",
    "SB": "Soma de bases",
    "SA": "Saturação por alumínio",
    "ZN": "Zinco",
    "CU": "Cobre",
    "B": "Boro",
    "MN": "Manganês",
    "Argila": "Argila",
}
LOF_FEATURES = [
    "value", "regional_mean", "regional_median",
    "regional_std", "neighbor_count", "mean_distance_m",
    "nearest_distance_m", "difference_median", "z_score",
    "historical_percentile", "historical_distribution_shift",
    "current_cohort_shift",
]

@dataclass
class PolygonRecord:
    geometry: object
    area_ha: float
    producer_name: str = ""
    farm_name: str = ""
    field_name: str = ""


@dataclass
class IBGEMunicipality:
    geometry: object
    municipality: str
    state: str
    state_code: str
    bounds: tuple[float, float, float, float]


def haversine(lon1, lat1, lon2, lat2):
    r = 6_371_000.0
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp = math.radians(lat2 - lat1)
    dl = math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2 * r * math.asin(math.sqrt(a))


def haversine_vector(lon, lat, longitudes, latitudes):
    """Calcula várias distâncias Haversine sem apply linha a linha."""
    radius = 6_371_000.0
    p1 = np.radians(float(lat))
    p2 = np.radians(np.asarray(latitudes, dtype=float))
    dp = p2 - p1
    dl = np.radians(np.asarray(longitudes, dtype=float) - float(lon))
    a = np.sin(dp / 2) ** 2 + np.cos(p1) * np.cos(p2) * np.sin(dl / 2) ** 2
    return 2 * radius * np.arcsin(np.sqrt(np.clip(a, 0, 1)))


def validate_radius(value) -> float:
    """Converte e valida o raio informado antes de qualquer cálculo espacial."""
    try:
        radius = float(value)
    except (TypeError, ValueError):
        raise ValueError("Informe um raio numérico válido em metros.")
    if not math.isfinite(radius) or radius <= 0:
        raise ValueError("O raio deve ser um número positivo e finito, maior que zero.")
    if radius > 100_000:
        raise ValueError("Informe um raio de até 100.000 metros.")
    return radius


def polygon_area_ha(geometry):
    # SHP coordinates are assumed to be longitude/latitude (WGS84).
    minx, miny, maxx, maxy = geometry.bounds
    lat = (miny + maxy) / 2
    mx = 111_320 * math.cos(math.radians(lat))
    my = 111_320
    area_m2 = 0.0
    for ring in getattr(geometry, "geoms", [geometry]):
        coords = list(ring.exterior.coords) if hasattr(ring, "exterior") else list(ring.coords)
        for (x1, y1), (x2, y2) in zip(coords, coords[1:]):
            area_m2 += (x1 * mx) * (y2 * my) - (x2 * mx) * (y1 * my)
    return abs(area_m2) / 2 / 10_000


def read_polygons(shp_bytes: bytes) -> list[PolygonRecord]:
    archive = zipfile.ZipFile(io.BytesIO(shp_bytes)) if zipfile.is_zipfile(io.BytesIO(shp_bytes)) else None
    if archive:
        members = {name.lower(): name for name in archive.namelist() if not name.endswith("/")}
        shp_member = next((name for key, name in members.items() if key.endswith(".shp")), None)
        if not shp_member:
            raise ValueError("O ZIP não contém um arquivo .shp.")
        stem = shp_member[:-4].lower()
        reader = shapefile.Reader(
            shp=io.BytesIO(archive.read(shp_member)),
            shx=io.BytesIO(archive.read(members[stem + ".shx"])) if stem + ".shx" in members else None,
            dbf=io.BytesIO(archive.read(members[stem + ".dbf"])) if stem + ".dbf" in members else None,
        )
    else:
        reader = shapefile.Reader(shp=io.BytesIO(shp_bytes))
    shapes = reader.shapes()
    field_names: list[str] = []
    attribute_rows: list[list[object]] = []
    try:
        field_names = [shp_attribute_text(field[0]) for field in reader.fields[1:]]
        attribute_rows = reader.records()
    except (shapefile.ShapefileException, ValueError):
        # Um .shp isolado não possui a tabela DBF. A geometria continua útil;
        # os nomes serão obtidos do Excel ou exibidos como não informados.
        field_names = []
        attribute_rows = []
    field_keys = {normalise_header_key(name): name for name in field_names}
    producer_field = next((field_keys[key] for key in ("PRODUTOR", "PRODUCER") if key in field_keys), None)
    farm_field = next((field_keys[key] for key in ("FAZENDA", "FARM", "PROPERTY") if key in field_keys), None)
    # Para o gráfico, somente o atributo CAMPO do SHP é válido.
    field_field = field_keys.get("CAMPO")
    records = []
    for index, shp in enumerate(shapes):
        geometry = shapely_shape(shp.__geo_interface__)
        attributes = attribute_rows[index] if index < len(attribute_rows) else []
        attribute_map = dict(zip(field_names, attributes))
        producer = shp_attribute_text(attribute_map.get(producer_field)) if producer_field else ""
        farm = shp_attribute_text(attribute_map.get(farm_field)) if farm_field else ""
        field = shp_attribute_text(attribute_map.get(field_field)) if field_field else ""
        records.append(PolygonRecord(geometry, polygon_area_ha(geometry), producer, farm, field))
    if archive:
        archive.close()
    return records


def shp_source_names(polygons: list[PolygonRecord]) -> tuple[str, str]:
    """Obtém produtor e fazenda do primeiro atributo preenchido no SHP."""
    producer = next((item.producer_name for item in polygons if str(item.producer_name).strip()), "")
    farm = next((item.farm_name for item in polygons if str(item.farm_name).strip()), "")
    return str(producer).strip(), str(farm).strip()


@st.cache_resource(show_spinner=False)
def load_ibge_municipalities() -> list[IBGEMunicipality]:
    path = os.path.join(os.path.dirname(__file__), "data", "ibge", "ibge_municipios_2025.geojson.gz")
    if not os.path.exists(path):
        return []
    with gzip.open(path, "rt", encoding="utf-8") as source:
        collection = json.load(source)
    boundaries = []
    for feature in collection.get("features", []):
        geometry = shapely_shape(feature["geometry"])
        props = feature.get("properties", {})
        boundaries.append(IBGEMunicipality(
            geometry=geometry,
            municipality=str(props.get("NM_MUN") or "Não localizado"),
            state=str(props.get("NM_UF") or "Não localizado"),
            state_code=str(props.get("SIGLA_UF") or ""),
            bounds=geometry.bounds,
        ))
    return boundaries


def find_header_row(rows: list[list[object]]) -> int:
    for i, row in enumerate(rows[:12]):
        names = {normalise_header_key(x) for x in row}
        if names.intersection({"LONGITUDE", "LONG", "X"}) and names.intersection({"LATITUDE", "LAT", "Y"}):
            return i
    return 0


def normalise_columns(columns: Iterable[object]) -> list[str]:
    result = []
    for col in columns:
        text = str(col or "").strip()
        result.append(text if text else f"coluna_{len(result) + 1}")
    return result


def normalise_header_key(value: object) -> str:
    text = unicodedata.normalize("NFKD", str(value or "")).encode("ascii", "ignore").decode()
    return "".join(character for character in text.upper().strip() if character.isalnum())


def shp_attribute_text(value: object) -> str:
    """Converte atributos DBF sem descartar valores zero ou bytes."""
    if value is None:
        return ""
    if isinstance(value, bytes):
        # Nomes e valores DBF podem chegar como bytes quando o arquivo não
        # informa claramente a codificação. Latin-1 preserva os bytes sem
        # introduzir o caractere de substituição do UTF-8.
        try:
            value = value.decode("utf-8")
        except UnicodeDecodeError:
            value = value.decode("latin-1", errors="replace")
    text = str(value).replace("\x00", "").strip()
    return "" if text.lower() in {"", "none", "nan"} else text


def canonicalise_coordinate_columns(frame: pd.DataFrame) -> pd.DataFrame:
    """Aceita variações comuns de nomes sem alterar as demais colunas da planilha."""
    aliases = {
        "Longitude": {"LONGITUDE", "LONG", "X", "COORDENADAX", "LON"},
        "Latitude": {"LATITUDE", "LAT", "Y", "COORDENADAY"},
        "Profundidade": {"PROFUNDIDADE", "DEPTH", "CAMADA"},
    }
    rename = {}
    used = set()
    for column in frame.columns:
        key = normalise_header_key(column)
        for canonical, candidates in aliases.items():
            if key in candidates and canonical not in used:
                rename[column] = canonical
                used.add(canonical)
                break
    return frame.rename(columns=rename)


def parse_numeric_values(values: pd.Series) -> pd.Series:
    """Converte números Excel e textos com vírgula decimal."""
    numeric = pd.to_numeric(values, errors="coerce")
    missing = numeric.isna()
    if missing.any():
        text = values.astype(str).str.strip().str.replace("\u00a0", "", regex=False)
        text = text.str.replace(",", ".", regex=False).str.replace(r"[^0-9+\-.eE]", "", regex=True)
        numeric.loc[missing] = pd.to_numeric(text.loc[missing], errors="coerce")
    return numeric


def numeric_element_columns(frame: pd.DataFrame) -> list[str]:
    excluded = {"Registro", "Descrição antiga", "Fazenda", "Longitude", "Latitude", "Área/Lavoura", "Campo", "Pontos", "ID", "Profundidade"}
    elements = []
    for index, name in enumerate(frame.columns):
        normalized_name = str(name).strip().upper()
        if str(name).startswith("__") or index in IGNORED_EXCEL_COLUMN_INDICES or index >= IGNORED_FROM_INDEX or name in excluded or normalized_name in {normalise_header_key(item) for item in excluded} or is_ignored_element(name):
            continue
        numeric = pd.to_numeric(frame[name], errors="coerce")
        if numeric.notna().any():
            elements.append(name.strip())
    return elements


def parse_workbook(data: bytes, polygons: list[PolygonRecord], client_override: str, farm_override: str):
    workbook = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    detected_client = "Cliente não identificado"
    detected_farm = ""
    if "Resumo de Amostragem" in workbook.sheetnames:
        title = str(workbook["Resumo de Amostragem"].cell(1, 1).value or "")
        if " - " in title:
            detected_client, detected_farm = [part.strip() for part in title.split(" - ", 1)]
    annual = [name for name in workbook.sheetnames if str(name).isdigit() and len(str(name)) == 4]
    frames: dict[str, pd.DataFrame] = {}
    for year in annual:
        rows = [list(row) for row in workbook[year].iter_rows(values_only=True)]
        header = find_header_row(rows)
        if header >= len(rows):
            continue
        columns = normalise_columns(rows[header])
        frame = pd.DataFrame(rows[header + 1 :], columns=columns)
        frame = canonicalise_coordinate_columns(frame)
        frame = frame.dropna(how="all")
        frame["__year"] = str(year)
        frame["__excel_row"] = np.arange(header + 2, header + 2 + len(frame))
        frame["__header_row"] = header
        frame["__sheet"] = str(year)
        frames[str(year)] = frame
    if not frames:
        raise ValueError("Nenhuma aba anual YYYY foi encontrada.")
    elements = numeric_element_columns(next(iter(frames.values())))
    all_rows = []
    coordinate_rows = 0
    valid_coordinate_rows = 0
    coordinate_examples = []
    for year, frame in frames.items():
        required = {"Longitude", "Latitude", "Profundidade"}
        if not required.issubset(frame.columns):
            continue
        frame["Longitude"] = parse_numeric_values(frame["Longitude"])
        frame["Latitude"] = parse_numeric_values(frame["Latitude"])
        frame = frame.dropna(subset=["Longitude", "Latitude"])
        coordinate_rows += len(frame)
        for _, row in frame.iterrows():
            longitude = float(row["Longitude"])
            latitude = float(row["Latitude"])
            if not (-180 <= longitude <= 180 and -90 <= latitude <= 90):
                continue
            valid_coordinate_rows += 1
            point = Point(longitude, latitude)
            polygon_index = next((i for i, p in enumerate(polygons) if p.geometry.contains(point) or p.geometry.touches(point)), -1)
            if polygon_index < 0 and -90 <= longitude <= 90 and -180 <= latitude <= 180:
                swapped_point = Point(latitude, longitude)
                swapped_index = next((i for i, p in enumerate(polygons) if p.geometry.contains(swapped_point) or p.geometry.touches(swapped_point)), -1)
                if swapped_index >= 0:
                    longitude, latitude, point, polygon_index = latitude, longitude, swapped_point, swapped_index
            if polygon_index < 0:
                if len(coordinate_examples) < 3:
                    coordinate_examples.append(f"{longitude:.6f}, {latitude:.6f}")
                continue
            campo_column = next((column for column in row.index if normalise_header_key(column) == "CAMPO"), None)
            area_column = next((column for column in row.index if normalise_header_key(column) in {"AREALAVOURA", "LAVOURA", "AREA"}), None)
            crop = str(row.get(campo_column) if campo_column else row.get(area_column) if area_column else "Lavoura não identificada")
            if not crop or crop == "nan":
                crop = "Lavoura não identificada"
            # Mantém no processamento somente os elementos válidos. As colunas
            # S–W e AC em diante continuam existindo apenas no arquivo original.
            analysis_raw = {element: row.get(element) for element in elements}
            all_rows.append({
                "year": year, "source_row": int(row["__excel_row"]), "sheet": year,
                "point_id": str(row.get("ID") or ""), "client": client_override or detected_client,
                "farm": farm_override or str(row.get("Fazenda") or detected_farm or "Fazenda não identificada"),
                "crop": crop, "depth": str(row.get("Profundidade") or "Não informado"),
                "longitude": longitude, "latitude": latitude,
                "polygon_index": polygon_index, "raw": analysis_raw,
            })
    if not all_rows:
        if coordinate_rows == 0:
            raise ValueError("Nenhuma coordenada numérica foi encontrada. Verifique os cabeçalhos Longitude/Latitude e se os valores usam vírgula ou ponto decimal.")
        bounds = ", ".join(f"{value:.6f}" for value in polygons[0].geometry.bounds) if polygons else "SHP vazio"
        examples = "; ".join(coordinate_examples) or "sem exemplos válidos"
        raise ValueError(
            f"Nenhum ponto com coordenadas foi encontrado dentro do SHP. A planilha tem {valid_coordinate_rows} coordenadas válidas, mas 0 ficaram dentro do limite. "
            f"Exemplos fora: {examples}. Faixa do primeiro polígono SHP (minX, minY, maxX, maxY): {bounds}. "
            "Confirme que planilha e SHP usam o mesmo sistema de coordenadas, que o SHP corresponde à mesma fazenda e que o limite está em longitude/latitude WGS84."
        )
    sample = pd.DataFrame(all_rows)
    for element in elements:
        sample[element] = pd.to_numeric(sample["raw"].map(lambda x: x.get(element)), errors="coerce")
    return sample, elements, frames


def classify(sample: pd.DataFrame, elements: list[str], radius_m: float = MAX_DISTANCE_M) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Cria a matriz de candidatos 2026; a classificação vem de LOF + regressão."""
    current = sample[sample.year == CURRENT_YEAR].copy()
    results, evidence, attention = [], [], []
    for idx, row in current.iterrows():
        for element in elements:
            # Segurança adicional: mesmo que uma planilha ou sessão antiga
            # carregue uma dessas colunas, ela nunca entra nos resultados.
            if is_ignored_element(element):
                continue
            value = row.get(element)
            if pd.isna(value):
                continue
            result = {**row.to_dict(), "sample_index": idx, "element": element, "value": float(value), "status": "normal", "direction": ""}
            results.append(result)
    return pd.DataFrame(results), pd.DataFrame(evidence), pd.DataFrame(attention)


def cycle_rule_mode(cycle_current: int) -> tuple[str, list[str]]:
    """Define a faixa e a sequência de regras a partir do ciclo informado."""
    if cycle_current <= 1:
        return "1 ciclo", ["pH/SMP", "Ca/Mg", "quartis regionais"]
    if cycle_current == 2:
        return "2 ciclos", ["pH/SMP", "Ca/Mg", "grade espacial 10×10", "buffer adaptativo"]
    return "a partir de 3 ciclos", ["pH/SMP", "grade espacial 10×10", "buffer adaptativo", "LOF", "regressão"]


def analysis_cycle_current(analysis: dict[str, object]) -> int:
    """Obtém o ciclo informado no upload, inclusive em análises persistidas."""
    candidate = analysis.get("cycle_current")
    if candidate is None:
        result = analysis.get("result")
        if isinstance(result, pd.DataFrame) and "cycle_current" in result.columns:
            values = pd.to_numeric(result["cycle_current"], errors="coerce").dropna()
            if not values.empty:
                candidate = values.iloc[0]
    try:
        return max(1, int(candidate))
    except (TypeError, ValueError):
        return 1


def cycle_rule_card(cycle_current: int, radius_m: float) -> dict[str, str]:
    """Monta o texto curto e o detalhe da regra do ciclo salvo com a análise."""
    cycle_current = max(1, int(cycle_current))
    mode, sequence = cycle_rule_mode(cycle_current)
    cycle_label = f"{cycle_current}º ciclo" if cycle_current > 1 else "1º ciclo"
    sequence_label = " + ".join(sequence)
    if cycle_current == 1:
        detail = (
            f"<div class='cycle-rule-popover'><div class='section-kicker'>regras do ciclo informado</div>"
            f"<h4>{cycle_label} · {mode}</h4>"
            f"<p><strong>Ativas:</strong> pH/SMP, Ca/Mg e quartis regionais.</p>"
            f"<ul><li><strong>pH/SMP:</strong> validação química de pH acima do SMP.</li>"
            f"<li><strong>Ca/Mg:</strong> sinaliza Ca ≤ Mg no mesmo ponto.</li>"
            f"<li><strong>Quartis:</strong> valor fora de Q1 − 1,5×IQR ou Q3 + 1,5×IQR na região do raio.</li></ul>"
            f"<p class='mono'>LOF e regressão ficam reservados para a partir do 3º ciclo · raio configurado: {float(radius_m):g} m.</p></div>"
        )
    elif cycle_current == 2:
        detail = (
            f"<div class='cycle-rule-popover'><div class='section-kicker'>regras do ciclo informado</div>"
            f"<h4>{cycle_label} · {mode}</h4>"
            f"<p><strong>Ativas:</strong> pH/SMP, Ca/Mg e comparação por grade entre ciclos.</p>"
            f"<ul><li><strong>Grade:</strong> limite do SHP dividido em 10×10 células.</li>"
            f"<li><strong>Buffers:</strong> distância típica entre pontos (mediana do vizinho mais próximo); nas sobreposições é escolhido um único ponto histórico mais próximo.</li>"
            f"<li><strong>Outlier:</strong> diferença absoluta de pH maior que 0,7 entre o ponto atual e seu correspondente histórico.</li></ul>"
            f"<p class='mono'>Comparação célula a célula · buffer adaptativo limitado ao raio configurado · limite: ±0,7 pH.</p></div>"
        )
    else:
        detail = (
            f"<div class='cycle-rule-popover'><div class='section-kicker'>regras do ciclo informado</div>"
            f"<h4>{cycle_label} · {mode}</h4>"
            f"<p><strong>Ativas:</strong> pH/SMP, grade 10×10 com buffer adaptativo, LOF espacial e regressão temporal espacial.</p>"
            f"<ul><li><strong>Grade:</strong> limite do SHP dividido em 10×10 células; o pH histórico é localizado pelo ponto mais próximo.</li>"
            f"<li><strong>Buffer:</strong> calculado pela mediana da distância entre vizinhos mais próximos, limitado ao raio configurado.</li>"
            f"<li><strong>LOF:</strong> mínimo de {MIN_LOF_NEIGHBORS} vizinhos, por elemento e profundidade.</li>"
            f"<li><strong>Regressão:</strong> mínimo de {MIN_REGRESSION_CYCLES} ciclos relacionados pela coordenada.</li>"
            f"<li><strong>pH/SMP:</strong> validação química independente de pH acima do SMP.</li></ul>"
            f"<p class='mono'>Raio espacial configurado: {float(radius_m):g} m · sequência: {sequence_label}.</p></div>"
        )
    return {
        "label": cycle_label,
        "summary": sequence_label,
        "details": detail,
    }


def cycle_rule_context(analyses: list[dict[str, object]], result: pd.DataFrame, fallback_radius: float) -> dict[str, str]:
    """Retorna o resumo da análise selecionada, sem usar uma regra fixa na UI."""
    source = analyses[-1] if analyses else {"result": result, "radius_m": fallback_radius}
    return cycle_rule_card(
        analysis_cycle_current(source),
        float(source.get("radius_m") or fallback_radius),
    )


def apply_ca_mg_rule(result: pd.DataFrame) -> pd.DataFrame:
    """Sinaliza o resultado de Ca quando Ca não é maior que Mg no mesmo ponto."""
    frame = result.copy()
    frame["ca_mg_status"] = ""
    if frame.empty or "element" not in frame.columns or "sample_index" not in frame.columns:
        return frame
    keys = frame["element"].astype(str).str.strip().str.upper()
    calcium = pd.to_numeric(frame.loc[keys == "CA"].set_index("sample_index")["value"], errors="coerce")
    magnesium = pd.to_numeric(frame.loc[keys == "MG"].set_index("sample_index")["value"], errors="coerce")
    for point_index in sorted(set(calcium.index) & set(magnesium.index)):
        ca_value = calcium.loc[point_index]
        mg_value = magnesium.loc[point_index]
        if pd.notna(ca_value) and pd.notna(mg_value) and ca_value <= mg_value:
            frame.loc[(frame["sample_index"] == point_index) & (keys == "CA"), "ca_mg_status"] = "outlier: Ca <= Mg"
    return frame


def apply_quartile_values_rule(result: pd.DataFrame, radius_m: float, multiplier: float = 1.5) -> pd.DataFrame:
    """Aponta outliers pelo IQR dos vizinhos do mesmo elemento/profundidade."""
    frame = result.copy()
    frame["extreme_status"] = ""
    if frame.empty or "element" not in frame.columns:
        return frame
    if "depth" not in frame.columns:
        frame["depth"] = ""
    for index, target in frame.iterrows():
        candidates = frame[
            (frame["element"].astype(str) == str(target.get("element", "")))
            & (frame["depth"].astype(str) == str(target.get("depth", "")))
        ].copy()
        if {"longitude", "latitude"}.issubset(candidates.columns) and pd.notna(target.get("longitude")) and pd.notna(target.get("latitude")):
            distances = haversine_vector(
                float(target["longitude"]), float(target["latitude"]),
                candidates["longitude"].to_numpy(dtype=float), candidates["latitude"].to_numpy(dtype=float),
            )
            candidates = candidates.loc[distances <= float(radius_m)]
        values = pd.to_numeric(candidates.get("value", pd.Series(dtype=float)), errors="coerce").dropna()
        if len(values) < 4:
            continue
        q1, q3 = float(values.quantile(0.25)), float(values.quantile(0.75))
        iqr = q3 - q1
        value = pd.to_numeric(pd.Series([target.get("value")]), errors="coerce").iloc[0]
        if pd.isna(value):
            continue
        low, high = q1 - multiplier * iqr, q3 + multiplier * iqr
        if value < low or value > high:
            frame.at[index, "extreme_status"] = f"quartil: fora de [{low:g}, {high:g}] na região de {float(radius_m):g} m"
    return frame


def _grid_centers(geometry: object, size: int = TWO_CYCLE_GRID_SIZE) -> np.ndarray:
    """Cria os centros da grade regular dentro do limite do polígono."""
    minx, miny, maxx, maxy = geometry.bounds
    if minx == maxx or miny == maxy:
        return np.empty((0, 2), dtype=float)
    xs = np.linspace(minx, maxx, size)
    ys = np.linspace(miny, maxy, size)
    centers = [(x, y) for y in ys for x in xs if geometry.contains(Point(x, y)) or geometry.touches(Point(x, y))]
    return np.asarray(centers, dtype=float)


def _buffer_grid_values(points: pd.DataFrame, centers: np.ndarray, element: str = "PH") -> np.ndarray:
    """Propaga o valor de um único ponto mais próximo para cada célula."""
    values = np.full(len(centers), np.nan, dtype=float)
    if points.empty or len(centers) == 0:
        return values
    points = points.dropna(subset=["longitude", "latitude", "value_numeric"])
    if points.empty:
        return values
    for position, center in enumerate(centers):
        distances = haversine_vector(
            float(center[0]), float(center[1]),
            points["longitude"].to_numpy(dtype=float), points["latitude"].to_numpy(dtype=float),
        )
        eligible = np.flatnonzero(distances <= points.attrs.get("buffer_m", TWO_CYCLE_BUFFER_M))
        if len(eligible):
            nearest = eligible[int(np.argmin(distances[eligible]))]
            values[position] = float(points.iloc[nearest]["value_numeric"])
    return values


def _adaptive_buffer_m(points: pd.DataFrame, fallback_m: float) -> float:
    """Calcula o buffer pela distância típica entre pontos válidos.

    Usa a mediana da distância do vizinho mais próximo, limitada ao raio
    configurado. Com um único ponto não existe distância observável; nesse
    caso, o raio informado pelo usuário é o fallback explícito.
    """
    fallback = validate_radius(fallback_m)
    if points is None or points.empty or not {"longitude", "latitude"}.issubset(points.columns):
        return fallback
    coordinates = points[["longitude", "latitude"]].copy()
    coordinates["longitude"] = pd.to_numeric(coordinates["longitude"], errors="coerce")
    coordinates["latitude"] = pd.to_numeric(coordinates["latitude"], errors="coerce")
    coordinates = coordinates.dropna().drop_duplicates()
    if len(coordinates) < 2:
        return fallback
    values = coordinates.to_numpy(dtype=float)
    nearest_distances = []
    for position, coordinate in enumerate(values):
        distances = haversine_vector(coordinate[0], coordinate[1], values[:, 0], values[:, 1])
        distances[position] = np.inf
        nearest_distances.append(float(np.min(distances)))
    typical_distance = float(np.nanmedian(nearest_distances))
    if not math.isfinite(typical_distance) or typical_distance <= 0:
        return fallback
    return min(fallback, typical_distance)


def _buffer_value_at_point(points: pd.DataFrame, longitude: float, latitude: float, buffer_m: float | None = None) -> float:
    """Retorna um único valor histórico correspondente ao ponto-alvo.

    A grade/buffer localiza candidatos, mas não mistura valores. Primeiro é
    priorizado o ponto praticamente coincidente; caso não exista, escolhe-se o
    candidato mais próximo dentro de 150 m.
    """
    if points.empty:
        return float("nan")
    distances = haversine_vector(
        longitude, latitude,
        points["longitude"].to_numpy(dtype=float), points["latitude"].to_numpy(dtype=float),
    )
    eligible = np.flatnonzero(distances <= float(buffer_m if buffer_m is not None else TWO_CYCLE_BUFFER_M))
    if len(eligible) == 0:
        return float("nan")
    nearest = eligible[int(np.argmin(distances[eligible]))]
    return float(points.iloc[nearest]["value_numeric"])


def apply_two_cycle_spatial_rule(
    result: pd.DataFrame,
    sample: pd.DataFrame,
    radius_m: float,
    polygons: list[PolygonRecord] | None = None,
) -> pd.DataFrame:
    """Compara pH entre o ciclo atual e o histórico usando a grade 10×10.

    A grade organiza o espaço e o buffer é calculado pela distância típica
    entre os pontos válidos, sem misturar valores. O valor atual é o próprio
    ponto e o histórico é o ponto mais próximo na mesma posição.
    Diferença absoluta superior a 0,7 sinaliza o ponto.
    """
    frame = result.copy()
    frame["cycle_change_status"] = ""
    frame["cycle_delta"] = np.nan
    frame["cycle_grid_current"] = np.nan
    frame["cycle_grid_reference"] = np.nan
    frame["cycle_reference_value"] = np.nan
    frame["cycle_buffer_m"] = np.nan
    if frame.empty or sample is None or sample.empty:
        return frame
    historical = sample[sample["year"].astype(str) != CURRENT_YEAR].copy()
    if historical.empty or not {"year", "depth", "longitude", "latitude"}.issubset(historical.columns):
        return frame
    if polygons is None:
        polygons = []
    grid_cache: dict[tuple[object, str, str, int, str, float], tuple[np.ndarray, np.ndarray]] = {}

    def surface(points: pd.DataFrame, geometry: object, key: tuple[object, str, str, int, str, float], buffer_m: float):
        if key not in grid_cache:
            centers = _grid_centers(geometry)
            points = points.copy()
            points.attrs["buffer_m"] = buffer_m
            grid_cache[key] = (centers, _buffer_grid_values(points, centers))
        return grid_cache[key]

    for index, target in frame.iterrows():
        element = str(target.get("element", ""))
        if element.upper() != "PH" or "PH" not in historical.columns or pd.isna(target.get("longitude")) or pd.isna(target.get("latitude")):
            continue
        target_crop = str(target.get("crop", "")).strip()
        crop_historical = historical
        if "crop" in historical.columns and target_crop and target_crop != "nan":
            same_crop = historical[historical["crop"].astype(str).str.strip() == target_crop]
            # Nunca comparar com outra lavoura: se não há ciclo anterior da
            # mesma lavoura, o ponto fica sem referência temporal.
            if same_crop.empty:
                continue
            crop_historical = same_crop
        previous_year = crop_historical["year"].astype(int).max()
        historical_target = crop_historical[crop_historical["year"].astype(int) == previous_year].copy()
        depth = str(target.get("depth", ""))
        polygon_index = target.get("polygon_index", -1)
        try:
            polygon_index = int(polygon_index)
        except (TypeError, ValueError):
            polygon_index = -1
        if polygon_index < 0 or polygon_index >= len(polygons):
            continue
        geometry = polygons[polygon_index].geometry
        current_points = frame[
            (frame["element"].astype(str).str.upper() == "PH")
            & (frame.get("crop", pd.Series("", index=frame.index)).astype(str).str.strip() == target_crop)
            & (frame.get("depth", pd.Series("", index=frame.index)).astype(str) == depth)
            & (pd.to_numeric(frame.get("polygon_index", pd.Series(-1, index=frame.index)), errors="coerce") == polygon_index)
        ].copy()
        current_points["value_numeric"] = pd.to_numeric(current_points["value"], errors="coerce")
        historical_target = historical_target[
            (historical_target["depth"].astype(str) == depth)
            & (pd.to_numeric(historical_target.get("polygon_index", pd.Series(-1, index=historical_target.index)), errors="coerce") == polygon_index)
        ].copy()
        historical_target["value_numeric"] = pd.to_numeric(historical_target["PH"], errors="coerce")
        historical_target = historical_target.dropna(subset=["value_numeric", "longitude", "latitude"])
        if current_points.empty or historical_target.empty:
            continue
        buffer_m = _adaptive_buffer_m(
            pd.concat([current_points[["longitude", "latitude"]], historical_target[["longitude", "latitude"]]], ignore_index=True),
            radius_m,
        )
        frame.at[index, "cycle_buffer_m"] = buffer_m
        cache_key = (polygon_index, target_crop, depth, previous_year, "PH", round(buffer_m, 6))
        centers_current, values_current = surface(
            current_points,
            geometry,
            (polygon_index, target_crop, depth, int(CURRENT_YEAR), "PH", round(buffer_m, 6)),
            buffer_m,
        )
        centers_previous, values_previous = surface(historical_target, geometry, cache_key, buffer_m)
        if len(centers_current) == 0 or len(centers_previous) == 0:
            continue
        target_longitude = float(target["longitude"])
        target_latitude = float(target["latitude"])
        nearest = int(np.argmin(haversine_vector(target_longitude, target_latitude, centers_current[:, 0], centers_current[:, 1])))
        # The current value is never averaged: it is exactly the value of the
        # current point. The historical value is one point only, selected by
        # nearest distance inside the adaptive buffer.
        current_grid_value = float(pd.to_numeric(pd.Series([target.get("value")]), errors="coerce").iloc[0])
        previous_grid_value = _buffer_value_at_point(historical_target, target_longitude, target_latitude, buffer_m)
        if pd.isna(current_grid_value) or pd.isna(previous_grid_value):
            continue
        delta = float(current_grid_value - previous_grid_value)
        frame.at[index, "cycle_delta"] = delta
        frame.at[index, "cycle_grid_current"] = float(current_grid_value)
        frame.at[index, "cycle_grid_reference"] = float(previous_grid_value)
        frame.at[index, "cycle_reference_value"] = float(previous_grid_value)
        if abs(delta) > TWO_CYCLE_PH_DELTA_THRESHOLD:
            frame.at[index, "cycle_change_status"] = f"pH na grade: {current_grid_value:.2f} − {previous_grid_value:.2f} = {delta:+.2f}; limite ±0,7"
    return frame


def apply_cycle_rules(result: pd.DataFrame, cycle_current: int, radius_m: float = MAX_DISTANCE_M, reference_sample: pd.DataFrame | None = None, polygons: list[PolygonRecord] | None = None) -> pd.DataFrame:
    """Aplica regras de Ca/Mg, pH/SMP e a regra adequada ao número de ciclos."""
    frame = result.copy()
    mode, _ = cycle_rule_mode(cycle_current)
    frame["cycle_current"] = int(cycle_current)
    frame["cycle_rule_mode"] = mode
    frame["rule_status"] = ""
    # pH>SMP é uma validação química independente e permanece ativa também
    # para clientes com mais de dois ciclos, antes do LOF/regressão.
    frame = apply_ph_smp_validation(frame)
    frame["cycle_buffer_m"] = np.nan
    frame["extreme_status"] = ""
    if cycle_current <= 2:
        frame = apply_ca_mg_rule(frame)
        if cycle_current == 2 and reference_sample is not None:
            frame = apply_two_cycle_spatial_rule(frame, reference_sample, radius_m, polygons=polygons)
        else:
            frame = apply_quartile_values_rule(frame, radius_m)
        ca_alert = frame["ca_mg_status"].astype(str).ne("")
        change_alert = frame.get("cycle_change_status", pd.Series("", index=frame.index)).astype(str).ne("")
        extreme_alert = frame["extreme_status"].astype(str).ne("")
        ph_smp_alert = frame.get("ph_smp_status", pd.Series("", index=frame.index)).astype(str).eq("anomalia: pH > SMP")
        frame.loc[ca_alert | extreme_alert | change_alert | ph_smp_alert, "rule_status"] = "outlier"
    else:
        frame["ca_mg_status"] = "não aplicado: ciclo atual a partir do 3º"
        frame["extreme_status"] = "não aplicado: ciclo atual a partir do 3º"
        if reference_sample is not None:
            frame = apply_two_cycle_spatial_rule(frame, reference_sample, radius_m, polygons=polygons)
        change_alert = frame.get("cycle_change_status", pd.Series("", index=frame.index)).astype(str).ne("")
        ph_smp_alert = frame.get("ph_smp_status", pd.Series("", index=frame.index)).astype(str).eq("anomalia: pH > SMP")
        frame.loc[change_alert & ~ph_smp_alert, "rule_status"] = "outlier"
    return frame


def eligible_lof_neighbors(target: pd.Series, reference: pd.DataFrame, element: str, radius_m: float, exclude_index=None, farm_wide: bool = False) -> pd.DataFrame:
    candidates = reference[reference["depth"].astype(str) == str(target["depth"])].copy()
    if not farm_wide:
        candidates = candidates[candidates["crop"].astype(str) == str(target["crop"])].copy()
    if exclude_index is not None:
        candidates = candidates[candidates.index != exclude_index]
    if candidates.empty:
        return candidates
    candidates["distance_m"] = haversine_vector(
        float(target["longitude"]), float(target["latitude"]), candidates["longitude"].to_numpy(), candidates["latitude"].to_numpy()
    )
    candidates = candidates[candidates["distance_m"] <= radius_m].copy()
    candidates[element] = pd.to_numeric(candidates[element], errors="coerce")
    return candidates.dropna(subset=[element])


def build_lof_features(
    target: pd.Series,
    reference: pd.DataFrame,
    element: str,
    radius_m: float,
    exclude_index=None,
    minimum_neighbors: int = MIN_LOF_NEIGHBORS,
    cohort_values=None,
    historical_distribution_values=None,
    farm_wide: bool = False,
):
    """Monta o vetor regional de um ponto usando apenas seu histórico local."""
    neighbors = eligible_lof_neighbors(target, reference, element, radius_m, exclude_index, farm_wide=farm_wide)
    values = neighbors[element]
    value = pd.to_numeric(pd.Series([target[element]]), errors="coerce").iloc[0]
    if pd.isna(value) or len(values) < minimum_neighbors:
        return None
    mean = values.mean()
    median = values.median()
    std = values.std(ddof=0)
    percentile = float((values <= value).mean())
    # A distribuição histórica local é a referência principal.  O segundo
    # componente é calculado sobre o lote de 2026, mas nunca usa os valores de
    # 2026 para treinar o modelo: ele mede uma mudança coletiva da região.
    distribution = pd.to_numeric(pd.Series(
        historical_distribution_values if historical_distribution_values is not None else values.tolist()
    ), errors="coerce").dropna()
    distribution_median = float(distribution.median()) if not distribution.empty else float(median)
    distribution_mad = float(np.median(np.abs(distribution - distribution_median))) if not distribution.empty else 0.0
    distribution_scale = max(1.4826 * distribution_mad, float(distribution.std(ddof=0)) if len(distribution) > 1 else 0.0, 1e-6)
    historical_shift = abs(float(value) - distribution_median) / distribution_scale
    cohort_shift = 0.0
    if cohort_values is not None:
        cohort = pd.to_numeric(pd.Series(cohort_values), errors="coerce").dropna()
        if not cohort.empty:
            cohort_shift = abs(float(cohort.median()) - distribution_median) / distribution_scale
    return {
        "value": float(value),
        "regional_mean": float(mean),
        "regional_median": float(median),
        "regional_std": float(std),
        "neighbor_count": int(len(values)),
        "mean_distance_m": float(neighbors["distance_m"].mean()),
        "nearest_distance_m": float(neighbors["distance_m"].min()),
        "difference_median": float(value - median),
        "z_score": float((value - mean) / std) if std > 0 else 0.0,
        "historical_percentile": percentile,
        "historical_distribution_shift": float(historical_shift),
        "current_cohort_shift": float(cohort_shift),
    }


def train_lof_group(historical: pd.DataFrame, element: str, radius_m: float, minimum_neighbors: int = MIN_LOF_NEIGHBORS, farm_wide: bool = False):
    feature_rows = []
    for index, target in historical.iterrows():
        features = build_lof_features(target, historical, element, radius_m, exclude_index=index, minimum_neighbors=minimum_neighbors, farm_wide=farm_wide)
        if features is not None:
            features["sample_index"] = index
            feature_rows.append(features)
    feature_frame = pd.DataFrame(feature_rows)
    if len(feature_frame) < minimum_neighbors + 1:
        return None
    matrix = feature_frame[LOF_FEATURES].replace([np.inf, -np.inf], np.nan).dropna()
    if len(matrix) < minimum_neighbors + 1:
        return None
    scaler = RobustScaler()
    scaled_matrix = scaler.fit_transform(matrix)
    n_neighbors = min(20, len(matrix) - 1)
    if n_neighbors < minimum_neighbors:
        return None
    model = LocalOutlierFactor(n_neighbors=n_neighbors, contamination="auto", novelty=True)
    model.fit(scaled_matrix)
    historical_scores = -model.score_samples(scaled_matrix)
    return {"model": model, "scaler": scaler, "threshold": float(np.percentile(historical_scores, LOF_THRESHOLD_PERCENTILE)), "n_neighbors": n_neighbors}


def score_lof_current(
    current: pd.DataFrame,
    historical: pd.DataFrame,
    element: str,
    radius_m: float,
    trained: dict,
    minimum_neighbors: int = MIN_LOF_NEIGHBORS,
    cohort_values=None,
    historical_distribution_values=None,
    farm_wide: bool = False,
):
    predictions = []
    for index, target in current.iterrows():
        features = build_lof_features(
            target, historical, element, radius_m,
            minimum_neighbors=minimum_neighbors,
            cohort_values=cohort_values,
            historical_distribution_values=historical_distribution_values,
            farm_wide=farm_wide,
        )
        if features is None:
            continue
        vector = pd.DataFrame([features])[LOF_FEATURES].replace([np.inf, -np.inf], np.nan)
        if vector.isna().any().any():
            continue
        score = float(-trained["model"].score_samples(trained["scaler"].transform(vector))[0])
        collective_shift = float(features["current_cohort_shift"])
        distribution_shift = float(features["historical_distribution_shift"])
        # O LOF tradicional pode considerar vários pontos igualmente baixos
        # como uma região densa e, portanto, normal.  O deslocamento robusto
        # abaixo preserva a decisão do LOF, mas impede que uma mudança coletiva
        # em 2026 seja escondida pela densidade interna do próprio ciclo.
        collective_anomaly = max(collective_shift, distribution_shift) >= 3.0
        is_anomaly = score >= trained["threshold"] or collective_anomaly
        predictions.append({
            "sample_index": index, "element": element, "ml_score": score,
            "ml_status": "anomalia espacial" if is_anomaly else "normal",
            "ml_neighbor_count": features["neighbor_count"],
            "ml_k_effective": trained["n_neighbors"],
            "ml_radius_m": radius_m,
            "ml_rule": f"LOF ≥ percentil {LOF_THRESHOLD_PERCENTILE:g} ou deslocamento histórico robusto ≥ 3; k={trained['n_neighbors']}; raio={radius_m:g} m",
            "ml_reference_scope": "conjunto 2026 comparado à distribuição histórica espacial da mesma região; sem pareamento por ID",
            "ml_mean_distance_m": features["mean_distance_m"],
            "ml_regional_median": features["regional_median"],
            "ml_historical_percentile": features["historical_percentile"],
            "ml_historical_distribution_shift": distribution_shift,
            "ml_current_cohort_shift": collective_shift,
        })
    return pd.DataFrame(predictions)


def run_spatial_lof(sample: pd.DataFrame, elements: list[str], radius_m: float, farm_wide: bool = True) -> pd.DataFrame:
    """Treina/aplica LOF por fazenda e profundidade, atravessando limites de lavoura."""
    if not LOF_AVAILABLE:
        # O LOF é opcional para não impedir a importação da planilha quando o
        # ambiente ainda está instalando ou não consegue carregar o sklearn.
        return pd.DataFrame()
    historical = sample[sample["year"].astype(str) != CURRENT_YEAR].copy()
    current = sample[sample["year"].astype(str) == CURRENT_YEAR].copy()
    predictions = []
    for element in elements:
        if is_ignored_element(element):
            continue
        crop_groups = [None] if farm_wide else current["crop"].dropna().unique()
        for crop in crop_groups:
            for depth in current["depth"].dropna().unique():
                historical_group = historical[historical["depth"].astype(str) == str(depth)].copy()
                current_group = current[current["depth"].astype(str) == str(depth)].copy()
                if not farm_wide:
                    historical_group = historical_group[historical_group["crop"].astype(str) == str(crop)].copy()
                    current_group = current_group[current_group["crop"].astype(str) == str(crop)].copy()
                if current_group.empty:
                    continue
                trained = train_lof_group(historical_group, element, radius_m, MIN_LOF_NEIGHBORS, farm_wide=farm_wide) if not historical_group.empty else None
                fallback_rows = []
                for current_index, target in current_group.iterrows():
                    neighbors = eligible_lof_neighbors(target, historical_group, element, radius_m, farm_wide=farm_wide)
                    neighbor_count = len(neighbors)
                    if neighbor_count < MIN_LOF_NEIGHBORS:
                        fallback_rows.append({"sample_index": current_index, "element": element, "ml_status": "dados insuficientes", "ml_score": np.nan, "ml_neighbor_count": neighbor_count, "ml_k_effective": np.nan, "ml_radius_m": radius_m, "ml_rule": f"LOF não calculado: {neighbor_count} vizinhos elegíveis; mínimo={MIN_LOF_NEIGHBORS}; raio={radius_m:g} m", "ml_mean_distance_m": np.nan, "ml_regional_median": np.nan, "ml_reference_scope": "distribuição histórica espacial da mesma região", "ml_historical_percentile": np.nan, "ml_historical_distribution_shift": np.nan, "ml_current_cohort_shift": np.nan})
                    elif trained is None:
                        fallback_rows.append({"sample_index": current_index, "element": element, "ml_status": "dados insuficientes", "ml_score": np.nan, "ml_neighbor_count": neighbor_count, "ml_k_effective": np.nan, "ml_radius_m": radius_m, "ml_rule": f"LOF não calculado: histórico treinável insuficiente para k≥{MIN_LOF_NEIGHBORS}; raio={radius_m:g} m", "ml_mean_distance_m": np.nan, "ml_regional_median": np.nan, "ml_reference_scope": "distribuição histórica espacial da mesma região", "ml_historical_percentile": np.nan, "ml_historical_distribution_shift": np.nan, "ml_current_cohort_shift": np.nan})
                # Monta uma distribuição histórica espacial única para o lote
                # de 2026. Cada registro histórico entra no conjunto uma vez,
                # mesmo que seja vizinho de mais de um ponto atual.
                historical_distribution = []
                current_values = pd.to_numeric(current_group[element], errors="coerce").dropna().tolist()
                for _, current_target in current_group.iterrows():
                    local = eligible_lof_neighbors(current_target, historical_group, element, radius_m, farm_wide=farm_wide)
                    historical_distribution.extend(local[element].tolist())
                historical_distribution = pd.to_numeric(pd.Series(historical_distribution), errors="coerce").dropna().drop_duplicates().tolist()
                scored = score_lof_current(
                    current_group, historical_group, element, radius_m, trained,
                    MIN_LOF_NEIGHBORS, cohort_values=current_values,
                    historical_distribution_values=historical_distribution, farm_wide=farm_wide,
                ) if trained is not None else pd.DataFrame()
                if fallback_rows:
                    scored = pd.concat([scored, pd.DataFrame(fallback_rows)], ignore_index=True)
                if not scored.empty:
                    if not farm_wide:
                        scored["crop"] = crop
                    scored["depth"] = depth
                    predictions.append(scored)
    return pd.concat(predictions, ignore_index=True) if predictions else pd.DataFrame()


def combine_detection(row):
    # Os dois critérios precisam apontar a mesma anomalia para confirmar um
    # outlier. A interface exibe somente essa confirmação simultânea.
    # pH acima do SMP é uma anomalia química própria e não deve ser contado
    # nem exibido como outlier temporal/estatístico.
    if row.get("ph_smp_status") == "anomalia: pH > SMP":
        return "anomalia química"
    ml_outlier = row.get("ml_status") == "anomalia espacial"
    regression_outlier = row.get("reg_status") == "anomalia temporal"
    criteria_count = sum((ml_outlier, regression_outlier))
    if row.get("rule_status") == "outlier":
        return "outlier confirmado"
    if criteria_count == 2:
        return "outlier confirmado"
    if criteria_count == 1 or row.get("status") == "atenção":
        return "atenção"
    if row.get("rule_status") == "atenção":
        return "atenção"
    return "normal"


def spatial_temporal_reference(target: pd.Series, historical: pd.DataFrame, element: str, radius_m: float, farm_wide: bool = True) -> list[tuple[int, float, float]]:
    """Reconstrói a série da coordenada usando os registros mais próximos de cada ciclo.

    O ID não participa da seleção. Em cada ano, os até cinco pontos mais próximos
    da coordenada do alvo são combinados por peso inverso da distância.
    """
    candidates = historical[historical["depth"].astype(str) == str(target["depth"])].copy()
    if not farm_wide:
        candidates = candidates[candidates["crop"].astype(str) == str(target["crop"])].copy()
    if candidates.empty:
        return []
    candidates["value_numeric"] = pd.to_numeric(candidates[element], errors="coerce")
    candidates = candidates.dropna(subset=["value_numeric", "longitude", "latitude"])
    if candidates.empty:
        return []
    candidates["distance_m"] = haversine_vector(
        float(target["longitude"]), float(target["latitude"]), candidates["longitude"].to_numpy(), candidates["latitude"].to_numpy()
    )
    candidates = candidates[candidates["distance_m"] <= radius_m]
    if candidates.empty:
        return []
    series = []
    for year, group in candidates.groupby(candidates["year"].astype(int)):
        nearest = group.sort_values("distance_m").head(5)
        distances = nearest["distance_m"].to_numpy(dtype=float)
        values = nearest["value_numeric"].to_numpy(dtype=float)
        if np.any(distances == 0):
            estimate = float(values[np.argmin(distances)])
        else:
            weights = 1.0 / distances
            estimate = float(np.average(values, weights=weights))
        series.append((int(year), estimate, float(nearest["distance_m"].min())))
    return sorted(series)


def run_spatial_regression(sample: pd.DataFrame, elements: list[str], radius_m: float, farm_wide: bool = True, minimum_cycles: int = MIN_REGRESSION_CYCLES) -> pd.DataFrame:
    """Avalia a tendência temporal da localização, sem parear IDs entre ciclos."""
    historical = sample[sample["year"].astype(str) != CURRENT_YEAR].copy()
    current = sample[sample["year"].astype(str) == CURRENT_YEAR].copy()
    predictions = []
    for element in elements:
        if is_ignored_element(element):
            continue
        for index, target in current.iterrows():
            value = pd.to_numeric(pd.Series([target[element]]), errors="coerce").iloc[0]
            if pd.isna(value):
                continue
            series = spatial_temporal_reference(target, historical, element, radius_m, farm_wide=farm_wide)
            if len(series) < minimum_cycles:
                predictions.append({
                    "sample_index": index, "element": element, "reg_status": "dados insuficientes",
                    "reg_prediction": np.nan, "reg_residual": np.nan, "reg_score": np.nan,
                    "reg_cycles": len(series), "reg_rule": f"Regressão não calculada: {len(series)} ciclos espaciais; mínimo={minimum_cycles}; raio={radius_m:g} m",
                })
                continue
            years = np.array([item[0] for item in series], dtype=float)
            values = np.array([item[1] for item in series], dtype=float)
            model = TheilSenRegressor(random_state=42, fit_intercept=True) if TheilSenRegressor is not None else None
            if model is not None:
                model.fit(years.reshape(-1, 1), values)
                predicted = float(model.predict(np.array([[int(CURRENT_YEAR)]]))[0])
                fitted = model.predict(years.reshape(-1, 1))
            else:
                slope, intercept = np.polyfit(years, values, 1)
                predicted = float(slope * int(CURRENT_YEAR) + intercept)
                fitted = slope * years + intercept
            residuals = values - fitted
            mad = float(np.median(np.abs(residuals - np.median(residuals))))
            scale = max(3.0 * mad, float(np.std(residuals)), 1e-6)
            residual = float(value - predicted)
            score = abs(residual) / scale
            # Regra robusta original: só marca quando o resíduo supera três
            # escalas robustas da série temporal espacial.
            is_anomaly = score > 3.0
            predictions.append({
                "sample_index": index, "element": element,
                "reg_status": "anomalia temporal" if is_anomaly else "normal",
                "reg_prediction": predicted, "reg_residual": residual, "reg_score": score,
                "reg_cycles": len(series),
                "reg_rule": f"Theil-Sen espacial; {len(series)} ciclos; resíduo robusto > 3×escala; raio={radius_m:g} m",
            })
    return pd.DataFrame(predictions)


def apply_ph_smp_validation(result: pd.DataFrame) -> pd.DataFrame:
    """Marca o pH quando ele está acima do SMP do mesmo ponto."""
    # Alguns Excel podem carregar cabeçalhos repetidos. Sem esta proteção,
    # frame["value"] retorna uma DataFrame e a comparação abaixo deixa de ser
    # escalar, gerando o ValueError de ambiguidade booleana.
    frame = result.loc[:, ~result.columns.duplicated()].copy()
    frame["ph_smp_status"] = ""
    if frame.empty or "element" not in frame.columns:
        return frame
    if "sample_index" not in frame.columns or frame["sample_index"].isna().all():
        frame["sample_index"] = frame.get("source_row", pd.Series(frame.index, index=frame.index))
    normalized = frame["element"].astype(str).str.strip().str.upper()
    ph_rows = frame[normalized == "PH"]
    smp_rows = frame[normalized == "SMP"]
    if ph_rows.empty or smp_rows.empty:
        return frame
    # Resultados persistidos podem serializar o índice como inteiro, float ou
    # texto. A chave textual normalizada evita perder o pareamento PH/SMP na
    # reidratação e deixar o ponto com o status histórico antigo.
    numeric_point_keys = pd.to_numeric(frame["sample_index"], errors="coerce")
    frame["_ph_smp_point_key"] = frame["sample_index"].astype(str).str.strip()
    frame.loc[numeric_point_keys.notna(), "_ph_smp_point_key"] = numeric_point_keys[numeric_point_keys.notna()].map(lambda value: str(int(value)))
    ph_rows = frame[normalized == "PH"]
    smp_rows = frame[normalized == "SMP"]
    smp_by_point = pd.to_numeric(smp_rows.set_index("_ph_smp_point_key")["value"], errors="coerce")
    if isinstance(smp_by_point, pd.DataFrame):
        smp_by_point = smp_by_point.iloc[:, 0]
    smp_by_point = smp_by_point.groupby(level=0).first()
    for index, row in ph_rows.iterrows():
        point_key = str(row["sample_index"]).strip()
        numeric_point_key = pd.to_numeric(pd.Series([row["sample_index"]]), errors="coerce").iloc[0]
        if pd.notna(numeric_point_key):
            point_key = str(int(numeric_point_key))
        smp_value = smp_by_point.get(point_key, np.nan)
        ph_value = pd.to_numeric(pd.Series([row["value"]]), errors="coerce").iloc[0]
        if pd.notna(ph_value) and pd.notna(smp_value) and ph_value > smp_value:
            frame.at[index, "ph_smp_status"] = "anomalia: pH > SMP"
    frame = frame.drop(columns=["_ph_smp_point_key"], errors="ignore")
    return frame


def display_classification(row: pd.Series) -> str:
    """Converte o status interno para o rótulo correto da tabela."""
    if row.get("ph_smp_status") == "anomalia: pH > SMP":
        return "anomalia química (pH > SMP)"
    if row.get("final_status") == "anomalia química":
        return "anomalia química"
    if row.get("final_status") == "outlier confirmado":
        return "outlier"
    if row.get("final_status") == "atenção":
        return "atenção"
    if row.get("final_status") in {"outlier estatístico", "outlier"}:
        return "outlier"
    if row.get("final_status") in {"anomalia temporal", "anomalia espacial"}:
        return "anomalia"
    return "normal"


def visual_status(row: pd.Series) -> str:
    """Status usado exclusivamente para desenhar pontos e marcadores."""
    if row.get("ph_smp_status") == "anomalia: pH > SMP":
        return "anomalia química"
    return str(row.get("final_status", row.get("status", "normal")))


def select_evidence(result: pd.DataFrame) -> pd.DataFrame:
    """Seleciona outliers confirmados e validações determinísticas pH/SMP.

    A validação pH/SMP não substitui LOF ou regressão e não entra no
    treinamento. Ela é uma regra química independente e precisa continuar
    visível/exportável mesmo quando os dois critérios estatísticos não
    confirmam o ponto.
    """
    if result.empty:
        return result.copy()
    confirmed = result.get("final_status", pd.Series(index=result.index, dtype=object)).eq("outlier confirmado")
    ph_smp = result.get("ph_smp_status", pd.Series(index=result.index, dtype=object)).eq("anomalia: pH > SMP")
    rule_alert = result.get("rule_status", pd.Series(index=result.index, dtype=object)).isin({"outlier", "atenção"})
    return result[confirmed | ph_smp | rule_alert].copy()


def select_table_alerts(result: pd.DataFrame) -> pd.DataFrame:
    """Seleciona todos os resultados de atenção/outlier para a tabela."""
    if result.empty:
        return result.copy()
    visible_statuses = {
        "atenção", "outlier confirmado", "outlier estatístico", "anomalia química",
        "anomalia temporal", "anomalia espacial", "outlier",
    }
    status = result.get("final_status", pd.Series(index=result.index, dtype=object)).astype(str)
    ph_smp = result.get("ph_smp_status", pd.Series(index=result.index, dtype=object)).eq("anomalia: pH > SMP")
    return result[status.isin(visible_statuses) | ph_smp].copy()


def locate_ibge(rows: pd.DataFrame) -> pd.DataFrame:
    result = rows.copy()
    result["municipality"] = "Não localizado"
    result["state"] = "Não localizado"
    boundaries = load_ibge_municipalities()
    if not boundaries:
        return result
    for index, row in result.iterrows():
        point = Point(float(row.longitude), float(row.latitude))
        for boundary in boundaries:
            minx, miny, maxx, maxy = boundary.bounds
            if minx <= point.x <= maxx and miny <= point.y <= maxy and (boundary.geometry.contains(point) or boundary.geometry.touches(point)):
                result.at[index, "municipality"] = boundary.municipality
                result.at[index, "state"] = boundary.state
                break
    return result


@st.cache_data(show_spinner=False, max_entries=1)
def export_individual(original: bytes, evidence: pd.DataFrame, radius_m: float = MAX_DISTANCE_M) -> bytes:
    def safe_float(value, default=0.0):
        try:
            if pd.isna(value):
                return float(default)
            return float(value)
        except (TypeError, ValueError):
            return float(default)

    def safe_int(value, default=0):
        return int(safe_float(value, default))

    workbook = load_workbook(io.BytesIO(original))
    sheet = workbook[CURRENT_YEAR]
    # Snapshot explícito: as colunas excluídas permanecem com os valores
    # originais, mesmo quando o restante da planilha recebe destaques.
    original_workbook = load_workbook(io.BytesIO(original), data_only=False)
    original_sheet = original_workbook[CURRENT_YEAR]
    excluded_columns = list(range(19, 24)) + list(range(29, original_sheet.max_column + 1))  # S–W e AC+
    original_values = {
        (row, column): original_sheet.cell(row, column).value
        for row in range(1, original_sheet.max_row + 1)
        for column in excluded_columns
    }
    headers = {str(cell.value or "").strip().lower(): cell.column for cell in sheet[1]}
    fill = PatternFill("solid", fgColor="F6B26B")
    ph_smp_fill = PatternFill("solid", fgColor="FFF2CC")
    sheet.cell(1, 1).comment = Comment(
        f"Configuração Outlieria: ano analisado {CURRENT_YEAR}; raio regional usado por ponto {radius_m:g} m; "
        f"LOF por fazenda, elemento e profundidade, ignorando limites entre lavouras; mínimo de {MIN_LOF_NEIGHBORS} vizinhos; "
        f"limiar LOF no percentil {LOF_THRESHOLD_PERCENTILE:g} dos scores históricos; regressão temporal espacial Theil-Sen com mínimo de {MIN_REGRESSION_CYCLES} ciclos.",
        "Outlieria",
    )
    evidence = evidence[~evidence.element.map(is_ignored_element)].copy()
    # A profundidade 10–20 cm continua disponível na Visão 2026, mas não é
    # destacada nem considerada na planilha exportada, conforme solicitado.
    if "depth" in evidence.columns:
        depth_key = evidence["depth"].astype(str).str.strip().str.replace("–", "-", regex=False).str.lower()
        evidence = evidence[~depth_key.str.startswith("10-20")].copy()
    for _, item in evidence.iterrows():
        column = headers.get(str(item.element).strip().lower())
        if not column:
            continue
        source_row = safe_int(item.get("source_row"), 0)
        if source_row < 1:
            # Resultados persistidos antigos podem conter uma evidência sem
            # linha de origem. Ela continua visível na interface, mas não há
            # célula segura para destacar na planilha exportada.
            continue
        cell = sheet.cell(source_row, column)
        is_ph_smp_anomaly = str(item.get("ph_smp_status", "")) == "anomalia: pH > SMP"
        cell.fill = ph_smp_fill if is_ph_smp_anomaly else fill
        cell.font = Font(name=cell.font.name, sz=cell.font.sz, bold=True, color="7A2E00")
        final_status = str(item.get("final_status", "outlier estatístico")).upper()
        ml_note = ""
        if str(item.get("ml_status", "")) == "anomalia espacial":
            ml_note = f" LOF espacial: score {safe_float(item.get('ml_score', 0)):.3f}; {safe_int(item.get('ml_neighbor_count', 0))} vizinhos; k={safe_int(item.get('ml_k_effective', MIN_LOF_NEIGHBORS), MIN_LOF_NEIGHBORS)}; raio={safe_float(item.get('ml_radius_m', radius_m), radius_m):g} m."
        validation_note = " Validação pH/SMP: pH acima do SMP; célula destacada em amarelo."
        if not is_ph_smp_anomaly:
            validation_note = ""
        reg_note = ""
        if str(item.get("reg_status", "")) == "anomalia temporal":
            reg_note = f" Regressão temporal espacial: previsto {safe_float(item.get('reg_prediction', 0)):.3f}; resíduo {safe_float(item.get('reg_residual', 0)):.3f}; score {safe_float(item.get('reg_score', 0)):.3f}."
        cell.comment = Comment(f"{final_status} em 2026 comparado pela coordenada ao histórico espacial de {radius_m:g} m. Valor {item.value}.{ml_note}{reg_note}{validation_note}", "Outlieria")
    for (row, column), value in original_values.items():
        sheet.cell(row, column).value = value
    # As colunas preservadas podem conter fórmulas; solicite ao Excel/LibreOffice
    # o recálculo para que os valores calculados não apareçam vazios ao abrir.
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True
    workbook.calculation.calcMode = "auto"
    output = io.BytesIO(); workbook.save(output); return output.getvalue()


def export_consolidated(all_results: list[tuple[pd.DataFrame, list[PolygonRecord]]]) -> bytes:
    rows = []
    coverage = {}
    for analysis_index, (result, polygons) in enumerate(all_results):
        required = {"element", "depth", "value", "municipality", "state", "source_row", "point_id"}
        if result is None or not required.issubset(result.columns):
            continue
        result = result[(~result.element.map(is_ignored_element)) & (result.depth == "0-10 cm") & result.value.notna()].copy()
        for _, row in result.iterrows():
            area = row.municipality if row.municipality != "Não localizado" else "Não localizado"
            state = row.state if row.state != "Não localizado" else "Não localizado"
            rows.append({"municipality": area, "state": state, "element": row.element, "value": row.value})
            key = (state, analysis_index)
            coverage.setdefault(key, {"points": set(), "area": sum(p.area_ha for p in polygons)})["points"].add((row.source_row, row.point_id))
    frame = pd.DataFrame(rows)
    if frame.empty:
        frame = pd.DataFrame(columns=["municipality", "state", "element", "value"])
    def make_matrix(area):
        group = frame.groupby([area, "element"], dropna=False).value.mean().unstack("element")
        group.index.name = "Localidade"; return group.reset_index()
    municipality = make_matrix("municipality")
    state = make_matrix("state")
    coverage_rows = []
    for state_name in sorted({key[0] for key in coverage}):
        items = [value for (name, _), value in coverage.items() if name == state_name]
        coverage_rows.append({"Estado": state_name, "Pontos totais": len(set().union(*(x["points"] for x in items))), "Área total amostrada (ha)": round(sum(x["area"] for x in items), 2)})
    coverage_frame = pd.DataFrame(coverage_rows)
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        municipality.to_excel(writer, index=False, sheet_name="Médias Município")
        state.to_excel(writer, index=False, sheet_name="Médias Estado", startrow=0, startcol=0)
        coverage_frame.to_excel(writer, index=False, sheet_name="Médias Estado", startrow=0, startcol=len(state.columns) + 2)
    formatted = load_workbook(io.BytesIO(output.getvalue()))
    for sheet_name in ["Médias Município", "Médias Estado"]:
        sheet = formatted[sheet_name]
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, (int, float)):
                    cell.number_format = "0.00"
    state_sheet = formatted["Médias Estado"]
    coverage_start = len(state.columns) + 3
    for row in range(2, state_sheet.max_row + 1):
        state_sheet.cell(row, coverage_start + 1).number_format = "0"
        state_sheet.cell(row, coverage_start + 2).number_format = "0.00"
    final_output = io.BytesIO(); formatted.save(final_output)
    return final_output.getvalue()


@st.cache_data(show_spinner=False)
def frame_for_display(result: pd.DataFrame) -> pd.DataFrame:
    columns = ["point_id", "crop", "depth", "element", "value", "display_status"]
    frame = result[[c for c in columns if c in result.columns]].copy()
    if "value" in frame.columns:
        frame["value"] = pd.to_numeric(frame["value"], errors="coerce").round(2)
    if "ml_score" in frame.columns:
        frame["ml_score"] = pd.to_numeric(frame["ml_score"], errors="coerce").round(3)
    for column in ("ml_score", "reg_prediction", "reg_residual", "reg_score", "ml_radius_m"):
        if column in frame.columns:
            frame[column] = pd.to_numeric(frame[column], errors="coerce").round(3)
    if "element" in frame.columns:
        frame["element"] = frame["element"].map(element_label)
    return frame.rename(columns={"point_id": "ponto", "crop": "lavoura", "depth": "profundidade", "element": "elemento", "value": "valor", "display_status": "classificação"})


def ordered_unique(values: pd.Series) -> list[str]:
    """Retorna os valores na ordem em que aparecem na planilha, sem ordenar."""
    return list(dict.fromkeys(str(value) for value in values.dropna().tolist()))


def element_label(value: object) -> str:
    return ELEMENT_LABELS.get(str(value), str(value))


def is_ignored_element(value: object) -> bool:
    normalized = unicodedata.normalize("NFKD", str(value).strip()).encode("ascii", "ignore").decode().upper()
    return normalized in IGNORED_ELEMENTS or normalized.startswith("SATURAC")


def analysis_identity_key(client_name: object, farm_name: object, excel_name: object, shp_name: object) -> str:
    """Chave estável para reconhecer a mesma fonte mesmo quando seu conteúdo mudou."""
    values = [client_name, farm_name, CURRENT_YEAR, excel_name, shp_name]
    return "|".join(str(value or "").strip().casefold() for value in values)


def normalise_result_frame(result: pd.DataFrame, radius_m: float = MAX_DISTANCE_M) -> pd.DataFrame:
    """Completa campos de versões antigas para que o filtro 2026 seja uniforme."""
    frame = result.copy()
    core_defaults = {
        "client": "", "farm": "", "year": CURRENT_YEAR, "sample_index": np.nan,
        "source_row": np.nan, "point_id": "", "crop": "", "depth": "",
        "element": "", "value": np.nan, "municipality": "Não localizado",
        "state": "Não localizado", "longitude": np.nan, "latitude": np.nan,
    }
    for column, default in core_defaults.items():
        if column not in frame.columns:
            frame[column] = default
    if frame.empty:
        return frame
    defaults = {
        "ml_status": "dados insuficientes",
        "ml_score": np.nan,
        "ml_neighbor_count": np.nan,
        "ml_k_effective": np.nan,
        "ml_radius_m": radius_m,
        "ml_rule": "LOF não disponível nesta análise persistida",
        "reg_status": "dados insuficientes",
        "reg_prediction": np.nan,
        "reg_residual": np.nan,
        "reg_score": np.nan,
        "reg_cycles": 0,
        "reg_rule": "Regressão não disponível nesta análise persistida",
    }
    for column, default in defaults.items():
        if column not in frame.columns:
            frame[column] = default
        elif column in {"ml_status", "ml_rule", "reg_status", "reg_rule"}:
            frame[column] = frame[column].fillna(default)
    frame = apply_ph_smp_validation(frame)
    # Recalcula sempre o status ao reidratar resultados antigos. Isso evita
    # preservar "outlier confirmado" de uma análise persistida anterior
    # quando a regra pH>SMP agora deve ser exibida como anomalia química.
    frame["final_status"] = frame.apply(combine_detection, axis=1)
    frame["display_status"] = frame.apply(display_classification, axis=1)
    return frame


def process_source_bytes(original_bytes: bytes, shp_bytes: bytes, radius_m: float, farm_wide: bool = True, cycle_current: int = 1) -> dict[str, object]:
    """Processa uma fonte completa sem depender de widgets Streamlit."""
    polygons = read_polygons(shp_bytes)
    shp_producer, shp_farm = shp_source_names(polygons)
    sample, elements, _ = parse_workbook(original_bytes, polygons, shp_producer, shp_farm)
    radius_m = validate_radius(radius_m)
    cycle_current = max(1, int(cycle_current))
    cycle_mode, cycle_sequence = cycle_rule_mode(cycle_current)
    if not (sample["year"].astype(str) == CURRENT_YEAR).any():
        raise ValueError("A planilha não contém registros do ciclo 2026.")
    if not elements:
        raise ValueError("Nenhum elemento numérico elegível foi encontrado para a análise.")
    result, _, _ = classify(sample, elements, radius_m)
    result = locate_ibge(result)
    lof_result = run_spatial_lof(sample, elements, radius_m, farm_wide=farm_wide) if cycle_current >= 3 else pd.DataFrame()
    if lof_result.empty:
        result["ml_status"] = "não aplicado" if cycle_current < 3 else "dados insuficientes"
        result["ml_score"] = np.nan
        result["ml_neighbor_count"] = np.nan
        result["ml_k_effective"] = np.nan
        result["ml_radius_m"] = radius_m
        result["ml_rule"] = (f"LOF não aplicado: reservado para a partir do 3º ciclo; raio={radius_m:g} m"
                              if cycle_current < 3 else f"LOF não calculado; mínimo={MIN_LOF_NEIGHBORS}; raio={radius_m:g} m")
        result["ml_mean_distance_m"] = np.nan
        result["ml_regional_median"] = np.nan
        result["ml_reference_scope"] = "não aplicado antes do 3º ciclo; sem pareamento por ID"
        result["ml_historical_percentile"] = np.nan
        result["ml_historical_distribution_shift"] = np.nan
        result["ml_current_cohort_shift"] = np.nan
    else:
        lof_columns = ["sample_index", "element", "ml_score", "ml_status", "ml_neighbor_count", "ml_k_effective", "ml_radius_m", "ml_rule", "ml_mean_distance_m", "ml_regional_median", "ml_reference_scope", "ml_historical_percentile", "ml_historical_distribution_shift", "ml_current_cohort_shift"]
        result = result.merge(lof_result[lof_columns], on=["sample_index", "element"], how="left")
        result["ml_status"] = result["ml_status"].fillna("dados insuficientes")
    result["ml_radius_m"] = result["ml_radius_m"].fillna(radius_m)
    result["ml_rule"] = result["ml_rule"].fillna(
        f"LOF não aplicado: reservado para a partir do 3º ciclo; raio={radius_m:g} m"
        if cycle_current < 3 else f"LOF não calculado; mínimo={MIN_LOF_NEIGHBORS}; raio={radius_m:g} m"
    )
    try:
        regression_result = run_spatial_regression(
            sample, elements, radius_m, farm_wide=farm_wide,
            minimum_cycles=MIN_REGRESSION_CYCLES,
        ) if cycle_current >= 3 else pd.DataFrame()
    except Exception:
        regression_result = pd.DataFrame()
    if regression_result.empty:
        result["reg_status"] = "não aplicado" if cycle_current < 3 else "dados insuficientes"
        result["reg_prediction"] = np.nan
        result["reg_residual"] = np.nan
        result["reg_score"] = np.nan
        result["reg_cycles"] = 0
        result["reg_rule"] = f"Regressão não aplicada antes do 3º ciclo; raio={radius_m:g} m"
    else:
        result = result.merge(regression_result, on=["sample_index", "element"], how="left")
        result["reg_status"] = result["reg_status"].fillna("dados insuficientes")
    result["reg_rule"] = result["reg_rule"].fillna(f"Regressão não calculada; mínimo={MIN_REGRESSION_CYCLES} ciclos; raio={radius_m:g} m")
    result["final_status"] = result.apply(combine_detection, axis=1)
    result = apply_ph_smp_validation(result)
    result = apply_cycle_rules(result, cycle_current, radius_m, reference_sample=sample, polygons=polygons)
    result["final_status"] = result.apply(combine_detection, axis=1)
    result["display_status"] = result.apply(display_classification, axis=1)
    client_name = shp_producer or (str(result.client.dropna().iloc[0]) if not result.empty and result.client.notna().any() else "Sem cliente")
    farm_name = shp_farm or (str(result.farm.dropna().iloc[0]) if not result.empty and result.farm.notna().any() else "Sem fazenda")
    result["client"] = client_name
    result["farm"] = farm_name
    shp_fields = {index: polygon.field_name.strip() for index, polygon in enumerate(polygons) if polygon.field_name.strip()}
    if "polygon_index" in result.columns:
        result["graph_crop"] = result["polygon_index"].map(shp_fields).fillna("Campo não informado")
    evidence = select_evidence(result)
    attention = result[result.final_status == "atenção"].copy()
    return {
        "polygons": polygons,
        "result": result,
        "evidence": evidence,
        "attention": attention,
        "client_name": client_name,
        "farm_name": farm_name,
        "area_ha": sum(p.area_ha for p in polygons),
        "elements": elements,
        "radius_m": radius_m,
        "farm_wide_neighbors": bool(farm_wide),
        "neighbor_scope": "fazenda inteira (teste)" if farm_wide else "lavoura",
        "cycle_current": cycle_current,
        "cycle_rule_mode": cycle_mode,
        "cycle_rule_sequence": cycle_sequence,
        "point_count": count_distinct_points(sample),
    }


def build_persisted_analysis(payload: dict[str, object]) -> dict[str, object]:
    raw_result = pd.DataFrame(payload.get("result_rows", []))
    result = normalise_result_frame(raw_result, float(payload.get("radius_m") or MAX_DISTANCE_M))
    client_name = str(payload.get("client_name") or (result.client.dropna().iloc[0] if not result.empty and result.client.notna().any() else "—"))
    farm_name = str(payload.get("farm_name") or (result.farm.dropna().iloc[0] if not result.empty and result.farm.notna().any() else "—"))
    if result.empty:
        # Resumos antigos não tinham analysis_points/analysis_results. Ainda
        # assim, eles devem aparecer como opções de cliente e fazenda.
        result = normalise_result_frame(pd.DataFrame([{
            "client": client_name,
            "farm": farm_name,
            "year": CURRENT_YEAR,
            "element": "",
            "value": np.nan,
            "persisted_summary_only": True,
        }]), float(payload.get("radius_m") or MAX_DISTANCE_M))
    area_ha = float(payload.get("area_ha") or 0)
    polygons = [PolygonRecord(None, area_ha)] if area_ha else []
    name = str(payload.get("name") or f"{farm_name}_{CURRENT_YEAR}.xlsx")
    shp_name = str(payload.get("shp_name") or f"{farm_name}_limite.shp")
    cycle_current = analysis_cycle_current({"cycle_current": payload.get("cycle_current"), "result": result})
    cycle_mode, cycle_sequence = cycle_rule_mode(cycle_current)
    return {
        "analysis_id": payload.get("analysis_id"),
        "source_hash": payload.get("source_hash", ""),
        "analysis_key": analysis_identity_key(client_name, farm_name, name, shp_name),
        "name": name,
        "shp_name": shp_name,
        "client_name": client_name,
        "farm_name": farm_name,
        "original": b"",
        "shp_bytes": b"",
        "radius_m": float(payload.get("radius_m") or MAX_DISTANCE_M),
        "cycle_current": cycle_current,
        "cycle_rule_mode": str(payload.get("cycle_rule_mode") or cycle_mode),
        "cycle_rule_sequence": payload.get("cycle_rule_sequence") or cycle_sequence,
        "result": result,
        "evidence": select_evidence(result),
        "attention": result[result.final_status == "atenção"].copy() if "final_status" in result.columns else result.iloc[0:0].copy(),
        "polygons": polygons,
        "area_ha": area_ha,
        "elements": [value for value in ordered_unique(result.element) if str(value).strip()] if not result.empty and "element" in result.columns else [],
        "file_urls": payload.get("file_urls", {}),
        "updated_at": payload.get("updated_at"),
        "point_count": payload.get("point_count", 0),
        "outlier_count": payload.get("outlier_count", count_outlier_results(result)),
        "processed": True,
        "persisted": True,
    }


def count_distinct_points(frame: pd.DataFrame, year: str = CURRENT_YEAR) -> int:
    """Conta pontos distintos, não linhas ponto-elemento, no ano solicitado."""
    if frame is None or frame.empty:
        return 0
    filtered = frame.copy()
    if "year" in filtered.columns:
        filtered = filtered[filtered["year"].astype(str) == str(year)]
    if filtered.empty:
        return 0
    identity_columns = [
        column for column in ("source_row", "point_id", "longitude", "latitude")
        if column in filtered.columns
    ]
    if not identity_columns:
        return len(filtered)
    return int(filtered[identity_columns].drop_duplicates().shape[0])


def count_outlier_results(frame: pd.DataFrame, year: str = CURRENT_YEAR) -> int:
    """Conta resultados-elemento classificados como outlier confirmado."""
    if frame is None or frame.empty or "final_status" not in frame.columns:
        return 0
    filtered = frame
    if "year" in filtered.columns:
        filtered = filtered[filtered["year"].astype(str) == str(year)]
    return int(filtered["final_status"].astype(str).eq("outlier confirmado").sum())


def count_ranked_outliers(frame: pd.DataFrame, year: str = CURRENT_YEAR) -> int:
    """Conta a mesma população de outliers exibida no ranking por elemento."""
    if frame is None or frame.empty or "final_status" not in frame.columns:
        return 0
    filtered = frame
    if "year" in filtered.columns:
        filtered = filtered[filtered["year"].astype(str) == str(year)]
    ranked_statuses = {"outlier confirmado", "outlier estatístico", "outlier"}
    return int(filtered["final_status"].astype(str).isin(ranked_statuses).sum())


def build_vision_snapshot(analyses: list[dict[str, object]]) -> pd.DataFrame | None:
    frames = [analysis["result"] for analysis in analyses if isinstance(analysis.get("result"), pd.DataFrame) and not analysis["result"].empty]
    return pd.concat(frames, ignore_index=True).copy() if frames else None


def upsert_session_analysis(record: dict[str, object]) -> bool:
    """Substitui a fonte existente por identidade/hash; não duplica reenvios."""
    for index, current in enumerate(st.session_state.analyses):
        same_hash = record.get("source_hash") and current.get("source_hash") == record.get("source_hash")
        same_identity = record.get("analysis_key") and current.get("analysis_key") == record.get("analysis_key")
        if same_hash or same_identity:
            st.session_state.analyses[index] = record
            return True
    st.session_state.analyses.append(record)
    return False


def rehydrate_persisted_analysis(payload: dict[str, object]) -> dict[str, object]:
    """Recupera a fonte persistida e reconstrói o limite SHP do mapa."""
    result_rows = payload.get("result_rows") or []
    record = build_persisted_analysis(payload)
    if not payload.get("analysis_id"):
        return record
    if not cloud_storage_configured():
        record["boundary_rehydration_error"] = (
            "As credenciais do Google Drive não estão configuradas; "
            "o SHP persistido não pode ser recuperado para desenhar o limite."
        )
        return record
    try:
        # O mapa precisa apenas do SHP. O Excel original pode ser grande e já
        # possui uma reanálise persistida no Drive para download via link.
        try:
            source = download_persisted_source(str(payload["analysis_id"]), include_excel=False)
        except TypeError as download_exc:
            # Compatibilidade durante deploys em que o módulo cloud_storage
            # antigo ainda está em cache e não conhece include_excel.
            if "include_excel" not in str(download_exc):
                raise
            source = download_persisted_source(str(payload["analysis_id"]))
        polygons = read_polygons(source["shp"])
        if not polygons or not any(getattr(polygon, "geometry", None) is not None for polygon in polygons):
            raise RuntimeError("O arquivo SHP persistido foi recuperado, mas não contém geometrias válidas.")
        record["polygons"] = polygons
        record["shp_bytes"] = b""
        record["original"] = b""
        record["name"] = str(source.get("excel_original_name") or record["name"])
        record["shp_name"] = str(source.get("shp_name") or record["shp_name"])
        record["area_ha"] = sum(polygon.area_ha for polygon in polygons)
        record["boundary_rehydrated"] = True
        # Resultados antigos podem não trazer o nome CAMPO. O índice do
        # polígono persistido permite reconstruí-lo sem recalcular a análise.
        if "polygon_index" in record["result"].columns:
            shp_fields = {
                index: polygon.field_name.strip()
                for index, polygon in enumerate(polygons)
                if polygon.field_name.strip()
            }
            if shp_fields:
                record["result"]["graph_crop"] = record["result"]["polygon_index"].map(shp_fields).fillna("Campo não informado")
        return record
    except Exception as boundary_exc:
        # Os pontos persistidos continuam disponíveis mesmo quando o Drive
        # estiver temporariamente indisponível ou o SHP estiver incompleto.
        record["boundary_rehydration_error"] = str(boundary_exc)
        return record


def process_uploaded_source_job(original_bytes: bytes, shp_bytes: bytes, radius_m: float, excel_name: str, shp_name: str, farm_wide: bool = True, cycle_current: int = 1) -> tuple[dict[str, object], str | None]:
    """Processa e persiste uma fonte em uma tarefa independente da navegação."""
    processed = process_source_bytes(original_bytes, shp_bytes, radius_m, farm_wide=farm_wide, cycle_current=cycle_current)
    reanalysis_bytes = export_individual(original_bytes, processed["evidence"], processed["radius_m"])
    metadata: dict[str, object] = {}
    message = None
    if database_configured():
        try:
            metadata = persist_analysis(
                client_name=processed["client_name"], farm_name=processed["farm_name"], year=int(CURRENT_YEAR),
                radius_m=processed["radius_m"], original=original_bytes, shp_bytes=shp_bytes,
                reanalysis=reanalysis_bytes, original_name=excel_name, shp_name=shp_name,
                area_ha=processed["area_ha"], point_count=int(processed["point_count"]),
                outlier_count=count_outlier_results(processed["result"]), attention_count=len(processed["attention"]),
                result=processed["result"], lof_min_neighbors=MIN_LOF_NEIGHBORS,
            ) or {}
            message = "Análise atualizada no Supabase e no Google Drive." if cloud_storage_configured() else "Análise atualizada no Supabase; configure o Google Drive para armazenar os arquivos."
        except Exception as storage_exc:
            message = f"A análise foi processada nesta sessão, mas não pôde ser sincronizada com a nuvem: {storage_exc}"
    else:
        message = f"A análise foi processada somente nesta sessão. Configure estas Secrets para ativar o Supabase e o Google Drive: {', '.join(missing_settings())}."
    record = {
        "analysis_id": metadata.get("analysis_id"),
        "source_hash": metadata.get("source_hash") or sha256(original_bytes + shp_bytes),
        "analysis_key": analysis_identity_key(processed["client_name"], processed["farm_name"], excel_name, shp_name),
        "name": excel_name, "shp_name": shp_name,
        "client_name": processed["client_name"], "farm_name": processed["farm_name"],
        "original": original_bytes, "shp_bytes": shp_bytes, "radius_m": processed["radius_m"],
        "result": processed["result"], "evidence": processed["evidence"], "attention": processed["attention"],
        "polygons": processed["polygons"], "area_ha": processed["area_ha"], "elements": processed["elements"],
        "point_count": int(processed["point_count"]),
        "outlier_count": count_outlier_results(processed["result"]),
        "file_urls": metadata.get("file_urls", {}),
        "updated_at": metadata.get("updated_at") or datetime.now(ZoneInfo("America/Sao_Paulo")).isoformat(),
        "processed": True,
        "persisted": bool(metadata.get("analysis_id")),
    }
    return record, message


def current_year_axis_domain(result: pd.DataFrame, element: str, depth: str) -> tuple[float, float] | None:
    """Calcula os limites do eixo usando atenção e outliers do recorte de 2026."""
    reference = result[(result.element == element) & (result.depth == depth)].copy()
    if "year" not in reference.columns:
        return None
    reference = reference[reference.year.astype(str) == CURRENT_YEAR]
    if "final_status" not in reference.columns:
        return None
    status = reference["final_status"].fillna("").astype(str).str.casefold().str.strip()
    reference = reference[(status == "atenção") | status.str.contains("outlier", na=False)]
    values = pd.to_numeric(reference["value"], errors="coerce").dropna()
    if values.empty:
        return None
    return float(values.min()), float(values.max())


def render_scatter(result: pd.DataFrame, y_domain: tuple[float, float] | None = None, element_name: str | None = None) -> None:
    """Renderiza dispersão em SVG, sem Altair, Plotly ou dependências de gráfico."""
    visible_statuses = {"atenção", "outlier confirmado", "outlier estatístico", "anomalia química", "outlier"}
    points = result.copy()
    points["_visual_status"] = points.apply(visual_status, axis=1)
    points = points[points["_visual_status"].isin(visible_statuses)].dropna(subset=["source_row", "value"]).copy()
    if points.empty:
        return
    width, height = 1100, 250
    # Reserva uma coluna própria para a legenda, sem sobreposição com o gráfico.
    # Reserva espaço suficiente para os nomes das lavouras e para o título do
    # eixo X, especialmente quando os nomes são inclinados por haver muitos campos.
    left, right, top, bottom = 145, 16, 18, 78
    # O eixo X é organizado em blocos por lavoura, preservando a ordem em que
    # as lavouras aparecem na planilha e delimitando visualmente cada região.
    if "graph_crop" in points.columns:
        crop_order = ordered_unique(points["graph_crop"].fillna("Campo não informado"))
    else:
        crop_order = ["Campo não informado"]
        points["graph_crop"] = "Campo não informado"
    ordered_parts = []
    crop_regions = []
    crop_x_values = []
    cursor = 0
    for crop_name in crop_order:
        crop_points = points[points["graph_crop"].astype(str) == str(crop_name)].copy()
        if crop_points.empty:
            continue
        crop_points = crop_points.sort_values("source_row", kind="stable")
        # Cada lavoura recebe uma faixa própria. As posições dos pontos são
        # calculadas entre as bordas da faixa, deixando margem interna para
        # que nenhuma marcação coincida com a linha divisória.
        band_width = max(float(len(crop_points) + 1), 2.0)
        start_x, end_x = cursor, cursor + band_width
        point_step = band_width / (len(crop_points) + 1)
        crop_regions.append((str(crop_name), start_x, end_x))
        crop_x_values.extend(start_x + point_step * (index + 1) for index in range(len(crop_points)))
        ordered_parts.append(crop_points)
        cursor = end_x
    points = pd.concat(ordered_parts, ignore_index=True) if ordered_parts else points.reset_index(drop=True)
    many_crops = len(crop_regions) > 6
    height = 320 if many_crops else 250
    x_values = np.array(crop_x_values, dtype=float)
    y_values = pd.to_numeric(points["value"], errors="coerce").to_numpy(dtype=float)
    raw_x_min, raw_x_max = float(np.nanmin(x_values)), float(np.nanmax(x_values))
    raw_y_min, raw_y_max = y_domain if y_domain else (float(np.nanmin(y_values)), float(np.nanmax(y_values)))
    # Escalas legíveis e consistentes por elemento: 0,01; 0,05; 0,1; 0,5;
    # 1; 5; 10; 50; 100... A repetição 1/5 por ordem de grandeza evita
    # intervalos pouco intuitivos e mantém a leitura comparável entre lavouras.
    axis_steps = sorted({base * (10 ** exponent) for exponent in range(-4, 7) for base in (1, 5)})
    def rounded_axis(raw_min, raw_max):
        span = raw_max - raw_min
        if span <= 0:
            span = max(abs(raw_min) * 0.2, axis_steps[0])
        # Procura aproximadamente sete marcações, evitando tanto um eixo
        # vazio quanto uma sequência excessivamente carregada de rótulos.
        step = min(axis_steps, key=lambda candidate: abs(span / candidate - 7))
        if normalise_header_key(element_name or "") in {"MN", "MANGANES"}:
            # Manganês costuma ficar visualmente comprimido quando o eixo
            # arredonda para intervalos de 10 ou 50; mantemos marcações de 5.
            step = min(step, 5.0)
        axis_min = math.floor(raw_min / step) * step
        axis_max = math.ceil(raw_max / step) * step
        if axis_min == axis_max: axis_max = axis_min + step
        return axis_min, axis_max, step
    x_min, x_max = 0.0, max(float(cursor), 1.0)
    x_step = 1.0
    y_min, y_max, y_step = rounded_axis(raw_y_min, raw_y_max)
    def sx(x): return left + ((x - x_min) / (x_max - x_min)) * (width - left - right)
    def sy(y): return top + ((y_max - y) / (y_max - y_min)) * (height - top - bottom)
    def tick_text(value, step):
        if step < 1:
            return f"{value:.2f}".rstrip("0").rstrip(".")
        return f"{value:.0f}"
    colors = {"outlier confirmado": "#c94b35", "outlier estatístico": "#d8793e", "anomalia química": "#2d7f83", "outlier": "#d8793e", "atenção": "#b79b43", "normal": "#487c80"}
    circles = []
    tooltips = []
    for point_index, ((_, row), x, y) in enumerate(zip(points.iterrows(), x_values, y_values)):
        status = str(row.get("_visual_status", visual_status(row))); color = colors.get(status, "#487c80")
        px, py = sx(x), sy(y)
        # Mantém o cartão branco acima do marcador, liberando a área de dados
        # para inspeção sem cobrir o próprio ponto.
        tooltip_x, tooltip_y = min(px + 9, width - 158), max(py - 58, 4)
        point_id = html.escape(str(row.get("point_id", row.get("source_row", ""))))
        ml_score = row.get("ml_score")
        score_text = f" · LOF: {float(ml_score):.2f}" if pd.notna(ml_score) else ""
        circles.append(f'<g class="outlieria-point point-{point_index}"><circle cx="{px:.1f}" cy="{py:.1f}" r="4.5" fill="{color}" stroke="#fffdf8" stroke-width="1.5"/></g>')
        tooltips.append(f'<g class="point-tooltip tooltip-{point_index}" style="z-index:100"><rect x="{tooltip_x:.1f}" y="{tooltip_y:.1f}" width="148" height="46" rx="5" fill="#ffffff" fill-opacity="1" stroke="#dce1d1"/><text x="{tooltip_x + 9:.1f}" y="{tooltip_y + 14:.1f}" font-family="IBM Plex Mono, monospace" font-size="9" fill="#173638">Vértice / ID: {point_id}</text><text x="{tooltip_x + 9:.1f}" y="{tooltip_y + 27:.1f}" font-family="IBM Plex Mono, monospace" font-size="9" fill="#5d6d68">Valor: {y:.2f}</text><text x="{tooltip_x + 9:.1f}" y="{tooltip_y + 40:.1f}" font-family="IBM Plex Mono, monospace" font-size="8" fill="#7656a8">{html.escape(status)}{score_text}</text></g>')
    grid_parts = []
    y_ticks = np.arange(y_min, y_max + y_step * 0.01, y_step)
    for y_tick in y_ticks:
        fraction = (y_max - y_tick) / (y_max - y_min)
        gy = top + fraction * (height - top - bottom)
        grid_parts.append(f'<line x1="{left}" x2="{width-right}" y1="{gy:.1f}" y2="{gy:.1f}" stroke="#e5e8df" stroke-width="1"/><text x="{left - 7}" y="{gy + 3:.1f}" text-anchor="end" font-family="IBM Plex Mono, monospace" font-size="9" fill="#7c8880">{tick_text(y_tick, y_step)}</text>')
    region_backgrounds = []
    for region_index, (crop_name, start_x, end_x) in enumerate(crop_regions):
        region_left = start_x - 0.5
        region_right = end_x + 0.5
        if region_index % 2 == 0:
            region_backgrounds.append(f'<rect x="{sx(region_left):.1f}" y="{top}" width="{max(sx(region_right) - sx(region_left), 1):.1f}" height="{height-bottom-top}" fill="#f1f5e8" fill-opacity="0.58"/>')
        if region_index:
            separator_x = sx(region_left)
            grid_parts.append(f'<line x1="{separator_x:.1f}" x2="{separator_x:.1f}" y1="{top}" y2="{height-bottom}" stroke="#cbd4c4" stroke-width="1.2" stroke-dasharray="3 3"/>')
        center_x = sx((start_x + end_x) / 2)
        label = html.escape(crop_name)
        # Mantém os nomes das lavouras próximos da linha do eixo X.
        label_y = height - bottom + (32 if many_crops else 9)
        if many_crops:
            grid_parts.append(f'<text x="{center_x:.1f}" y="{label_y}" text-anchor="end" transform="rotate(-45 {center_x:.1f} {label_y})" font-family="IBM Plex Mono, monospace" font-size="9" font-weight="600" fill="#6f7c76">{label}</text>')
        else:
            grid_parts.append(f'<text x="{center_x:.1f}" y="{label_y}" text-anchor="middle" font-family="IBM Plex Mono, monospace" font-size="9" font-weight="600" fill="#6f7c76">{label}</text>')
    grid = "".join(region_backgrounds) + "".join(grid_parts)
    axis_labels = f'<text x="{left - 52}" y="{top + (height - top - bottom) / 2:.1f}" text-anchor="middle" transform="rotate(-90 {left - 52} {top + (height - top - bottom) / 2:.1f})" font-family="IBM Plex Mono, monospace" font-size="9" fill="#6f7c76">valor</text><text x="{left + (width - left - right) / 2:.1f}" y="{height - 7}" text-anchor="middle" font-family="IBM Plex Mono, monospace" font-size="9" fill="#6f7c76">pontos por lavoura</text>'
    legend = '<g font-family="IBM Plex Mono, monospace" font-size="9"><circle cx="13" cy="92" r="4" fill="#b79b43"/><text x="23" y="95" fill="#6f7c76">atenção</text><circle cx="13" cy="112" r="4" fill="#d8793e"/><text x="23" y="115" fill="#6f7c76">outlier 2026</text><circle cx="13" cy="132" r="4" fill="#2d7f83"/><text x="23" y="135" fill="#6f7c76">anomalia química</text></g>'
    hover_rules = "".join(f".outlieria-svg:has(.point-{index}:hover) .tooltip-{index}{{opacity:1}}" for index in range(len(circles)))
    st.markdown(f'<div style="background:#fffdf8;border:1px solid #dce1d1;border-radius:10px;padding:4px 8px"><svg class="outlieria-svg" viewBox="0 0 {width} {height}" width="100%" height="{height}" role="img" aria-label="Gráfico de dispersão com valores nos eixos"><style>.point-tooltip{{opacity:0;pointer-events:none;transition:opacity .12s;isolation:isolate;z-index:100}}{hover_rules}</style>{grid}<line x1="{left}" x2="{left}" y1="{top}" y2="{height-bottom}" stroke="#aeb8ad"/><line x1="{left}" x2="{width-right}" y1="{height-bottom}" y2="{height-bottom}" stroke="#aeb8ad"/>{axis_labels}{"".join(circles)}<g class="outlieria-tooltips">{"".join(tooltips)}</g>{legend}</svg></div>', unsafe_allow_html=True)


def render_confirmed_outlier_bars(result: pd.DataFrame) -> None:
    """Exibe ranking lateral de todos os resultados classificados como outlier."""
    frame = result.copy()
    if "final_status" not in frame.columns or "element" not in frame.columns:
        return
    if "year" in frame.columns:
        frame = frame[frame["year"].astype(str) == CURRENT_YEAR]
    # O ranking deve incluir todas as detecções exibidas como "outlier", não
    # somente as confirmações simultâneas de LOF e regressão. Anomalias,
    # atenção e registros normais permanecem fora desta contagem.
    ranked_statuses = {"outlier confirmado", "outlier estatístico", "outlier"}
    frame = frame[frame["final_status"].astype(str).isin(ranked_statuses)]
    counts = frame["element"].astype(str).value_counts().sort_values(ascending=False)
    width = 360
    row_height = 25
    # Mantém o cartão lateral alinhado ao cartão do scatter mesmo quando há
    # poucos elementos; com muitos elementos, o SVG cresce sem comprimir os rótulos.
    height = max(280, 70 + row_height * max(len(counts), 1))
    if counts.empty:
        st.markdown(
            '<div style="background:#fffdf8;border:1px solid #dce1d1;border-radius:10px;padding:4px 8px;height:280px;box-sizing:border-box">'
            '<div class="section-kicker" style="padding:4px 4px 0">03 / ranking</div><h3 style="margin:5px 4px 8px;font-size:17px">Outliers por elemento</h3>'
            '<p style="font-size:12px;color:#707b6b;margin:0">Nenhum outlier confirmado no recorte selecionado.</p></div>',
            unsafe_allow_html=True,
        )
        return
    max_count = int(counts.max())
    rows = []
    for index, (element, count) in enumerate(counts.items()):
        # A primeira barra fica imediatamente abaixo da descrição do ranking.
        y = 24 + index * row_height
        label = html.escape(element_label(element))
        bar_width = max(8, (int(count) / max_count) * 188)
        bar_color = "#c94b35" if index == 0 else "#d8793e"
        rows.append(
            f'<text x="12" y="{y + 4}" font-family="IBM Plex Mono, monospace" font-size="9" font-weight="600" fill="#6f7c76">{label}</text>'
            f'<rect x="116" y="{y - 7}" width="188" height="13" rx="6" fill="#f1f5e8" stroke="#e5e8df"/>'
            f'<rect x="116" y="{y - 7}" width="{bar_width:.1f}" height="13" rx="6" fill="{bar_color}"/>'
            f'<text x="316" y="{y + 4}" text-anchor="end" font-family="IBM Plex Mono, monospace" font-size="9" font-weight="700" fill="#7d3428">{int(count)}</text>'
        )
    st.markdown(
        f'<div style="background:#fffdf8;border:1px solid #dce1d1;border-radius:10px;padding:4px 8px">'
        f'<div class="section-kicker" style="padding:4px 4px 0">03 / ranking</div>'
        f'<h3 style="margin:5px 4px 2px;font-size:17px">Outliers por elemento</h3>'
        f'<p style="font-size:11px;color:#707b6b;margin:0 4px 0">Confirmados · maior para menor</p>'
        f'<svg viewBox="0 0 {width} {height}" width="100%" height="{height}" role="img" aria-label="Outliers confirmados por elemento">{"".join(rows)}</svg></div>',
        unsafe_allow_html=True,
    )


def render_spatial_map(result: pd.DataFrame, polygons: list[PolygonRecord] | None = None, zoom: float = 1.0) -> None:
    """Renderiza um mapa navegável com satélite Esri, limite SHP e pontos."""
    visible_statuses = {"atenção", "outlier confirmado", "outlier estatístico", "anomalia química", "anomalia temporal", "anomalia espacial", "outlier"}
    required = {"longitude", "latitude", "value"}
    if not required.issubset(result.columns):
        return
    points = result.copy()
    points["_visual_status"] = points.apply(visual_status, axis=1)
    points = points[points["_visual_status"].isin(visible_statuses)].copy()
    points["longitude"] = pd.to_numeric(points["longitude"], errors="coerce")
    points["latitude"] = pd.to_numeric(points["latitude"], errors="coerce")
    points["value"] = pd.to_numeric(points["value"], errors="coerce")
    points = points.dropna(subset=["longitude", "latitude", "value"])
    if points.empty:
        return

    boundary_rings: list[list[list[float]]] = []
    for polygon in polygons or []:
        geometry = getattr(polygon, "geometry", None)
        shapes = getattr(geometry, "geoms", [geometry]) if geometry is not None else []
        for shape in shapes:
            if hasattr(shape, "exterior"):
                ring = [[float(x), float(y)] for x, y in shape.exterior.coords]
                if len(ring) >= 3:
                    boundary_rings.append(ring)

    point_rows = [
        {
            "lat": float(row["latitude"]),
            "lon": float(row["longitude"]),
            "value": float(row["value"]),
            "status": str(row.get("_visual_status", visual_status(row))),
            "point_id": str(row.get("point_id", row.get("source_row", ""))),
            "crop": str(row.get("graph_crop", row.get("crop", ""))),
        }
        for _, row in points.iterrows()
    ]
    payload = json.dumps({"polygons": boundary_rings, "points": point_rows}, ensure_ascii=False).replace("</", "<\\\\/")
    map_id = f"outlieria-satellite-map-{abs(hash(payload)) % 10**10}"
    html_map = f'''<!doctype html>
<html><head>
<link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css" crossorigin="" />
<style>html,body,#{map_id}{{height:100%;margin:0}}#{map_id}{{min-height:470px;background:#e9eee4;border:1px solid #dce1d1;border-radius:10px;overflow:hidden}}.leaflet-control-attribution{{font-size:9px}}.map-note{{position:absolute;z-index:500;left:12px;top:12px;background:rgba(255,253,248,.92);border:1px solid #dce1d1;border-radius:6px;padding:5px 8px;color:#36514d;font:600 10px IBM Plex Mono,monospace;pointer-events:none}}</style>
</head><body><div id="{map_id}"><div class="map-note">SATÉLITE · limite SHP + pontos 2026</div></div>
<script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js" crossorigin=""></script>
<script>
(() => {{
  const data = {payload};
  const map = L.map('{map_id}', {{zoomControl:true, preferCanvas:true, scrollWheelZoom:true, dragging:true, doubleClickZoom:true, boxZoom:true, keyboard:true}});
  L.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{{z}}/{{y}}/{{x}}', {{
    maxZoom: 19,
    attribution: '&copy; Esri, Maxar, Earthstar Geographics, and the GIS User Community'
  }}).addTo(map);
  const boundaryBounds = L.latLngBounds([]);
  const pointBounds = L.latLngBounds([]);
  const colors = {{'atenção':'#d8b34b','outlier confirmado':'#d94b3f','outlier estatístico':'#e27b3f','anomalia química':'#2d7f83','anomalia temporal':'#bd6b37','anomalia espacial':'#8a69ba','outlier':'#e27b3f'}};
  const escapeHtml = (value) => String(value ?? '').replace(/[&<>'"]/g, ch => ({{'&':'&amp;','<':'&lt;','>':'&gt;',"'":'&#39;','"':'&quot;'}}[ch]));
  data.polygons.forEach((ring) => {{
    const latlngs = ring.map(([lon, lat]) => [lat, lon]);
    L.polygon(latlngs, {{color:'#f7f4eb', weight:2, opacity:.95, fillColor:'#cbdc9c', fillOpacity:.12, dashArray:'6 4'}}).addTo(map);
    latlngs.forEach((latlng) => boundaryBounds.extend(latlng));
  }});
  data.points.forEach((point) => {{
    const color = colors[point.status] || '#487c80';
    const marker = L.circleMarker([point.lat, point.lon], {{radius:6, color:'#fffdf8', weight:1.5, fillColor:color, fillOpacity:.95}}).addTo(map);
    marker.bindTooltip(`<b>Vértice / ID:</b> ${{escapeHtml(point.point_id)}}<br><b>CAMPO:</b> ${{escapeHtml(point.crop)}}<br><b>Valor:</b> ${{point.value.toFixed(2)}}<br><b>Status:</b> ${{escapeHtml(point.status)}}`, {{direction:'top', sticky:true, opacity:.98}});
    pointBounds.extend([point.lat, point.lon]);
  }});
  const viewBounds = boundaryBounds.isValid() ? boundaryBounds : pointBounds;
  if (viewBounds.isValid()) map.fitBounds(viewBounds, {{padding:[48,48], maxZoom:17}});
  else map.setView([-15.78, -47.93], 4);
  L.control.scale({{imperial:false, position:'bottomleft'}}).addTo(map);
}})();
</script></body></html>'''
    components.html(html_map, height=490, scrolling=False)


def format_source_timestamp(value: object) -> str:
    """Formata timestamps no horário local de Brasília para a UI."""
    if not value:
        return datetime.now(ZoneInfo("America/Sao_Paulo")).strftime("%d/%m/%Y %H:%M")
    try:
        parsed = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
        if parsed.tzinfo is None:
            parsed = parsed.replace(tzinfo=ZoneInfo("America/Sao_Paulo"))
        return parsed.astimezone(ZoneInfo("America/Sao_Paulo")).strftime("%d/%m/%Y %H:%M")
    except (TypeError, ValueError):
        return str(value)


def inject_style():
    st.markdown("""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&family=IBM+Plex+Mono:wght@400;500;600&display=swap');
    :root { --ink:#173638; --muted:#7b817a; --lime:#c8f169; --deep:#102d30; --paper:#f7f4eb; --line:#dce1d1; --orange:#c97d38; }
    .stApp { background:var(--paper); color:var(--ink); font-family:'DM Sans',sans-serif; }
    [data-testid='stSidebar'] { background:var(--deep); min-width:250px; }
    [data-testid='stSidebar'] * { color:#f7f4eb; }
    [data-testid='stSidebar'] .stRadio > div { gap:2px; }
    [data-testid='stSidebar'] .stRadio label { border-radius:10px; padding:8px 10px; margin:2px 0; font-weight:600; font-size:12px; }
    [data-testid='stSidebar'] .stRadio label:has(input:checked) { background:var(--lime); color:var(--ink); }
    [data-testid='stSidebar'] .stRadio label > div:first-child { display:none; }
    [data-testid='stSidebar'] .stRadio label:hover { background:#23474a; }
    .brand { display:flex; align-items:center; gap:8px; padding:5px 0 18px; color:#f7f4eb; font-weight:700; font-size:16px; }
    .brand-mark { width:20px; height:20px; border:3px solid var(--lime); border-right-color:transparent; border-radius:50%; position:relative; }
    .brand-mark:after { content:''; position:absolute; width:5px; height:5px; background:var(--lime); border-radius:50%; right:-3px; top:1px; }
    .rail-caption { color:#9aa9a0; font:600 10px 'IBM Plex Mono',monospace; letter-spacing:.12em; text-transform:uppercase; margin:8px 0; }
    .scope { border:1px solid #315355; border-radius:9px; padding:9px; margin-top:14px; } .scope strong{display:block;font-size:16px}.scope span{color:#9aa9a0;font:10px 'IBM Plex Mono',monospace;}
    .topbar { border-bottom:1px solid var(--line); padding:2px 0 12px; margin-bottom:18px; display:flex; justify-content:space-between; align-items:center; }
    .tab-loading { display:inline-flex; align-items:center; gap:7px; color:#9b6a3e; font:600 9px 'IBM Plex Mono',monospace; text-transform:uppercase; letter-spacing:.08em; animation:tab-loading-fade 1.35s ease-out forwards; }
    .tab-loading-dot { width:10px; height:10px; border:2px solid #d7dfbe; border-top-color:#9caf4b; border-radius:50%; animation:tab-loading-spin .7s linear infinite; }
    @keyframes tab-loading-spin { to { transform:rotate(360deg); } }
    @keyframes tab-loading-fade { 0%,65% { opacity:1; } 100% { opacity:0; } }
    .eyebrow,.mono { font:600 10px 'IBM Plex Mono',monospace; text-transform:uppercase; letter-spacing:.10em; color:#b16e35; }
    h1 { font-size:42px !important; line-height:.98 !important; letter-spacing:-.055em; margin:10px 0 !important; color:var(--ink); } h1 em { color:#87978d; font-style:normal; }
    .lead { color:#747a73; max-width:560px; font-size:12px; }
    .rule-panel { background:#f0f8de; border:1px solid #d3e3a7; border-radius:15px; padding:14px; margin:15px 0; }
    .rule-title { display:flex; justify-content:space-between; font-weight:700; font-size:16px; margin-bottom:10px; }
    .rule-grid { display:grid; grid-template-columns:repeat(4,1fr); gap:10px; }
    .rule-item { background:#f8faef; border:1px solid #e3e9d4; border-radius:10px; padding:10px; min-height:78px; }
    .rule-num { color:#9aa85f; font:600 11px 'IBM Plex Mono',monospace; } .rule-item strong{display:block;margin:5px 0 3px;font-size:12px}.rule-item p{margin:0;color:#7d8479;font-size:10px;line-height:1.25}
    .stats { display:grid; grid-template-columns:repeat(4,1fr); gap:9px; margin:13px 0; }
    .stat { border:1px solid var(--line); border-radius:12px; padding:11px; min-height:82px; background:#fffdf7; }.stat.blue{background:#e7f3f7}.stat.lime{background:#e8f8bd}.stat.orange{background:#fff0df}.stat.sand{background:#f2eee3}
    .stat-label { font:600 10px 'IBM Plex Mono',monospace; color:#77827a; text-transform:uppercase; }.stat-value{font:700 23px 'IBM Plex Mono',monospace;margin:8px 0 1px}.stat-note{font-size:10px;color:#7c8179}
    .section-head { display:flex; justify-content:space-between; align-items:end; margin:20px 0 7px; }.section-head h2{font-size:20px;margin:4px 0}.section-kicker{font:600 10px 'IBM Plex Mono',monospace;color:#9b6a3e;text-transform:uppercase;letter-spacing:.08em}
    .file-strip { display:flex; gap:9px; align-items:center; background:#fffdf8; border:1px solid var(--line); border-radius:11px; padding:10px; margin:13px 0; }.file-strip strong{font-size:12px}.file-strip span{display:block;color:#8b8e85;font:10px 'IBM Plex Mono',monospace;margin-top:4px}
    .badge { background:#e8f6c5; color:#55701b; border-radius:30px; padding:6px 10px; font:600 10px 'IBM Plex Mono',monospace; margin-left:auto; }
    .chart-card { background:#fffdf8; border:1px solid var(--line); border-radius:13px; padding:10px; }.chart-title{font-weight:700;font-size:15px}.chart-sub{font:10px 'IBM Plex Mono',monospace;color:#8a8e87;text-transform:uppercase}
    .source-card { background:#fffdf8; border:1px solid var(--line); border-radius:13px; padding:13px; margin:7px 0; }
    .source-card h3{margin:0 0 5px}.source-card p{color:#7c8179;font-size:12px}.source-count{color:#849069;font:600 10px 'IBM Plex Mono',monospace;text-transform:uppercase}
    [data-testid='stAppViewContainer'] .main .block-container { max-width:1180px; padding-top:1rem; padding-bottom:1.5rem; } [data-testid='stButton'] button, [data-testid='stDownloadButton'] button { min-height:32px !important; padding:6px 10px !important; border-radius:7px !important; font-size:11px !important; font-weight:600 !important; } [data-testid='stFileUploader'] section { padding:2px 5px !important; min-height:46px !important; height:46px !important; border-radius:7px !important; } [data-testid='stFileUploader'] section > div { min-height:40px !important; padding:0 !important; } [data-testid='stFileUploader'] button { padding:3px 7px !important; font-size:10px !important; } [data-testid='stFileUploader'] small { font-size:9px !important; } [data-testid='stFileUploader'] label { font-size:10px !important; } [data-testid='stFileUploaderDropzoneInstructions'] { font-size:9px !important; line-height:1.1 !important; white-space:nowrap !important; overflow:hidden !important; text-overflow:ellipsis !important; } [data-testid='stNumberInput'] > div { min-height:46px !important; height:46px !important; } [data-testid='stNumberInput'] input { height:40px !important; } [data-testid='stSelectbox'] > div > div { min-height:32px !important; height:32px !important; border-radius:7px !important; background:#fffdf8 !important; border-color:var(--line) !important; } [data-testid='stSelectbox'] label, .stRadio label { font-size:10px !important; } [data-testid='stVerticalBlock'] { gap:0.45rem; } @media (max-width:900px){.rule-grid,.stats{grid-template-columns:repeat(2,1fr)} h1{font-size:34px!important}} @media (max-width:600px){.rule-grid,.stats{grid-template-columns:1fr}}
    </style>
    """, unsafe_allow_html=True)
    st.markdown("""
    <style>
    .st-key-chart_filters [data-testid='stSelectbox'] { max-width:240px; }
    .st-key-chart_filters [data-testid='stHorizontalBlock'] { align-items:flex-start; }
    .st-key-rule_stat { position:relative; min-height:82px; }
    .st-key-rule_stat [data-testid='stPopover'] { position:absolute !important; top:7px !important; right:7px !important; z-index:4; width:18px !important; height:18px !important; }
    .st-key-rule_stat [data-testid='stPopover'] > div { width:18px !important; min-width:18px !important; }
    .st-key-rule_stat [data-testid='stPopover'] > button { display:flex !important; align-items:center !important; justify-content:center !important; min-width:18px !important; width:18px !important; height:18px !important; min-height:18px !important; padding:0 !important; border:1px solid #b8c0b5 !important; border-radius:50% !important; background:#fffdf7 !important; color:#7d8b7d !important; box-shadow:none !important; font-family:Arial,sans-serif !important; font-size:11px !important; font-weight:700 !important; line-height:18px !important; text-align:center !important; }
    .st-key-rule_stat [data-testid='stPopover'] > button:hover { background:#e8f6c5 !important; border-color:#9caf4b !important; color:#55701b !important; }
    .cycle-rule-popover { min-width:270px; max-width:330px; color:#173638; }
    .cycle-rule-popover h4 { margin:5px 0 8px; font-size:15px; }
    .cycle-rule-popover p, .cycle-rule-popover li { color:#68766c; font-size:12px; line-height:1.35; }
    .cycle-rule-popover ul { margin:8px 0; padding-left:18px; }
    .cycle-rule-popover .mono { color:#7d8b7d; font-size:10px; }
    </style>
    """, unsafe_allow_html=True)


def html_stat(label, value, note, tone=''):
    return f"<div class='stat {tone}'><div class='stat-label'>{label}</div><div class='stat-value'>{value}</div><div class='stat-note'>{note}</div></div>"


def require_login() -> bool:
    """Exibe o acesso inicial e mantém a autenticação por cinco horas na sessão."""
    now = time.time()
    if float(st.session_state.get("auth_expires_at", 0)) > now:
        return True

    st.markdown(
        """
        <style>
        .login-shell { max-width:430px; margin:12vh auto 0; padding:30px 32px 26px; background:#fffdf8; border:1px solid #dce1d1; border-radius:16px; box-shadow:0 16px 45px rgba(23,54,56,.08); }
        .login-kicker { color:#849069; font:600 10px 'IBM Plex Mono',monospace; letter-spacing:.12em; text-transform:uppercase; }
        .login-shell h1 { margin:8px 0 6px; color:#173638; font-size:30px; }
        .login-shell p { color:#7b817a; font-size:13px; margin-bottom:20px; }
        </style>
        <div class="login-shell"><div class="login-kicker">acesso restrito</div><h1>Entrar no Outlieria</h1><p>Informe seu login e sua senha para acessar as análises agrícolas.</p></div>
        """,
        unsafe_allow_html=True,
    )
    with st.form("outlieria_login_form", clear_on_submit=False):
        username = st.text_input("Login", autocomplete="username")
        password = st.text_input("Senha", type="password", autocomplete="current-password")
        submitted = st.form_submit_button("Entrar", use_container_width=True)
    if submitted:
        password_hash = hashlib.sha256(password.encode("utf-8")).hexdigest()
        valid_login = hmac.compare_digest(username.strip().lower(), AUTH_USERNAME) and hmac.compare_digest(password_hash, AUTH_PASSWORD_SHA256)
        if valid_login:
            st.session_state.auth_expires_at = now + AUTH_TTL_SECONDS
            # Um novo login deve reidratar novamente as fontes persistidas,
            # inclusive baixando os SHP para reconstruir os limites do mapa.
            st.session_state.persisted_analyses_loaded = False
            st.session_state.pop("vision_2026_result", None)
            st.session_state.pop("table_filter_crop", None)
            st.session_state.pop("table_filter_depth", None)
            st.session_state.pop("table_filter_element", None)
            st.session_state.persisted_rehydration_errors = []
            st.rerun()
        st.error("Login ou senha inválidos.")
    return False


def main():
    st.set_page_config(page_title="Outlieria", page_icon="◌", layout="wide", initial_sidebar_state="expanded")
    if not require_login():
        return
    inject_style()
    if "analyses" not in st.session_state: st.session_state.analyses = []
    if "persisted_analyses_loaded" not in st.session_state:
        st.session_state.persisted_analyses_loaded = False
    if "persisted_rehydration_errors" not in st.session_state:
        st.session_state.persisted_rehydration_errors = []
    if not st.session_state.persisted_analyses_loaded:
        if database_configured():
            try:
                persisted = []
                for payload in load_persisted_analyses(int(CURRENT_YEAR)):
                    try:
                        record = rehydrate_persisted_analysis(payload)
                        persisted.append(record)
                        if record.get("boundary_rehydration_error"):
                            st.session_state.persisted_rehydration_errors.append(
                                f"{payload.get('client_name') or 'análise'}: {record['boundary_rehydration_error']}"
                            )
                    except Exception as rehydrate_exc:
                        persisted.append(build_persisted_analysis(payload))
                        st.session_state.persisted_rehydration_errors.append(
                            f"{payload.get('client_name') or 'análise'}: {rehydrate_exc}"
                        )
                st.session_state.analyses = persisted
            except Exception as storage_exc:
                st.warning(f"Não foi possível carregar as análises persistidas: {storage_exc}")
        st.session_state.persisted_analyses_loaded = True
    if st.session_state.persisted_rehydration_errors:
        st.warning(
            "Alguns limites SHP não puderam ser restaurados; os pontos continuam disponíveis. "
            + " | ".join(st.session_state.persisted_rehydration_errors[:3])
        )
    # O Streamlit reexecuta o script ao trocar a navegação. Mantemos um
    # snapshot explícito da visão para que essa reexecução não apague os dados
    # exibidos; ele só é substituído quando uma nova análise é processada.
    if "vision_2026_result" not in st.session_state:
        st.session_state.vision_2026_result = build_vision_snapshot(st.session_state.analyses)
    if "vision_2026_revision" not in st.session_state:
        st.session_state.vision_2026_revision = 0
    active_radius = float(st.session_state.analyses[-1].get("radius_m", MAX_DISTANCE_M)) if st.session_state.analyses else MAX_DISTANCE_M
    with st.sidebar:
        st.markdown("<div class='brand'><span class='brand-mark'></span><span>outlieria</span></div>", unsafe_allow_html=True)
        st.markdown("<div class='rail-caption'>análise agrícola</div>", unsafe_allow_html=True)
        page = st.radio("Navegação", ["Visão 2026", "Fontes"], label_visibility="collapsed")
        st.markdown(f"<div class='rail-caption' style='margin-top:30px'>recorte ativo</div><div class='scope'><strong>2026</strong><span>último ano · {active_radius:g} m</span></div>", unsafe_allow_html=True)
    st.markdown("<div class='topbar'><div class='mono' style='color:#737d76'>ANÁLISE AGRÍCOLA &nbsp;/&nbsp; <b>PAINEL 2026</b></div><span class='tab-loading'><span class='tab-loading-dot'></span>carregando</span><span class='badge'>● ABA 2026</span></div>", unsafe_allow_html=True)
    if page == "Visão 2026":
        st.markdown("<style>.st-key-source_workspace,.st-key-source-workspace{display:none !important}</style>", unsafe_allow_html=True)
    with st.container(key="source_workspace"):
        st.markdown("<div class='eyebrow'>— &nbsp; FONTES DE DADOS</div><h1>Cadastre as fontes<br><em>uma única vez.</em></h1><p class='lead'>Envie a planilha agrícola e o limite SHP. O processamento começa somente depois de clicar em <b>Pronto</b>.</p>", unsafe_allow_html=True)
        st.markdown("""
        <style>
        .st-key-source_workspace [data-testid="stFileUploaderDropzoneInstructions"] small,
        .st-key-source_workspace [data-testid="stFileUploaderDropzoneInstructions"] div small {
            display: none !important;
        }
        .st-key-source_workspace [data-testid="stFileUploaderDropzone"] {
            min-height: 46px !important;
        }
        .st-key-source_workspace .stFileUploader {
            margin-bottom: 0.65rem;
        }
        .st-key-source_workspace .stNumberInput {
            margin-bottom: 0.65rem;
        }
        </style>
        """, unsafe_allow_html=True)
        c1, c2, c3, c4, c5, c6 = st.columns([1.15, 1.15, 0.82, 0.82, 0.95, 0.82], gap="small")
        with c1: excel = st.file_uploader("Excel", type=["xlsx", "xls"], key="excel", help="Planilha agrícola")
        with c2: shp = st.file_uploader("SHP/ZIP", type=["shp", "zip"], key="shp", help="Limite da fazenda")
        if excel:
            st.session_state.uploaded_excel_bytes = excel.getvalue()
            st.session_state.uploaded_excel_name = excel.name
        if shp:
            st.session_state.uploaded_shp_bytes = shp.getvalue()
            st.session_state.uploaded_shp_name = shp.name
        excel_bytes = st.session_state.get("uploaded_excel_bytes", b"")
        shp_bytes_cached = st.session_state.get("uploaded_shp_bytes", b"")
        excel_name = st.session_state.get("uploaded_excel_name", "analise.xlsx")
        shp_name_cached = st.session_state.get("uploaded_shp_name", "limite.shp")
        with c3:
            radius_m = st.number_input("Raio (m)", min_value=1.0, max_value=100000.0, value=active_radius, step=10.0, format="%.0f", help="Raio usado para localizar vizinhos.", key="radius_m")
        with c4:
            cycle_current = st.number_input("Ciclo atual", min_value=1, max_value=100, value=1, step=1, format="%d", help="Número do ciclo atual da fazenda.", key="cycle_current")
        if not LOF_AVAILABLE:
            st.caption("LOF indisponível até a instalação do scikit-learn pelo requirements.txt.")
        else:
            st.caption(f"LOF espacial ativo automaticamente: mínimo de {MIN_LOF_NEIGHBORS} vizinhos em toda a fazenda, sem misturar profundidade.")
        cycle_mode, cycle_sequence = cycle_rule_mode(int(cycle_current))
        st.caption(f"Fluxo selecionado: {cycle_mode} · {' → '.join(cycle_sequence)}")
        st.markdown("<p class='lead' style='font-size:12px'>O raio informado neste campo controla dinamicamente os vizinhos de cada ponto. A partir do 3º ciclo, o valor é aplicado por elemento e profundidade em toda a fazenda, ignorando limites entre lavouras. O ciclo informado define a sequência de análises; a consolidação usa somente a profundidade 0–10 cm.</p>", unsafe_allow_html=True)
        available = bool(st.session_state.analyses)
        consolidated_data = export_consolidated([(a["result"], a["polygons"]) for a in st.session_state.analyses]) if available else b""
        with c5:
            st.download_button("↓ Médias", consolidated_data, "outlieria_analises_consolidadas_2026.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", disabled=not available, use_container_width=True)
        with c6:
            ready = st.button("✓ Pronto", type="primary", use_container_width=True)
        if ready:
            if not excel_bytes or not shp_bytes_cached:
                st.error("Selecione a planilha Excel e o limite SHP antes de continuar.")
            elif st.session_state.get("processing_future") and not st.session_state.processing_future.done():
                st.info("Processamento em andamento; você pode trocar de navegação sem interrompê-lo.")
            else:
                st.session_state.processing_future = PROCESS_EXECUTOR.submit(
                    process_uploaded_source_job, excel_bytes, shp_bytes_cached, radius_m, excel_name, shp_name_cached, True, int(cycle_current)
                )
                st.info("Processamento iniciado. A troca de navegação não interromperá esta análise.")
        processing_future = st.session_state.get("processing_future")
        if processing_future and not processing_future.done() and page == "Fontes":
            st.info("Processamento em andamento. Esta análise continua rodando mesmo ao alternar para a Visão 2026.")
        if processing_future and processing_future.done():
            try:
                record, completion_message = processing_future.result()
                upsert_session_analysis(record)
                st.session_state.vision_2026_result = build_vision_snapshot(st.session_state.analyses)
                st.session_state.vision_2026_revision += 1
                st.session_state.pop("processing_future", None)
                st.success(completion_message or f"Aba 2026 atualizada: {len(record['evidence'])} outliers confirmados exibidos.")
            except Exception as processing_exc:
                st.session_state.pop("processing_future", None)
                st.error(f"Não foi possível concluir o processamento: {processing_exc}")
        st.markdown(f"<div class='section-head'><div><div class='section-kicker'>análises inseridas</div><h2>Arquivos disponíveis</h2></div><span class='source-count'>{len(st.session_state.analyses)} análise{'s' if len(st.session_state.analyses) != 1 else ''}</span></div>", unsafe_allow_html=True)
        st.markdown("<div style='height:8px'></div>", unsafe_allow_html=True)
        if not st.session_state.analyses:
            st.info("Nenhuma análise processada nesta sessão.")
        else:
            for analysis_index, analysis in enumerate(st.session_state.analyses):
                result = analysis["result"]
                client_name = str(result.client.dropna().iloc[0]) if not result.empty else "—"
                farm_name = str(result.farm.dropna().iloc[0]) if not result.empty else "—"
                area_ha = sum(p.area_ha for p in analysis["polygons"])
                with st.container(border=True):
                    row_main, row_client, row_farm, row_date, row_area, row_download = st.columns([2.5, 1.2, 1.35, 1.0, 1.0, 1.35])
                    with row_main:
                        storage_note = "arquivos e resultados persistidos" if analysis.get("persisted") else "arquivos armazenados nesta sessão"
                        processed_badge = "<span style='display:inline-block;margin-top:7px;padding:4px 8px;border:1px solid #9ab65b;border-radius:999px;background:#eff8d9;color:#3d5e2d;font:600 9px/1.1 IBM Plex Mono,monospace;letter-spacing:.06em'>✓ ARQUIVOS PROCESSADOS</span>" if analysis.get("processed", True) else "<span style='display:inline-block;margin-top:7px;padding:4px 8px;border:1px solid #d7c58d;border-radius:999px;background:#fff8df;color:#806b2f;font:600 9px/1.1 IBM Plex Mono,monospace;letter-spacing:.06em'>PROCESSANDO</span>"
                        st.markdown(f"**▧  {farm_name} · análise 2026**<br><span class='mono' style='font-size:9px;color:#7c8179'>{storage_note}</span><br>{processed_badge}", unsafe_allow_html=True)
                        persisted_links = analysis.get("file_urls", {})
                        if not analysis.get("original") and persisted_links:
                            links = [f"[{label}]({url})" for label, key in (("Excel", "excel_original"), ("SHP", "shp"), ("reanálise", "reanálise_2026")) if (url := persisted_links.get(key))]
                            if links:
                                st.caption("Arquivos: " + " · ".join(links))
                    with row_client:
                        st.caption("CLIENTE"); st.markdown(f"**{client_name}**")
                    with row_farm:
                        st.caption("FAZENDA"); st.markdown(f"**{farm_name}**")
                    with row_date:
                        st.caption("ATUALIZADO EM"); st.markdown(f"**{format_source_timestamp(analysis.get('updated_at'))}**")
                    with row_area:
                        st.caption("ÁREA 2026"); st.markdown(f"**{area_ha:,.1f} ha**".replace(',', 'X').replace('.', ',').replace('X', '.'))
                    with row_download:
                        st.markdown("<div style='height:18px'></div>", unsafe_allow_html=True)
                        export_rows = analysis["evidence"]
                        if analysis.get("original"):
                            st.download_button("⇩  BAIXAR PLANILHA", export_individual(analysis["original"], export_rows, float(analysis.get("radius_m", MAX_DISTANCE_M))), f"outlieria_reanalise_2026_{analysis['name']}", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key=f"download_{analysis_index}_{analysis['name']}")
                        elif analysis.get("file_urls", {}).get("reanálise_2026"):
                            st.link_button("↗  BAIXAR PLANILHA", analysis["file_urls"]["reanálise_2026"], use_container_width=True)
                        else:
                            st.caption("arquivo original não disponível")
                        if st.button("Excluir arquivos", key=f"delete_{analysis_index}_{analysis.get('analysis_id') or analysis['name']}", use_container_width=True):
                            try:
                                deletion = None
                                if analysis.get("analysis_id"):
                                    if not database_configured():
                                        raise RuntimeError("Supabase não está configurado; a análise não foi excluída do banco.")
                                    deletion = delete_analysis(str(analysis["analysis_id"]))
                                st.session_state.analyses.pop(analysis_index)
                                st.session_state.vision_2026_result = build_vision_snapshot(st.session_state.analyses)
                                st.session_state.vision_2026_revision += 1
                                if deletion and deletion.get("drive_files_pending"):
                                    st.warning("Análise excluída do banco e da interface. Os arquivos do Google Drive permaneceram porque o Drive não está configurado.")
                                else:
                                    st.success("Análise excluída da interface, do Supabase e dos arquivos vinculados no Google Drive.")
                                st.rerun()
                            except Exception as deletion_exc:
                                st.error(f"Não foi possível excluir a análise: {deletion_exc}")
            st.markdown("<div class='section-kicker' style='margin-top:18px'>exportação consolidada · somente 0–10 cm</div>", unsafe_allow_html=True)
    if page == "Visão 2026":
        if not st.session_state.analyses:
            st.markdown("<div class='eyebrow'>— &nbsp; RADAR DE LAVOURAS / RECORTE 2026</div><h1>O que saiu do padrão<br><em>no último ano?</em></h1><p class='lead'>O histórico define a referência. Os sinais exibidos aqui pertencem somente à aba 2026.</p>", unsafe_allow_html=True)
            st.markdown("<div class='rule-panel'><div class='rule-title'><span>Outliers apenas no último ano</span><span class='badge'>● 2026</span></div><p style='color:#707b6b'>Vá para <b>Fontes</b>, envie os arquivos e clique em <b>Pronto</b> para carregar os resultados.</p></div>", unsafe_allow_html=True)
            return
        current = st.session_state.analyses[-1]
        snapshot = st.session_state.get("vision_2026_result")
        if snapshot is None or snapshot.empty or not {"element", "depth", "value", "client", "farm"}.issubset(snapshot.columns):
            st.info("As fontes persistidas foram carregadas, mas ainda não possuem resultados detalhados suficientes para a Visão 2026. Reenvie a planilha e o SHP para atualizar essa fonte.")
            return
        result = snapshot.copy()
        result = result[~result.element.map(is_ignored_element)].copy()
        if "ml_status" not in result.columns:
            result["ml_status"] = "dados insuficientes"
        if "ml_score" not in result.columns:
            result["ml_score"] = np.nan
        if "ml_neighbor_count" not in result.columns:
            result["ml_neighbor_count"] = np.nan
        if "ml_k_effective" not in result.columns:
            result["ml_k_effective"] = np.nan
        if "ml_radius_m" not in result.columns:
            result["ml_radius_m"] = result.get("radius_m", active_radius)
        if "ml_rule" not in result.columns:
            result["ml_rule"] = "LOF não disponível nesta sessão antiga"
        if "final_status" not in result.columns:
            result["final_status"] = result.apply(combine_detection, axis=1)
        result = apply_ph_smp_validation(result)
        result["final_status"] = result.apply(combine_detection, axis=1)
        result["display_status"] = result.apply(display_classification, axis=1)
        element_order = []
        for analysis in st.session_state.analyses:
            source_elements = analysis.get("elements", ordered_unique(analysis["result"].element))
            for element_name in source_elements:
                if not is_ignored_element(element_name) and str(element_name) not in element_order:
                    element_order.append(str(element_name))
        st.markdown("<div class='eyebrow'>— &nbsp; RADAR DE LAVOURAS / RECORTE 2026</div><h1>O que saiu do padrão<br><em>no último ano?</em></h1><p class='lead'>O histórico define a referência. Os sinais exibidos aqui pertencem somente à aba 2026.</p>", unsafe_allow_html=True)
        filter_col1, filter_col2 = st.columns(2)
        client_options = ["Todos"] + sorted(result.client.dropna().astype(str).unique().tolist())
        saved_client = str(st.session_state.get("vision_client_filter", "Todos"))
        if saved_client not in client_options:
            saved_client = "Todos"
            st.session_state.vision_client_filter = saved_client
            st.session_state.pop("vision_client_widget", None)
        client_index = client_options.index(saved_client)
        with filter_col1:
            selected_client = st.selectbox("Cliente", client_options, index=client_index, key="vision_client_widget")
        client_changed = selected_client != saved_client
        st.session_state.vision_client_filter = selected_client
        if client_changed:
            st.session_state.vision_farm_filter = ""
            st.session_state.pop("vision_farm_widget", None)
        farm_source = result[result.client.astype(str) == selected_client] if selected_client != "Todos" else result.iloc[0:0]
        farm_options = ["Selecione um cliente"] if selected_client == "Todos" else ["Selecione uma fazenda"] + ordered_unique(farm_source.farm)
        saved_farm = str(st.session_state.get("vision_farm_filter", ""))
        if saved_farm not in farm_options:
            saved_farm = farm_options[0]
            st.session_state.vision_farm_filter = saved_farm
            st.session_state.pop("vision_farm_widget", None)
        farm_index = farm_options.index(saved_farm)
        with filter_col2:
            selected_farm = st.selectbox("Fazenda", farm_options, index=farm_index, key="vision_farm_widget", disabled=selected_client == "Todos")
        st.session_state.vision_farm_filter = selected_farm
        if selected_client == "Todos" or selected_farm in {"Selecione um cliente", "Selecione uma fazenda"}:
            st.info("Selecione um cliente e uma fazenda para carregar os dados da Visão 2026.")
            return
        result = result[(result.client.astype(str) == selected_client) & (result.farm.astype(str) == selected_farm)]
        detailed_result = result[result["element"].astype(str).str.strip().ne("") & result["value"].notna()]
        if detailed_result.empty:
            st.info("Cliente e fazenda carregados do banco. Esta fonte possui apenas o resumo da análise; não há resultados detalhados por ponto persistidos para exibir.")
            return
        result = result.copy(); result["status_label"] = result.final_status.map({"outlier confirmado":"outlier confirmado", "outlier estatístico":"outlier estatístico", "anomalia química":"anomalia química", "anomalia temporal":"anomalia temporal", "anomalia espacial":"anomalia espacial", "atenção":"atenção", "normal":"padrão"})
        matching_analyses = [
            analysis for analysis in st.session_state.analyses
            if str(analysis.get("client_name", "")) == selected_client
            and str(analysis.get("farm_name", "")) == selected_farm
        ]
        persisted_point_total = sum(
            int(analysis.get("point_count") or 0)
            for analysis in matching_analyses
            if int(analysis.get("point_count") or 0) > 0
        )
        points = persisted_point_total or count_distinct_points(result)
        # O card e o ranking devem usar a mesma base detalhada do recorte
        # atual. Não somar o metadado persistido de várias análises, pois ele
        # pode representar uploads antigos/duplicados da mesma fazenda.
        outliers = count_ranked_outliers(result, CURRENT_YEAR)
        crops = result.crop.nunique()
        selected_polygons = []
        for analysis in st.session_state.analyses:
            if str(analysis.get("client_name", "")) == selected_client and str(analysis.get("farm_name", "")) == selected_farm:
                selected_polygons.extend(analysis.get("polygons") or [])
        st.markdown(f"<div class='rule-panel'><div class='rule-title'><span>Outliers confirmados do último ano</span><span class='badge'>● 2026</span></div><div class='rule-grid'><div class='rule-item'><span class='rule-num'>01</span><strong>LOF espacial</strong><p>Compara a densidade local dos vizinhos da mesma lavoura, elemento e profundidade.</p></div><div class='rule-item'><span class='rule-num'>02</span><strong>Regressão espacial</strong><p>Reconstrói a tendência da coordenada com os pontos mais próximos de cada ciclo, sem usar o ID.</p></div><div class='rule-item'><span class='rule-num'>03</span><strong>Vizinhança</strong><p>O raio informado seleciona os vizinhos e o LOF exige pelo menos 3.</p></div><div class='rule-item'><span class='rule-num'>04</span><strong>Exibição</strong><p>Qualquer diferença temporal espacial detectada gera outlier; o LOF também pode gerar o sinal.</p></div></div></div>", unsafe_allow_html=True)
        rule_context = cycle_rule_context(matching_analyses, result, active_radius)
        stats_col1, stats_col2, stats_col3, stats_col4 = st.columns(4, gap="small")
        with stats_col1:
            st.markdown(html_stat("pontos 2026", points, "pontos com coordenadas", "blue"), unsafe_allow_html=True)
        with stats_col2:
            st.markdown(html_stat("lavouras", crops, "nomes relacionados ao limite", "lime"), unsafe_allow_html=True)
        with stats_col3:
            with st.container(key="rule_stat"):
                st.markdown(html_stat("regra", rule_context["label"], rule_context["summary"], "sand"), unsafe_allow_html=True)
                with st.popover("?", help="Ver o resumo das regras do ciclo informado no upload"):
                    st.markdown(rule_context["details"], unsafe_allow_html=True)
        with stats_col4:
            st.markdown(html_stat("outliers", outliers, "todos os elementos", "orange"), unsafe_allow_html=True)
        st.markdown("<div class='section-head'><div><div class='section-kicker'>01 / distribuição</div><h2>Leitura dos elementos em 2026</h2></div></div>", unsafe_allow_html=True)
        # Mantém a sequência original da planilha; o catálogo global é apenas fallback.
        element_options = ordered_unique(result.element) or element_order or ["Sem dados"]
        depth_options = ordered_unique(result.depth) or ["Sem dados"]
        c1, c2 = st.columns([3,1])
        with c1:
            with st.container(key="chart_filters"):
                element_col, depth_col, crop_col, _ = st.columns([1, 1, 1, 2.4], gap="small")
                with element_col:
                    element = st.selectbox("Elemento", element_options, format_func=element_label, label_visibility="collapsed")
                with depth_col:
                    depth = st.selectbox("Profundidade", depth_options, label_visibility="collapsed")
                crop_source = result[(result.element == element) & (result.depth == depth)]
                crop_options = ["Todas"] + ordered_unique(crop_source.get("graph_crop", pd.Series(dtype=object)))
                with crop_col:
                    selected_chart_crop = st.selectbox("Lavoura", crop_options, key="vision_chart_crop", label_visibility="collapsed")
            chart = result[(result.element == element) & (result.depth == depth)].copy()
            if selected_chart_crop != "Todas":
                chart = chart[chart.graph_crop.astype(str) == str(selected_chart_crop)].copy()
            if not chart.empty:
                y_domain = current_year_axis_domain(result, element, depth)
                render_scatter(chart, y_domain=y_domain, element_name=element)
                st.markdown("<div class='section-kicker' style='margin-top:18px'>02 / posição espacial</div><h3 style='margin-top:4px'>Onde estão os pontos selecionados</h3><p class='lead' style='font-size:12px'>Use a roda do mouse para aproximar ou afastar e arraste o mapa para navegar. A imagem de satélite Esri aparece ao fundo, com o limite do SHP e os pontos analíticos sobrepostos.</p>", unsafe_allow_html=True)
                render_spatial_map(chart, polygons=selected_polygons)
        with c2:
            render_confirmed_outlier_bars(result)
        st.markdown("<div class='section-head'><div><div class='section-kicker'>02 / inspeção</div><h2>Pontos da planilha 2026</h2></div></div>", unsafe_allow_html=True)
        # Além dos outliers confirmados, a validação química pH/SMP precisa ser
        # exibida mesmo quando LOF e regressão não confirmam o ponto.
        table = select_table_alerts(result)
        # Estado visual original da tabela nativa; os três selects permanecem como filtros.
        header_filters = st.columns([1.05, 1.25, 1.15, 1.15, 1.35, 0.75])
        with header_filters[1]:
            selected_crop = st.selectbox("Lavoura", ["Todas"] + sorted(table.crop.dropna().astype(str).unique().tolist()), key="table_filter_crop", label_visibility="collapsed")
        with header_filters[2]:
            selected_depth = st.selectbox("Profundidade", ["Todas"] + sorted(table.depth.dropna().astype(str).unique().tolist()), key="table_filter_depth", label_visibility="collapsed")
        with header_filters[3]:
                selected_element = st.selectbox("Elemento", ["Todos"] + element_order, key="table_filter_element", format_func=lambda value: "Todos" if value == "Todos" else element_label(value), label_visibility="collapsed")
        with header_filters[4]:
            classification_options = ["Todas"] + sorted(table.display_status.dropna().astype(str).unique().tolist()) if "display_status" in table.columns else ["Todas"]
            selected_classification = st.selectbox("Classificação", classification_options, key="table_filter_classification", label_visibility="collapsed")
        if selected_crop != "Todas": table = table[table.crop.astype(str) == selected_crop]
        if selected_depth != "Todas": table = table[table.depth.astype(str) == selected_depth]
        if selected_element != "Todos": table = table[table.element.astype(str) == selected_element]
        if selected_classification != "Todas": table = table[table.display_status.astype(str) == selected_classification]
        st.dataframe(frame_for_display(table), column_config={"valor": st.column_config.NumberColumn("valor", format="%.2f")}, use_container_width=True, hide_index=True, height=430)


def render_site_footer() -> None:
    """Exibe a identificação do site no final de cada execução da página."""
    development_year = datetime.now(ZoneInfo("America/Sao_Paulo")).strftime("%Y")
    st.markdown(
        f"<footer style='margin-top:48px;padding:18px 0 8px;border-top:1px solid #dce1d1;text-align:center;color:#7b817a;font:500 10px IBM Plex Mono,monospace;letter-spacing:.04em'>Desenvolvido por <strong style='color:#36514d'>Brenda Andrade</strong><br><span style='font-size:9px'>{development_year}</span></footer>",
        unsafe_allow_html=True,
    )

if __name__ == "__main__":
    main()
    render_site_footer()
