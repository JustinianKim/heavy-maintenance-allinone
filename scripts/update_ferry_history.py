#!/usr/bin/env python3
"""
제주항공 공수비행(7C*M / JJA*M) 자동 수집 스크립트 (GitHub Actions 전용)
- 무료 공개 ADS-B API(api.adsb.lol)로 제주항공 전체 기번의 실시간 운항 상태를 조회
- 공수편(7C*M / JJA*M) 감지 시 ferry_history.json에 자동 등록 ('비행중')
- 착륙 후 일정 시간(20분) 이상 신호 미수신 시 자동으로 '종료' 상태 전환
- 기록에 실제 변동이 있을 때만 ferry_history.json을 갱신하여 불필요한 커밋 방지
"""

import json
import math
import re
import time
import urllib.error
import urllib.request
from datetime import datetime, timedelta, timezone
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
INDEX_HTML_PATH = ROOT_DIR / "index.html"
HISTORY_PATH = ROOT_DIR / "ferry_history.json"

KST = timezone(timedelta(hours=9))
MAX_RECORDS = 50
COMPLETION_GRACE_MINUTES = 20
DUPLICATE_FLIGHT_WINDOW_HOURS = 6
FERRY_CALLSIGN_RE = re.compile(r"^(JJA|7C)[A-Z0-9]*M$")

FALLBACK_TAILS = [
    "HL7213", "HL8031", "HL8032", "HL8034", "HL8050", "HL8051", "HL8061", "HL8062",
    "HL8063", "HL8064", "HL8087", "HL8089", "HL8090", "HL8234", "HL8260", "HL8261",
    "HL8295", "HL8296", "HL8301", "HL8302", "HL8303", "HL8304", "HL8305", "HL8316",
    "HL8317", "HL8318", "HL8321", "HL8322", "HL8331", "HL8332", "HL8333", "HL8334",
    "HL8335", "HL8336", "HL8337", "HL8339", "HL8523", "HL8524", "HL8527", "HL8539",
    "HL8552", "HL8553", "HL8554", "HL8555", "HL8592", "HL8593", "HL8594", "HL8719",
    "HL8739", "HL8740", "HL8765", "HL8766",
]

# 주요 국내 공항 및 제주항공 중정비(MRO) 기지 좌표 (IATA: (lat, lon))
AIRPORTS = {
    "ICN": (37.4602, 126.4407),
    "GMP": (37.5583, 126.7906),
    "PUS": (35.1796, 128.9382),
    "CJU": (33.5113, 126.4930),
    "TAE": (35.8941, 128.6589),
    "CJJ": (36.7166, 127.4991),
    "MWX": (34.9914, 126.3828),
    "TNA": (36.8572, 117.2160),  # 지난 (STAECO MRO)
    "TAO": (36.3661, 120.0972),  # 칭다오 자오둥
    "XMN": (24.5440, 118.1277),  # 샤먼 (HAECO MRO)
    "PVG": (31.1443, 121.8083),  # 상하이 푸동
    "SHA": (31.1979, 121.3363),  # 상하이 훙차오
    "PEK": (40.0799, 116.6031),  # 베이징 (AMECO)
    "CAN": (23.3924, 113.2988),  # 광저우 (GAMECO)
    "WEH": (37.1871, 122.2288),  # 웨이하이
    "YNT": (37.6594, 120.9781),  # 옌타이
    "DLC": (38.9657, 121.5386),  # 다롄
    "HRB": (45.6234, 126.2503),  # 하얼빈
    "YNJ": (42.8828, 129.4513),  # 옌지
    "HKG": (22.3080, 113.9185),  # 홍콩
    "TPE": (25.0797, 121.2342),  # 타이베이
    "MNL": (14.5086, 121.0194),  # 마닐라 (LTP MRO)
    "CRK": (15.1860, 120.5603),  # 클라크
    "CEB": (10.3075, 123.9794),  # 세부
    "SIN": (1.3644, 103.9915),   # 싱가포르
    "CGK": (-6.1256, 106.6559),  # 자카르타 (GMF MRO)
    "HAN": (21.2212, 105.8072),  # 하노이
    "SGN": (10.8188, 106.6519),  # 호치민
    "NRT": (35.7720, 140.3929),  # 나리타
    "KIX": (34.4347, 135.2441),  # 간사이
    "FUK": (33.5859, 130.4510),  # 후쿠오카
    "NGO": (34.8584, 136.8054),  # 나고야
    "CTS": (42.7752, 141.6924),  # 신치토세
}


def load_fleet_tails() -> list[str]:
    try:
        html = INDEX_HTML_PATH.read_text(encoding="utf-8")
        m = re.search(r"const DEFAULT_AIRCRAFT_STATUS\s*=\s*\{(.*?)\};", html, re.S)
        if m:
            tails = sorted(set(re.findall(r"HL[0-9]{4}", m.group(1))))
            if tails:
                return tails
    except Exception as exc:
        print(f"[WARN] Failed to parse tails from index.html: {exc}")
    return list(FALLBACK_TAILS)


def haversine_km(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    r = 6371.0
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp = math.radians(lat2 - lat1)
    dl = math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2 * r * math.asin(math.sqrt(a))


def nearest_airport(lat, lon, max_km: float = 160.0) -> str | None:
    if lat is None or lon is None:
        return None
    best_code = None
    best_dist = float("inf")
    for code, (alat, alon) in AIRPORTS.items():
        d = haversine_km(float(lat), float(lon), alat, alon)
        if d < best_dist:
            best_dist = d
            best_code = code
    return best_code if best_dist <= max_km else None


def fetch_json(url: str, timeout: int = 15) -> dict | None:
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": "JejuAir-HeavyMaintenance-FerryTracker/1.0",
            "Accept": "application/json",
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except (urllib.error.URLError, TimeoutError, json.JSONDecodeError) as exc:
        print(f"[WARN] Request failed ({url}): {exc}")
        return None


def fetch_route_airports(callsign: str, lat, lon) -> tuple[str | None, str | None]:
    if not callsign or lat is None or lon is None:
        return None, None
    payload = json.dumps({"planes": [{"callsign": callsign, "lat": lat, "lng": lon}]}).encode("utf-8")
    req = urllib.request.Request(
        "https://api.adsb.lol/api/0/routeset",
        data=payload,
        method="POST",
        headers={
            "User-Agent": "JejuAir-HeavyMaintenance-FerryTracker/1.0",
            "Content-Type": "application/json",
            "Accept": "application/json",
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=10) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            if isinstance(data, list) and data:
                entry = data[0]
                airports = entry.get("_airports") or []
                if len(airports) >= 2:
                    orig = airports[0].get("iata") or airports[0].get("icao")
                    dest = airports[-1].get("iata") or airports[-1].get("icao")
                    return orig, dest
    except Exception:
        pass
    return None, None


def normalize_flight_no(callsign: str) -> str:
    cs = callsign.strip().upper()
    if cs.startswith("JJA"):
        return "7C" + cs[3:]
    return cs


def parse_iso(ts: str | None) -> datetime | None:
    if not ts:
        return None
    try:
        return datetime.fromisoformat(ts)
    except ValueError:
        return None


def fetch_active_ferry_flights(tails: list[str]) -> list[dict]:
    active = []
    seen_keys = set()
    chunk_size = 25

    for idx in range(0, len(tails), chunk_size):
        chunk = tails[idx : idx + chunk_size]
        url = f"https://api.adsb.lol/v2/reg/{','.join(chunk)}"
        data = fetch_json(url)
        if not data or not isinstance(data.get("ac"), list):
            continue

        for ac in data["ac"]:
            raw_cs = str(ac.get("flight") or "").strip().upper()
            tail = str(ac.get("r") or "").strip().upper()
            if not raw_cs or not FERRY_CALLSIGN_RE.match(raw_cs):
                continue

            key = (tail, raw_cs)
            if key in seen_keys:
                continue
            seen_keys.add(key)

            active.append(
                {
                    "callsign": raw_cs,
                    "flightNo": normalize_flight_no(raw_cs),
                    "tail": tail,
                    "lat": ac.get("lat"),
                    "lon": ac.get("lon"),
                    "alt": ac.get("alt_baro"),
                    "gs": ac.get("gs"),
                }
            )

        if idx + chunk_size < len(tails):
            time.sleep(0.5)

    return active


def load_history() -> dict:
    if HISTORY_PATH.exists():
        try:
            data = json.loads(HISTORY_PATH.read_text(encoding="utf-8"))
            if isinstance(data, dict) and isinstance(data.get("records"), list):
                return data
        except Exception as exc:
            print(f"[WARN] Could not read existing history: {exc}")
    return {"updatedAt": None, "records": []}


def main() -> int:
    now_utc = datetime.now(timezone.utc)
    now_kst = now_utc.astimezone(KST)

    tails = load_fleet_tails()
    print(f"[INFO] Checking {len(tails)} Jeju Air tails via api.adsb.lol...")

    history = load_history()
    records: list[dict] = history.get("records", [])
    before_snapshot = json.dumps(records, ensure_ascii=False, sort_keys=True)

    active_flights = fetch_active_ferry_flights(tails)
    print(f"[INFO] Active ferry flights detected: {len(active_flights)}")

    active_keys = set()

    for af in active_flights:
        tail = af["tail"]
        flight_no = af["flightNo"]
        callsign = af["callsign"]
        lat = af["lat"]
        lon = af["lon"]
        active_keys.add((tail, flight_no))

        # Find an existing active (or recently seen within window) record for same tail + flightNo
        matched = None
        for rec in records:
            if rec.get("tail") == tail and rec.get("flightNo") == flight_no:
                if rec.get("status") == "비행중":
                    matched = rec
                    break
                last_seen = parse_iso(rec.get("lastSeenUtc"))
                if last_seen and (now_utc - last_seen) <= timedelta(hours=DUPLICATE_FLIGHT_WINDOW_HOURS):
                    matched = rec
                    break

        route_orig, route_dest = fetch_route_airports(callsign, lat, lon)
        near_apt = nearest_airport(lat, lon)

        if matched:
            matched["status"] = "비행중"
            matched["callsign"] = callsign
            matched["lastSeenUtc"] = now_utc.isoformat()
            if lat is not None and lon is not None:
                matched["lastLat"] = round(float(lat), 4)
                matched["lastLon"] = round(float(lon), 4)
            if route_orig and matched.get("origin") in (None, "", "출발지 미상", "공역"):
                matched["origin"] = route_orig
            if route_dest:
                matched["dest"] = route_dest
            matched["sta"] = "-"
            print(f"[UPDATE] {flight_no} ({tail}) still airborne -> {matched.get('origin')} -> {matched.get('dest')}")
        else:
            origin = route_orig or near_apt or "출발지 미상"
            dest = route_dest or "비행중"
            rec_id = f"auto-{flight_no}-{tail}-{now_kst.strftime('%Y%m%d%H%M')}"
            new_rec = {
                "id": rec_id,
                "flightNo": flight_no,
                "callsign": callsign,
                "tail": tail,
                "origin": origin,
                "dest": dest,
                "status": "비행중",
                "date": now_kst.strftime("%Y-%m-%d"),
                "std": now_kst.strftime("%H:%M"),
                "sta": "-",
                "purpose": "ADS-B 자동 감지",
                "auto": True,
                "firstSeenUtc": now_utc.isoformat(),
                "lastSeenUtc": now_utc.isoformat(),
            }
            if lat is not None and lon is not None:
                new_rec["lastLat"] = round(float(lat), 4)
                new_rec["lastLon"] = round(float(lon), 4)
            records.insert(0, new_rec)
            print(f"[NEW] {flight_no} ({tail}) detected: {origin} -> {dest}")

    # Transition flights that disappeared for >= COMPLETION_GRACE_MINUTES to '종료'
    for rec in records:
        if rec.get("status") != "비행중":
            continue
        key = (rec.get("tail"), rec.get("flightNo"))
        if key in active_keys:
            continue

        last_seen = parse_iso(rec.get("lastSeenUtc")) or now_utc
        if (now_utc - last_seen) >= timedelta(minutes=COMPLETION_GRACE_MINUTES):
            rec["status"] = "종료"
            last_kst = last_seen.astimezone(KST)
            rec["sta"] = last_kst.strftime("%H:%M")
            if rec.get("dest") in (None, "", "비행중", "실시간 추적"):
                inferred_dest = nearest_airport(rec.get("lastLat"), rec.get("lastLon"), max_km=180.0)
                rec["dest"] = inferred_dest or "도착 완료"
            print(f"[DONE] {rec.get('flightNo')} ({rec.get('tail')}) completed at {rec['sta']} ({rec['dest']})")

    # Keep newest MAX_RECORDS sorted by date + std descending
    records.sort(
        key=lambda r: (
            0 if r.get("status") == "비행중" else 1,
            -(parse_iso(r.get("lastSeenUtc")) or datetime.min.replace(tzinfo=timezone.utc)).timestamp(),
        )
    )
    records = records[:MAX_RECORDS]

    after_snapshot = json.dumps(records, ensure_ascii=False, sort_keys=True)
    if before_snapshot != after_snapshot:
        output = {
            "updatedAt": now_kst.isoformat(timespec="seconds"),
            "records": records,
        }
        HISTORY_PATH.write_text(json.dumps(output, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        print(f"[SAVED] Updated {HISTORY_PATH.name} ({len(records)} records)")
    else:
        print("[NOOP] No ferry flight changes detected; ferry_history.json untouched.")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
