import os
import requests
import pandas as pd
import time
from openpyxl import load_workbook

# --- Configuration ---
service_key = "32cb80a889f56c556e611a70ba87b69612f3297f85ed74581a222364711f8c8f"
base_url = "https://api.odcloud.kr/api"
page = 1
# 일부 연월 API는 perPage가 크면 빈 응답을 돌려주므로 1000 이하로 제한
per_page = 1000
pages_to_save = 100
api_list_path = "국민연금 가입 사업장 내역 연월 API.xlsx"
output_dir = "국민연금 가입 사업장 내역"


def fetch_all(api_url: str, output_filename: str):
    """
    주어진 api_url을 사용해 페이지를 순회하며 데이터를 수집/저장합니다.
    """
    collected = []
    current_page = page
    full_url = base_url + api_url

    print("데이터 다운로드를 시작합니다...")
    while True:
        params = {"page": current_page, "perPage": per_page, "serviceKey": service_key}
        try:
            print(f"{current_page} 페이지 요청 중... (임시 누적 {len(collected)}건)")
            res = requests.get(full_url, params=params, timeout=30, headers={"accept": "application/json"})
            res.raise_for_status()
            payload = res.json()
        except requests.exceptions.RequestException as exc:
            print(f"요청 실패: {exc}. 5초 후 재시도합니다.")
            time.sleep(5)
            continue
        except ValueError:
            print(f"JSON 디코딩 실패. 응답: {res.text}")
            break

        items = payload.get("data", [])
        if not items:
            msg = payload.get("msg") or payload.get("message")
            if msg:
                print(f"데이터가 없습니다. API 응답 메시지: {msg}")
            else:
                print(f"데이터가 없습니다. 응답: {payload}")
            break

        collected.extend(items)

        # 10,000건씩 저장
        if len(collected) >=pages_to_save*per_page:
            save_chunk_to_excel(collected, output_filename)
            collected = []

        # 마지막 페이지라면 중단
        if payload.get("currentCount", per_page) < per_page:
            print("마지막 페이지에 도달했습니다.")
            break

        current_page += 1
        time.sleep(0.3)  # 서버 부하 방지

    # 잔여 데이터 저장
    if collected:
        print(f"남은 {len(collected)}건을 저장합니다.")
        save_chunk_to_excel(collected, output_filename)

    print("모든 페이지 처리를 마쳤습니다.")


def save_to_excel(data, filename):
    """
    모든 수집 데이터를 한 번에 엑셀 파일로 저장합니다.
    """
    if not data:
        print("저장할 데이터가 없습니다.")
        return

    df = pd.DataFrame(data)

    try:
        df.to_excel(filename, index=False, engine="openpyxl")
        print(f"'{filename}' 파일로 저장 완료 ({len(df)}건).")
    except Exception as exc:
        backup_name = f"{os.path.splitext(filename)[0]}_backup.csv"
        print(f"엑셀 저장 실패: {exc}. CSV로 백업합니다 ({backup_name}).")
        df.to_csv(backup_name, index=False)


def save_chunk_to_excel(data_chunk, filename):
    """
    DataFrame을 생성해 파일이 없으면 새로 만들고, 있으면 이어붙입니다.
    """
    if not data_chunk:
        print("저장할 데이터가 없습니다.")
        return

    df = pd.DataFrame(data_chunk)

    file_exists = os.path.isfile(filename)

    try:
        if not file_exists:
            df.to_excel(filename, index=False, engine="openpyxl")
            print(f"'{filename}' 새 파일로 {len(df)}건 저장 완료.")
        else:
            # 기존 워크북에서 마지막 행을 얻어 append
            wb = load_workbook(filename)
            target_sheet = wb.active.title
            startrow = wb.active.max_row
            wb.close()
            with pd.ExcelWriter(filename, mode="a", engine="openpyxl", if_sheet_exists="overlay") as writer:
                df.to_excel(writer, sheet_name=target_sheet, startrow=startrow, index=False, header=False)
            print(f"'{filename}'에 {len(df)}건을 이어서 저장했습니다.")
    except Exception as exc:
        print(f"엑셀 저장 실패: {exc}. CSV로 백업합니다.")
        df.to_csv("backup_data.csv", mode="a", index=False, header=not file_exists)
        print("backup_data.csv 로 저장했습니다.")


if __name__ == "__main__":
    if service_key == "YOUR_SERVICE_KEY" or not service_key:
        print("!!! [중요] 'get_nps_data.py' 파일 상단의 'service_key' 변수에 실제 발급받은 서비스 키를 입력해주세요.")
    else:
        os.makedirs(output_dir, exist_ok=True)
        try:
            api_df = pd.read_excel(api_list_path)
        except FileNotFoundError:
            print(f"API 목록 파일을 찾을 수 없습니다: {api_list_path}")
            raise SystemExit(1)
        except Exception as exc:
            print(f"API 목록을 불러오는 중 오류가 발생했습니다: {exc}")
            raise SystemExit(1)

        for _, row in api_df.iterrows():
            api_value = row.get("API", "")
            date_value = row.get("날짜", "")

            if pd.isna(api_value) or not str(api_value).strip():
                print("API 값이 비어 있어 건너뜁니다.")
                continue

            if pd.isna(date_value) or not str(date_value).strip():
                print("날짜 값이 비어 있어 건너뜁니다.")
                continue

            api_path = str(api_value).strip()
            date_label = str(date_value).strip()

            output_filename = os.path.join(output_dir, f"{date_label} 국민연금 가입 사업장 내역.xlsx")
            print(f"\n[처리 시작] 날짜: {date_label}, 파일: {output_filename}")
            fetch_all(api_path, output_filename)
