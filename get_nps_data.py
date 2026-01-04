import os
import requests
import pandas as pd
import time
from openpyxl import load_workbook

# --- Configuration (지정된 값 유지) ---
# !!! 경고: 이 서비스 키는 예시이며, 실제 data.go.kr에서 발급받은 키를 사용해야 합니다.
service_key = "32cb80a889f56c556e611a70ba87b69612f3297f85ed74581a222364711f8c8f"
base_url = "https://api.odcloud.kr/api"
# 요청하신 신규 API 경로
api_url = "/15083277/v1/uddi:06b329ca-54a4-47f8-8c8f-8268d61c7d7c"
page = 1
per_page = 4500

output_filename = "downloaded_data_appended.xlsx"


def fetch_all():
    """
    page/per_page 설정을 그대로 사용하여 10,000건씩 엑셀에 append 저장하며 모든 페이지를 순회합니다.
    """
    collected = []
    current_page = page
    full_url = base_url + api_url

    print("데이터 다운로드를 시작합니다...")
    while True:
        params = {"page": current_page, "perPage": per_page, "serviceKey": service_key}
        try:
            print(f"{current_page} 페이지 요청 중... (임시 누적 {len(collected)}건)")
            res = requests.get(full_url, params=params, timeout=30)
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
            print("더 이상 받을 데이터가 없습니다.")
            break

        collected.extend(items)

        # 10,000건씩 저장
        if len(collected) >= 10*per_page:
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


def save_to_excel(data):
    """
    모든 수집 데이터를 한 번에 엑셀 파일로 저장합니다.
    """
    if not data:
        print("저장할 데이터가 없습니다.")
        return

    df = pd.DataFrame(data)

    try:
        df.to_excel(output_filename, index=False, engine="openpyxl")
        print(f"'{output_filename}' 파일로 저장 완료 ({len(df)}건).")
    except Exception as exc:
        print(f"엑셀 저장 실패: {exc}. CSV로 백업합니다.")
        df.to_csv("backup_data.csv", index=False)
        print("backup_data.csv 로 저장했습니다.")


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
        fetch_all()
