"""
sci99.com 화학 가격 자동 수집 → 엑셀 저장 스크립트
=====================================================
사용법:
  1. 설치: pip install playwright openpyxl
           playwright install chromium
  2. 실행: python sci99_price_auto.py
  3. 매일 자동: Windows 작업 스케줄러 등록 (아래 설명 참고)

주의: VPN 반드시 OFF 상태에서 실행!
"""

import asyncio
import openpyxl
import shutil
import tempfile
from datetime import date, datetime
from pathlib import Path
from playwright.async_api import async_playwright

# ============================================================
# ⚙️ 설정 (필요시 수정)
# ============================================================

LOGIN_ID  = "860808"
LOGIN_PW  = "860808"

# 엑셀 파일 경로 (본인 PC 경로로 수정!)
EXCEL_PATH = r"C:\Users\Samsung\Desktop\0업무\0 C3 2EH NB Price\0 내수가격 동향_주요품목_JP-1.xlsx"

# 수집할 품목 설정
PRODUCTS = [
    {
        "name": "丙烯(Propylene)",
        "url": "https://ochem.sci99.com/product/pl?navpath=62412_62422_0_12605",
        "region": "山东",
        "col_low": "B",   # 하한 열
        "col_high": "C",  # 상한 열
    },
    {
        "name": "辛醇(2-EH)",
        "url": "https://ochem.sci99.com/product/2-eh?navpath=62412_62424_0_12654",
        "region": "山东",
        "col_low": "D",
        "col_high": "E",
    },
    {
        "name": "正丁醇(NBA)",
        "url": "https://ochem.sci99.com/product/nba?navpath=62412_62424_0_12591",
        "region": "山东",
        "col_low": "F",
        "col_high": "G",
    },
    {
        "name": "丁酮(MEK)",
        "url": "https://ochem.sci99.com/product/mek?navpath=62412_62427_0_12595",
        "region": "江苏",
        "col_low": "J",
        "col_high": "K",
    },
    {
        "name": "醋酸乙酯(EA)",
        "url": "https://ochem.sci99.com/product/ethyl_acetate",
        "region": "江苏",
        "col_low": "L",
        "col_high": "M",
    },
]

# ============================================================
# 📌 엑셀에서 오늘 날짜 행 찾기
# ============================================================

def find_today_row(ws, target_date=None):
    if target_date is None:
        target_date = date.today()
    for row in range(2, ws.max_row + 1):
        cell_val = ws.cell(row=row, column=1).value
        if cell_val is None:
            continue
        if isinstance(cell_val, datetime):
            cell_val = cell_val.date()
        if isinstance(cell_val, date):
            # 연도 무시하고 월/일만 비교
            if cell_val.month == target_date.month and cell_val.day == target_date.day:
                return row
    return None

def col_letter_to_num(letter):
    result = 0
    for char in letter.upper():
        result = result * 26 + (ord(char) - ord('A') + 1)
    return result

# ============================================================
# 🌐 웹 스크래핑
# ============================================================

async def scrape_prices(target_date=None):
    if target_date is None:
        target_date = date.today()
    results = {}

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=False)  # headless=True 로 바꾸면 창 안 보임
        context = await browser.new_context()
        page = await context.new_page()

        # ── 로그인 자동 입력 + 감지 ──────────────────────────
        print("🔐 브라우저가 열립니다. 자동 로그인 시도 중...")
        await page.goto("https://ochem.sci99.com", wait_until="domcontentloaded", timeout=30000)
        await page.wait_for_timeout(2000)

        # 로그인 버튼 클릭
        try:
            await page.click("text=登录", timeout=3000)
            await page.wait_for_timeout(1500)

            # 账号密码登录 탭 클릭
            try:
                await page.click("text=账号密码登录", timeout=3000)
                await page.wait_for_timeout(1000)
            except:
                pass

            # 아이디/비번 자동 입력
            await page.fill("input[placeholder='请输入账号']", LOGIN_ID)
            await page.wait_for_timeout(500)
            await page.fill("input[placeholder='请输入密码']", LOGIN_PW)
            await page.wait_for_timeout(500)

            # 체크박스 동의
            try:
                await page.click("input[type='checkbox']", timeout=2000)
                await page.wait_for_timeout(500)
            except:
                pass

            # 핸드폰 인증 입력창 있으면 자동 입력
            try:
                await page.fill("input[placeholder*='手机']", "13916961763", timeout=2000)
                await page.wait_for_timeout(500)
            except:
                pass

            # 登录 버튼 클릭
            try:
                await page.click(".login-btn", timeout=3000)
            except:
                await page.click("button:has-text('登录')", timeout=3000)
            await page.wait_for_timeout(2000)
            print("  ✅ 자동 입력 완료! 로그인 감지 대기 중...")

        except Exception as e:
            print(f"  ⚠️ 자동 입력 실패 ({e})")
            print("  👉 브라우저 창에서 직접 로그인해주세요!")
            print("     계정: 860808 / 비번: 860808")

        print("  ⏳ 로그인 완료를 자동 감지 중... (최대 60초)")

        # 로그인 완료 자동 감지 (최대 60초 대기)
        login_confirmed = False
        for i in range(60):
            await page.wait_for_timeout(1000)
            page_text = await page.inner_text("body")
            # 로그인 성공 징표: 退出(로그아웃버튼), 我的(마이페이지), 860808(아이디)
            if any(kw in page_text for kw in ["退出", "我的账户", "860808", "个人中心"]):
                login_confirmed = True
                print(f"  ✅ 로그인 감지됨! ({i+1}초 소요)")
                break
            if i % 10 == 9:
                print(f"  ⏳ 아직 대기 중... ({i+1}초 경과, 로그인 후 기다려주세요)")

        if not login_confirmed:
            print("  ⚠️ 60초 내 로그인 감지 못했습니다. 그래도 진행합니다...")
        
        await page.wait_for_timeout(2000)

        # ── 각 품목 가격 수집 ────────────────────────────────
        for product in PRODUCTS:
            print(f"\n📦 {product['name']} 수집 중...")
            try:
                await page.goto(product["url"], wait_until="domcontentloaded", timeout=30000)
                await page.wait_for_timeout(2000)

                # 가격 테이블에서 해당 지역 행 찾기
                # 테이블 구조: 市场名称 | 날짜 | 涨跌 | 曲线图
                rows = await page.query_selector_all("table tr, .price-table tr, .market-price tr")

                price_found = False
                for row in rows:
                    text = await row.inner_text()
                    if product["region"] in text:
                        # 가격 셀 찾기 (XXXX-XXXX 형태)
                        cells = await row.query_selector_all("td")
                        for cell in cells:
                            cell_text = (await cell.inner_text()).strip()
                            # 가격 패턴: 숫자-숫자
                            import re
                            match = re.search(r'(\d{3,6})-(\d{3,6})', cell_text)
                            if match:
                                low  = int(match.group(1))
                                high = int(match.group(2))
                                results[product["name"]] = {
                                    "low": low,
                                    "high": high,
                                    "col_low": product["col_low"],
                                    "col_high": product["col_high"],
                                }
                                print(f"  ✅ {product['region']}: {low} - {high}")
                                price_found = True
                                break
                    if price_found:
                        break

                if not price_found:
                    # 페이지 전체 텍스트에서 가격 패턴 찾기 (백업)
                    import re
                    content = await page.content()
                    # 지역명 주변의 가격 패턴 검색
                    region = product["region"]
                    pattern = rf'{region}[^0-9]*(\d{{4,5}})-(\d{{4,5}})'
                    match = re.search(pattern, content)
                    if match:
                        low  = int(match.group(1))
                        high = int(match.group(2))
                        results[product["name"]] = {
                            "low": low,
                            "high": high,
                            "col_low": product["col_low"],
                            "col_high": product["col_high"],
                        }
                        print(f"  ✅ (백업) {region}: {low} - {high}")
                    else:
                        print(f"  ❌ 가격을 찾지 못했습니다. 수동 확인 필요!")

            except Exception as e:
                print(f"  ❌ 오류: {e}")

        await browser.close()

    return results

# ============================================================
# 📊 엑셀 저장
# ============================================================

def save_to_excel(results, target_date=None):
    if target_date is None:
        target_date = date.today()
    excel_path = Path(EXCEL_PATH)
    if not excel_path.exists():
        print(f"\n❌ 엑셀 파일을 찾을 수 없습니다: {EXCEL_PATH}")
        print("   EXCEL_PATH 를 올바른 경로로 수정해주세요!")
        return

    print(f"\n📊 엑셀 저장 중: {excel_path.name}")
    wb = openpyxl.load_workbook(str(excel_path))

    # 현재 연도 시트 선택
    year_str = str(date.today().year)
    if year_str in wb.sheetnames:
        ws = wb[year_str]
    else:
        ws = wb.active
    print(f"  시트: {ws.title}")

    # 오늘 날짜 행 찾기
    today_row = find_today_row(ws, target_date)
    if today_row is None:
        print(f"  ❌ 날짜({target_date}) 행을 찾지 못했습니다!")
        return

    print(f"  오늘 날짜 행: {today_row}행")

    # 값 입력
    for name, data in results.items():
        col_low  = col_letter_to_num(data["col_low"])
        col_high = col_letter_to_num(data["col_high"])
        ws.cell(row=today_row, column=col_low).value  = data["low"]
        ws.cell(row=today_row, column=col_high).value = data["high"]
        print(f"  ✅ {name}: {data['low']} / {data['high']} → {data['col_low']}{today_row}/{data['col_high']}{today_row}")

    # 임시 파일에 저장 후 원본 덮어쓰기 (엑셀 열려있어도 OK)
    try:
        wb.save(str(excel_path))
        print(f"\n🎉 완료! 엑셀 저장됨: {excel_path.name}")
        print(f"   저장 시간: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    except PermissionError:
        tmp_path = str(excel_path).replace('.xlsx', '_임시저장.xlsx')
        wb.save(tmp_path)
        print(f"\n⚠️  엑셀 파일이 열려있어서 임시 파일로 저장했습니다!")
        print(f"   📁 임시 파일: {tmp_path}")
        print(f"   👉 엑셀 닫은 후 임시파일 → 원본으로 복사해주세요.")
        print(f"   (또는 다음 실행 시 엑셀 먼저 닫아주세요)")

# ============================================================
# 🚀 메인 실행
# ============================================================

async def main():
    print("=" * 50)
    print("  sci99 화학가격 자동수집 시작")
    print(f"  실행 시간: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("  ⚠️  VPN이 꺼져 있는지 확인하세요!")
    print("=" * 50)

    # 저장할 날짜 입력
    print("\n📅 저장할 날짜를 입력하세요")
    print("   (그냥 Enter 치면 오늘 날짜 자동 입력)")
    date_input = input("   날짜 입력 (예: 2026-03-06): ").strip()
    
    if date_input == "":
        target_date = date.today()
        print(f"   → 오늘 날짜 사용: {target_date}")
    else:
        try:
            target_date = datetime.strptime(date_input, "%Y-%m-%d").date()
            print(f"   → 입력 날짜 사용: {target_date}")
        except:
            print("   ❌ 날짜 형식 오류! 오늘 날짜로 대신 사용합니다.")
            target_date = date.today()

    results = await scrape_prices(target_date)

    if results:
        save_to_excel(results, target_date)
    else:
        print("\n❌ 수집된 데이터가 없습니다.")

if __name__ == "__main__":
    asyncio.run(main())


# ============================================================
# 📅 매일 자동 실행 설정 방법 (Windows)
# ============================================================
# 1. Windows 검색 → "작업 스케줄러" 열기
# 2. 작업 만들기 클릭
# 3. 일반: 이름 = "sci99 가격수집"
# 4. 트리거: 매일 오후 4:00
# 5. 동작: 프로그램 시작
#    - 프로그램: python.exe 경로
#      (예: C:\Users\사용자명\AppData\Local\Programs\Python\Python311\python.exe)
#    - 인수: "C:\경로\sci99_price_auto.py"
# 6. 저장
