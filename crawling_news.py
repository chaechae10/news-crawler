'''
    반도체 관련 뉴스 기사 자동 크롤러
        - 1단계 : 구글 뉴스 RSS에서 관련 뉴스 링크 수집 + 실제 언론사 URL 변환
        - 2단계 : BeautifulSoup으로 본문 크롤링
'''

# 기본 라이브러리 임포트
import feedparser
import pandas as pd
from urllib.parse import quote
import requests
from bs4 import BeautifulSoup
import json
import time
from tqdm import tqdm
import os
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.common.exceptions import TimeoutException, WebDriverException

# 1단계: RSS 수집 및 실제 기사 URL 정제
keywords = (
    # 산업 전반
    [
        "반도체 산업 OR semiconductor industry OR chip industry OR semiconductor ecosystem",
        "semiconductor market OR 반도체 시장 OR chip market OR chip economy",
        "semiconductor supply chain OR 반도체 공급망 OR chip supply chain"
    ]
    +
    #  기술·공정·장비
    [
        "EUV lithography OR DUV lithography OR 극자외선 노광 OR lithography machine OR ASML",
        "etching OR 증착 OR CMP OR cleaning process OR plasma etching",
        "semiconductor metrology OR wafer inspection OR overlay measurement"
    ]
    +
    #  설계·아키텍처
    [
        "semiconductor design OR 칩 설계 OR chip architecture",
        "EDA tools OR electronic design automation OR 반도체 설계자동화",
        "IP core OR SoC design OR ASIC OR FPGA OR custom chip design",
        "chiplet OR heterogeneous computing OR 칩렛 OR multi-die packaging",
        "semiconductor simulation OR chip verification OR design validation",
        "semiconductor standard cell OR circuit layout",
    ]
    +
    #  시장·경제·비즈니스
    [
        "semiconductor market trend OR 반도체 경기 OR semiconductor outlook",
        "semiconductor investment OR 반도체 투자 OR capital spending OR fab expansion",
        "semiconductor stock OR 반도체 주가 OR chip sector OR stock market"
    ]
    +
    # 🏛️ 정책·지정학·국가 전략
    [
        "CHIPS Act OR semiconductor policy OR 반도체 법안 OR semiconductor subsidy",
        "semiconductor geopolitics OR 반도체 지정학 OR chip war OR tech rivalry",
        "semiconductor export control OR 수출 통제 OR tech sanctions"
    ]
    +
    #  기업·생태계
    [
        "삼성전자 OR Samsung Electronics semiconductor -야구 -병원 -라이온즈",
        "SK하이닉스 OR SK hynix semiconductor",
        "TSMC OR Taiwan Semiconductor Manufacturing Company"
     ]
)
regions = [{"hl": "ko", "gl": "KR", "ceid": "KR:ko"}]
articles = []

# Selenium 드라이버 설정
def build_driver():
    chrome_options = Options()
    chrome_options.add_argument("--headless=new")
    chrome_options.add_argument("--disable-gpu")
    chrome_options.add_argument("--no-sandbox")
    chrome_options.add_argument("--disable-dev-shm-usage")
    chrome_options.add_argument("--window-size=1920x1080")
    drv = webdriver.Chrome(options=chrome_options)
    drv.set_page_load_timeout(15)
    drv.set_script_timeout(15)
    return drv

# 전역 드라이버 
driver = build_driver()

def extract_real_url_with_selenium(google_url):
    """Google News RSS 기사 링크를 실제 언론사 URL로 변환"""
    global driver
    max_attempts = 3
    for attempt in range(1, max_attempts + 1):
        try:
            driver.get(google_url)
            time.sleep(1.5)
            real_url = driver.current_url
            print(f"실제 기사 URL: {real_url}")
            return real_url
        except (TimeoutException, WebDriverException, Exception) as e:
            print(f" Selenium 오류 (시도 {attempt}/{max_attempts}): {e}")
            try:
                driver.quit()
            except Exception:
                pass
            try:
                driver = build_driver()
            except Exception as e2:
                print(f" 드라이버 재생성 실패: {e2}")
            continue
    print("모든 재시도 실패 → 원본 링크 반환(후속 단계에서 처리)")
    return google_url

print("[1단계 시작] Google News RSS 크롤링 및 URL 정제")

for region in regions:
    for kw in keywords:
        query = quote(kw)
        url = f"https://news.google.com/rss/search?q={query}&hl={region['hl']}&gl={region['gl']}&ceid={region['ceid']}"
        print(f"\n🔍 [{region['gl']}] '{kw}' 검색 중 → {url}")

        feed = feedparser.parse(url)
        print(f" RSS 피드에서 {len(feed.entries)}개 항목 감지")

        for entry in feed.entries:
            print(f"\n📄 제목: {entry.title}")
            real_link = extract_real_url_with_selenium(entry.link)

            articles.append({
                "keyword": kw,
                "title": entry.title,
                "link": real_link,
                "published": entry.get("published", None),
                "category": entry.get("tags", [{"term": "General"}])[0]["term"]
                    if "tags" in entry else "General"
            })

# 브라우저 종료
try:
    driver.quit()
except Exception:
    pass

# 결과 저장
save_folder = "/Users/chaeyeon/Downloads/crawling"
os.makedirs(save_folder, exist_ok=True)
rss_excel = os.path.join(save_folder, "semiconductor_news_links_real.xlsx")

df = pd.DataFrame(articles).drop_duplicates(subset=["link"])
df.to_excel(rss_excel, index=False, engine="openpyxl")

print(f"\n 1단계 완료: 실제 기사 URL {len(df)}개 저장 → {rss_excel}")

# 🧾 2단계: BeautifulSoup으로 본문 추출
def extract_article_text(url):
    """BeautifulSoup으로 기사 본문 텍스트 추출"""
    try:
        print(f"\n [{url}] 접근 중...")
        headers = {"User-Agent": "Mozilla/5.0"}
        resp = requests.get(url, headers=headers, timeout=10)
        if resp.status_code != 200:
            print(f"⚠️ 접근 실패 ({resp.status_code}): {url}")
            return None

        soup = BeautifulSoup(resp.text, "html.parser")

        candidates = [
            {"tag": "article"},
            {"tag": "div", "attrs": {"id": "articleBody"}},
            {"tag": "div", "attrs": {"class": "article-body"}},
            {"tag": "div", "attrs": {"class": "news_body"}},
            {"tag": "div", "attrs": {"id": "dic_area"}},  
            {"tag": "section", "attrs": {"class": "article-view-content"}}, 
        ]

        for c in candidates:
            container = soup.find(c["tag"], attrs=c.get("attrs"))
            if container:
                paragraphs = container.find_all("p")
                text = "\n".join(p.get_text().strip() for p in paragraphs)
                if len(text) > 300:
                    print(f"본문 추출 성공 (길이 {len(text)}자)")
                    return text
                else:
                    print(f"⚠️ 본문 짧음 (길이 {len(text)}자) → 다음 후보 확인")

        all_p = soup.find_all("p")
        text = "\n".join(p.get_text().strip() for p in all_p)
        print(f"🔎 fallback <p> 사용 ({len(all_p)}개)")
        return text if len(text) > 100 else None

    except Exception as e:
        print(f"⚠️ 본문 추출 오류: {e} ({url})")
        return None

# 본문 크롤링 수행
results = []
failed = []

print("\n🚀 [2단계 시작] 본문 추출 중...")
for i, row in tqdm(df.iterrows(), total=len(df), desc="📄 본문 수집 중"):
    print(f"\n==================== [{i+1}/{len(df)}] ====================")
    print(f" 제목: {row['title']}")
    print(f" URL: {row['link']}")

    text = extract_article_text(row["link"])
    if text:
        results.append({
            "keyword": row["keyword"],
            "title": row["title"],
            "url": row["link"],
            "published": row["published"],
            "category": row["category"],
            "text": text
        })
    else:
        failed.append(row["link"])
    time.sleep(1.0)

# 결과 저장
json_path = os.path.join(save_folder, "semiconductor_articles_bs4.json")
failed_path = os.path.join(save_folder, "failed_links_bs4.txt")

with open(json_path, "w", encoding="utf-8") as f:
    json.dump(results, f, ensure_ascii=False, indent=2)

with open(failed_path, "w", encoding="utf-8") as f:
    f.write("\n".join(failed))

print("\n" + "=" * 70)
print(f" 본문 + 카테고리 추출 완료! {len(results)}개 기사 저장 → {json_path}")
print(f" 수집 실패: {len(failed)}건 → failed_links_bs4.txt에 기록됨")
print("=" * 70)