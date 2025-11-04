# 반도체 뉴스 크롤링

Google News RSS를 활용한 반도체 관련 뉴스 수집 및 본문 추출 도구

## 기능

- Google News RSS에서 반도체 관련 키워드 검색
- Google News 인코딩된 링크를 실제 기사 URL로 디코딩
- BeautifulSoup을 사용한 기사 본문 추출
- 병렬 처리로 빠른 수집
- Excel 및 JSON 형태로 결과 저장

## 설치

```bash
pip install feedparser pandas beautifulsoup4 requests tqdm openpyxl
```

## 사용법

```bash
python crawling_news.py
```

## 출력 파일

- `semiconductor_news_links.xlsx`: RSS 메타데이터 (제목, 링크, 발행일 등)
- `semiconductor_articles_beautifulsoup.json`: 추출된 기사 본문
- `failed_links_beautifulsoup.txt`: 수집 실패한 링크 목록

## 수집 키워드

- "semiconductor industry OR 반도체 산업"
- "EUV lithography OR 극자외선 노광 OR ASML"

## 주요 특징

- Google News 링크 자동 디코딩
- 실패한 링크 재시도 로직
- 성공률 통계 제공
- 한국어 뉴스 우선 수집