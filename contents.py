import requests

CLIENT_ID = "AvNig9fgyKtuz5gQ1ejx"
CLIENT_SECRET = "mPSQZav_Vx"

# 네이버 블로그 검색 API 주소
url = "https://openapi.naver.com/v1/search/blog.json"
headers = {
    "X-Naver-Client-Id": CLIENT_ID,
    "X-Naver-Client-Secret": CLIENT_SECRET
}
params = {
    "query": "주택담보대출",
    "display": 5
}

print("API 요청을 보냅니다...")
response = requests.get(url, headers=headers, params=params)

print(f"상태 코드 (Status Code): {response.status_code}")
print("-" * 50)
print("응답 내용 (Response):")
print(response.text)
