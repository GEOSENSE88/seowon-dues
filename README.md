# 서원고 모임 회비 장부

동창 모임 회비(매달 10,000원) 납부 현황과 지출 내역을 보여 주는 웹페이지입니다.

## 장부 갱신 방법

엑셀 장부(`통장내역` 시트)를 고친 뒤:

```powershell
python build_data.py "엑셀 장부 경로.xlsx"
git add data.json
git commit -m "장부 갱신"
git push
```

1~2분 뒤 페이지에 반영됩니다.
