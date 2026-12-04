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

## 엑셀에 옮기기 전 앱 입금 반영

`manual.json`의 `extraTx`에 입금을 적고 `safebox.balance`에 세이프박스 잔액을 적은 뒤 위 명령을 실행합니다.
나중에 엑셀에 같은 날짜·이름·금액이 들어가면 중복되지 않게 자동으로 건너뜁니다.
