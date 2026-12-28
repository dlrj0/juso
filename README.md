# 현장조사 동선 정리

주소 목록을 카카오 지도에 표시하고 방문 동선을 정리하는 웹 페이지입니다.

- 사이트: https://ju-so.vercel.app

## 구성

| 파일 | 내용 |
|---|---|
| `index.html` | 사이트 전체 (Vercel 배포) |
| `server/worker.js` | API 중계 서버 (Cloudflare Worker `juso-api`) |
| `server/wrangler.toml` | 서버 배포 설정 |

## 키 관리

- 카카오 REST API 키와 TMAP 키는 **이 저장소에 없습니다.** Cloudflare Worker의 비밀값에만 있습니다.
- `index.html`의 카카오 JavaScript 키는 브라우저에 노출되는 키입니다. 카카오 콘솔의 JavaScript SDK 도메인 등록으로 사용처를 제한합니다.
- 사용자가 설정 화면에서 자기 TMAP 키를 저장하면, 서버를 거치지 않고 그 키로 직접 호출합니다.
- 길찾기·지도 사용량 집계와 문의 저장에는 Firebase Realtime Database를 씁니다.

## 서버 고치기 (필요할 때만)

서버는 Cloudflare에서 계속 동작하므로 평소에는 할 일이 없습니다. Node.js가 설치된 PC의 `server` 폴더에서 실행합니다.

```powershell
npx.cmd wrangler login
npx.cmd wrangler deploy                        # 코드 수정 후 배포 (비밀값은 유지됨)
npx.cmd wrangler secret put KAKAO_REST_KEY     # 키 교체. 값은 물어볼 때 입력
npx.cmd wrangler secret put KAKAO_MAP_JS_KEY
npx.cmd wrangler secret put TMAP_APP_KEY
```

키를 바꿀 때는 새 키를 등록해 동작을 확인한 뒤 옛 키를 삭제합니다.

- 사이트 주소가 바뀌면 `worker.js`의 `ALLOWED_ORIGINS`를 고치고 배포하고, 카카오 콘솔의 도메인도 바꿉니다.
- 하루 호출 상한은 `worker.js`의 `LIMITS`에 있습니다(한국 시간 0시 초기화).
- 이 서버는 별도로 배포하는 사진 지도 프로그램도 함께 사용합니다. 서버를 지우거나 주소를 바꾸면 그 프로그램도 영향을 받습니다.

## 문제가 생겼을 때

| 증상 | 확인할 것 |
|---|---|
| 지도가 안 뜸 | 카카오 콘솔의 JavaScript 키와 SDK 도메인, [카카오맵] 사용 설정 |
| 길찾기가 안 됨 | 접속 주소가 `ALLOWED_ORIGINS`에 있는지, TMAP 키, 하루 상한 |
| 주소 조회가 안 됨 | 카카오 REST 키, REST 키의 [호출 허용 IP 주소]가 비어 있는지 |
