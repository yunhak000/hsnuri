This is a [Next.js](https://nextjs.org) project bootstrapped with [`create-next-app`](https://nextjs.org/docs/app/api-reference/cli/create-next-app).

## Getting Started

First, run the development server:

```bash
npm run dev
# or
yarn dev
# or
pnpm dev
# or
bun dev
```

Open [http://localhost:3000](http://localhost:3000) with your browser to see the result.

You can start editing the page by modifying `app/page.tsx`. The page auto-updates as you edit the file.

This project uses [`next/font`](https://nextjs.org/docs/app/building-your-application/optimizing/fonts) to automatically optimize and load [Geist](https://vercel.com/font), a new font family for Vercel.

## Learn More

To learn more about Next.js, take a look at the following resources:

- [Next.js Documentation](https://nextjs.org/docs) - learn about Next.js features and API.
- [Learn Next.js](https://nextjs.org/learn) - an interactive Next.js tutorial.

You can check out [the Next.js GitHub repository](https://github.com/vercel/next.js) - your feedback and contributions are welcome!

## Deploy on Vercel

The easiest way to deploy your Next.js app is to use the [Vercel Platform](https://vercel.com/new?utm_medium=default-template&filter=next.js&utm_source=create-next-app&utm_campaign=create-next-app-readme) from the creators of Next.js.

Check out our [Next.js deployment documentation](https://nextjs.org/docs/app/building-your-application/deploying) for more details.
# hansom-nuri-ship
# hsnuri

## 주문 사이트 API 연동 (1단계 "주문 사이트에서 가져오기")

1단계 화면에서 사이트와 조회 기간(기본 오늘)을 고르면, 서버가 해당 사이트의 주문을 페이지네이션 끝까지 가져와 **기존 원본 엑셀과 똑같은 행 구조(headers/rows/rowNumbers)** 로 돌려준다. 클라이언트는 그것을 기존 원본 작업으로 만들어 2~4단계 파이프라인을 그대로 탄다.

- **CJ 양식 불변**: 이 기능은 주문 입구만 바꾼다. CJ 제출 엑셀 열 순서(`CJ_UPLOAD_HEADERS`), 어드민 `극소`/`소` 시트 분리, 품목별 ZIP, 회신 매칭, 최종 엑셀(수플린 시트 이동·헤더 삭제·운송장 반영)은 한 글자도 바꾸지 않는다. API로 만든 원본도 수동 업로드와 동일한 결과를 내는 것을 테스트로 비교한다.
- **중복 방지**: 같은 사이트를 같은 기간으로 다시 조회하면 `주문번호 + 품목` 기준으로 기존 행을 갱신하고 새 행을 쌓지 않는다. 한 주문에 상품이 여러 개면 상품별 행은 각각 유지한다. 다른 원본과 겹치는 주문은 지우지 않고 경고만 남긴다.
- **사이트별 독립**: 한 사이트가 실패해도 다른 사이트 결과는 유지되고, 실패한 사이트만 다시 시도할 수 있다.
- **CJ 회신**: CJ 공식 API가 설정되어 있으면 `readCJReply`와 동일한 (고객주문번호, 운송장번호) 레코드로 변환해 기존 매칭 로직에 넘긴다. 미설정이면 "CJ 회신 대기"로 남기고 3단계에서 회신 엑셀을 올려 이어서 처리한다.
- **보안**: 인증정보는 서버 환경변수에서만 읽고 브라우저·저장소·로그(오류 메시지 포함)에 남기지 않는다. 연동되지 않은 사이트는 기존 수동 엑셀 업로드로 계속 쓸 수 있다.

### 필요한 서버 환경변수

변수 이름과 운영 메모는 `.env.example`에만 두고, 실제 값은 배포 환경에 설정한다.

| 사이트 | 변수 | 비고 |
| --- | --- | --- |
| 사방넷 | `SABANGNET_CLIENT_ID`, `SABANGNET_CLIENT_SECRET`, `SABANGNET_SERVICE_CODE`, `SABANGNET_API_BASE_URL` | API 3.0 OAuth, 고정 IPv4 등록 필요 |
| 수플린 | `SUPLIN_API_URL`, `SUPLIN_API_KEY` | 스펙 미확인 |
| CJ 회신 | `CJ_API_URL`, `CJ_API_KEY` | 미설정 시 회신 엑셀 업로드로 진행 |

### 사방넷 API 3.0 운영 메모 (2026-12 확인)

- 사방넷은 **API 3.0**(developer.sabangnet.co.kr)을 쓰고 있다. 예전 1.0의 "요청 XML을 공개 URL에 올리고 `/RTL_API/xml_order_info.html?xml_url=`로 조회" 방식은 3.0에서 사용할 수 없다.
- 3.0은 **OAuth 2.0 인증**과 **호출 서버의 고정 IPv4 등록**(앱당 최대 5개, IP 범위·내부망 IP 불가)을 요구한다. Vercel 기본처럼 egress IP가 바뀌는 환경에서는 호출이 거절될 수 있으므로 고정 IP가 붙은 서버에서 호출해야 한다.
- 절차: API 서비스 신청 → 마이페이지 연동관리 앱 등록·개발자 초대 → 개발자센터 앱 등록 + 허용 IP 입력 + 인증정보 발급 → 샌드박스 검증 → 운영 전환.
- 요금: API 서비스는 별도 유료 부가서비스이며 **싱글·레귤러·브론즈 월 5만 원부터(부가세 별도)**.
- 실제 토큰 발급 경로·주문 조회 엔드포인트·응답 필드는 아직 **미확인 스펙**이다. 확인 전에는 `SABANGNET_ADAPTER_CONFIRMED`를 켜지 않아 실제 호출이 나가지 않으며, 확인 후 `src/lib/orders/sites/sabangnet.ts`의 요청부와 필드 후보만 고치면 된다.
