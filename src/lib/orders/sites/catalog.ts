import type { TSiteId } from "../types";

/**
 * 사이트 목록과 표시 정보.
 * 브라우저(1단계 화면)와 서버가 함께 읽으므로 비밀값은 담지 않고 환경변수 "이름"만 담는다.
 */
export type TSiteCatalogItem = {
  id: TSiteId;
  label: string;
  description: string;
  envKeys: readonly string[];
  /** 사이트 응답을 한프 행으로 옮길 때 만들 열 (원본 엑셀과 같은 구조) */
  headers: readonly string[];
  /** 원본 파일명 접두어. 화면 표시용 이름을 만들 때 쓴다. */
  filePrefix: string;
};

/** 연동되지 않은 사이트를 계속 쓸 수 있는 기존 경로 안내 */
export const MANUAL_UPLOAD_GUIDE =
  "API 연동이 없는 사이트는 지금처럼 원본 엑셀을 올려서 그대로 진행할 수 있어요.";

/**
 * 사방넷 원본과 같은 열 구성을 쓴다. 사방넷 양식 판별(사방넷 주문번호·쇼핑몰명·상품약어·
 * ★쇼핑몰 주문번호★)이 그대로 적용되므로, 사방넷 API로 받은 주문도 수동 업로드와 같은
 * 2~4단계 결과를 낸다.
 */
const SABANGNET_HEADERS = [
  "주문일시",
  "사방넷 주문번호",
  "쇼핑몰명",
  "상품약어",
  "상품명",
  "★쇼핑몰 주문번호★",
  "고객주문번호",
  "수량",
  "받는분성명",
  "받는분전화번호",
  "받는분우편번호",
  "받는분주소",
  "배송메세지",
  "주문자",
  "주문자전화번호1",
  "주문자우편번호",
  "주문자주소",
  // 최종 다운로드(4단계)가 운송장을 채워 넣을 빈 열. 원본 양식에 없으면 회신 반영이 빠진다.
  "운송장번호",
] as const;

/** 수플린 시트와 같은 열 구성 (상품주문번호·품목명 기준) */
const SUPLIN_HEADERS = [
  "주문일시",
  "상품주문번호",
  "고객주문번호",
  "품목명",
  "수량",
  "받는분성명",
  "받는분전화번호",
  "받는분우편번호",
  "받는분주소",
  "배송메세지",
  "주문자",
  "주문자전화번호1",
  "주문자우편번호",
  "주문자주소",
  "운송장번호",
] as const;

export const SITE_CATALOG: readonly TSiteCatalogItem[] = [
  {
    id: "sabangnet",
    label: "사방넷",
    description: "사방넷 API 3.0(OAuth)으로 기간 내 주문을 받아옵니다.",
    envKeys: [
      "SABANGNET_CLIENT_ID",
      "SABANGNET_CLIENT_SECRET",
      "SABANGNET_SERVICE_CODE",
      "SABANGNET_API_BASE_URL",
    ],
    headers: SABANGNET_HEADERS,
    // 원본 파일명이 '주문서_'로 시작하면 어드민 주문서 규칙이 걸리므로 접두어를 다르게 쓴다.
    filePrefix: "사방넷_API주문",
  },
  {
    id: "suplin",
    label: "수플린",
    description: "수플린 주문 API로 기간 내 주문을 받아옵니다.",
    envKeys: ["SUPLIN_API_URL", "SUPLIN_API_KEY"],
    headers: SUPLIN_HEADERS,
    // 원본 파일명에 '수플린'이 들어가면 시트 이동/헤더 삭제 규칙이 걸리므로 영문 접두어를 쓴다.
    filePrefix: "suplin_API주문",
  },
];

export const getSiteCatalogItem = (site: TSiteId) =>
  SITE_CATALOG.find((item) => item.id === site);

export const isKnownSiteId = (value: unknown): value is TSiteId =>
  typeof value === "string" && SITE_CATALOG.some((item) => item.id === value);
