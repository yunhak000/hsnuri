/** 연동 준비가 끝나지 않았을 때(환경변수 없음) 던지는 오류 */
export class ApiNotConfiguredError extends Error {
  readonly siteLabel: string;
  readonly envKeys: readonly string[];

  constructor(siteLabel: string, envKeys: readonly string[]) {
    super(
      `${siteLabel} API 연동이 설정되지 않았습니다. 서버 환경변수(${envKeys.join(", ")})를 설정하거나 엑셀 업로드로 진행해 주세요.`,
    );
    this.name = "ApiNotConfiguredError";
    this.siteLabel = siteLabel;
    this.envKeys = envKeys;
  }
}

/** 사이트 응답을 한프 행으로 바꾸지 못했을 때 (사이트명을 항상 포함) */
export class OrderApiMappingError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "OrderApiMappingError";
  }
}

/**
 * 오류 메시지에 비밀값이 섞여 나가지 않도록 알려진 비밀값을 지운다.
 * (fetch 오류 메시지에 쿼리스트링으로 키가 들어가는 경우 대비)
 */
export const redactSecrets = (message: string, secrets: readonly (string | undefined)[]) => {
  let result = String(message ?? "");
  for (const secret of secrets) {
    if (!secret || secret.length < 4) continue;
    result = result.split(secret).join("***");
  }
  return result;
};

export const getSafeErrorMessage = (
  error: unknown,
  secrets: readonly (string | undefined)[] = [],
) => {
  const message = error instanceof Error
    ? error.message
    : typeof error === "string"
      ? error
      : "알 수 없는 오류가 발생했습니다.";
  return redactSecrets(message, secrets);
};
