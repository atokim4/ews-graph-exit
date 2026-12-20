/**
 * Per-message EWS error: becomes `<m:XResponseMessage ResponseClass="Error">` and surfaces in ews-javascript-api
 * as a ServiceResponseException with this ErrorCode, exactly where a real Exchange error would.
 */
export class EwsError extends Error {
  constructor(readonly code: string, message: string) {
    super(message);
  }
}

/**
 * The EWS request has no exact Microsoft Graph equivalent. The transport refuses it instead of returning a
 * superset/subset of what EWS would have returned. Message text always starts with "Not supported on Microsoft Graph:".
 */
export class UnsupportedOnGraph extends EwsError {
  constructor(readonly construct: string, reason: string, code = "ErrorInvalidOperation") {
    super(code, `Not supported on Microsoft Graph: ${construct}. ${reason}`);
  }
}

/** Graph error codes -> EWS ResponseCode values the client library knows. */
export function ewsCodeForGraph(status: number, code: string): string {
  if (code.startsWith("Error") && KNOWN.has(code)) return code;
  switch (status) {
    case 404: return "ErrorItemNotFound";
    case 403: return "ErrorAccessDenied";
    case 429: case 503: case 504: return "ErrorServerBusy";
    case 413: return "ErrorMessageSizeExceeded";
    default: return "ErrorInvalidRequest";
  }
}

const KNOWN = new Set([
  "ErrorItemNotFound", "ErrorFolderNotFound", "ErrorInvalidIdMalformed", "ErrorAccessDenied", "ErrorInvalidRecipients",
  "ErrorAttachmentSizeLimitExceeded", "ErrorMessageSizeExceeded", "ErrorInvalidPropertyUpdateSentMessage", "ErrorServerBusy",
  "ErrorInvalidSyncStateData", "ErrorInvalidRequest", "ErrorNonExistentMailbox", "ErrorQuotaExceeded",
]);
