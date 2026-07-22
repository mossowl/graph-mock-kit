export type GraphErrorCode =
  | "NotFound"
  | "Unauthorized"
  | "Forbidden"
  | "TooManyRequests"
  | "ServiceUnavailable"
  | "BadRequest"
  | "Conflict";

export type GraphErrorOptions = {
  status: number;
  code: GraphErrorCode;
  message: string;
  requestId?: string;
};

/**
 * Graph-shaped error for offline fault-injection tests.
 * Mirrors the common Microsoft Graph error envelope fields.
 */
export class GraphError extends Error {
  readonly status: number;
  readonly code: GraphErrorCode;
  readonly requestId: string;

  constructor(options: GraphErrorOptions) {
    super(options.message);
    this.name = "GraphError";
    this.status = options.status;
    this.code = options.code;
    this.requestId = options.requestId ?? `mock-req-${Date.now()}`;
  }

  toJSON(): {
    error: {
      code: GraphErrorCode;
      message: string;
      innerError: { "request-id": string };
    };
  } {
    return {
      error: {
        code: this.code,
        message: this.message,
        innerError: { "request-id": this.requestId },
      },
    };
  }
}

export const graphErrors = {
  notFound: (resource: string) =>
    new GraphError({
      status: 404,
      code: "NotFound",
      message: `Resource '${resource}' does not exist or one of its queried reference-property objects are not present.`,
    }),
  unauthorized: () =>
    new GraphError({
      status: 401,
      code: "Unauthorized",
      message: "Access token is empty or invalid.",
    }),
  forbidden: () =>
    new GraphError({
      status: 403,
      code: "Forbidden",
      message: "Access is denied to the requested resource.",
    }),
  throttled: (retryAfterSeconds = 2) =>
    new GraphError({
      status: 429,
      code: "TooManyRequests",
      message: `Too many requests. Retry after ${retryAfterSeconds} seconds.`,
    }),
  serviceUnavailable: () =>
    new GraphError({
      status: 503,
      code: "ServiceUnavailable",
      message: "The service is temporarily unavailable.",
    }),
  badRequest: (detail: string) =>
    new GraphError({
      status: 400,
      code: "BadRequest",
      message: detail,
    }),
  conflict: (detail: string) =>
    new GraphError({
      status: 409,
      code: "Conflict",
      message: detail,
    }),
} as const;

export type FaultInjectionRule = {
  /** Method key, e.g. "me.get", "users.get", "me.messages.list" */
  method: string;
  error: GraphError;
  /** How many times to fire before clearing. Default: Infinity */
  times?: number;
};
