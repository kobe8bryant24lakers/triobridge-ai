import type { ChatMessage, CompletionPurpose, ModelApiFormat } from '../src/core/types';

export function isModelApiFormat(value: unknown): value is ModelApiFormat;
export function modelEndpoint(baseUrl: string, apiFormat?: ModelApiFormat): string;
export function supportsPresentationPro(
  baseUrl: string,
  apiFormat: ModelApiFormat | undefined,
  model: string,
): boolean;
export function requestEndpoint(
  endpoint: string,
  apiFormat: ModelApiFormat | undefined,
  model: string,
  purpose?: CompletionPurpose,
): string;
export class ModelProtocolError extends Error {}
export function connectionTestWarning(data: unknown): string | undefined;
export function modelHeaders(
  apiFormat: ModelApiFormat | undefined,
  key?: string,
): Record<string, string>;
export function modelRequest(
  apiFormat: ModelApiFormat | undefined,
  model: string,
  messages: ChatMessage[],
  key: string,
  purpose?: CompletionPurpose,
): { headers: Record<string, string>; body: Record<string, unknown> };
export function sendModelRequest(
  fetcher: typeof fetch,
  endpoint: string,
  apiFormat: ModelApiFormat | undefined,
  model: string,
  messages: ChatMessage[],
  key: string,
  signal?: AbortSignal,
  purpose?: CompletionPurpose,
): Promise<Response>;
export function normalizeModelResponse(
  apiFormat: ModelApiFormat | undefined,
  data: unknown,
  purpose?: CompletionPurpose,
): unknown;
