// What a value that comes from the page has to be, before it gets to an Office application.

export const text =
  (most, least = 0) =>
  (value) =>
    typeof value === 'string' && value.length >= least && value.length <= most;
export const number = (least, most) => (value) =>
  Number.isFinite(value) && value >= least && value <= most;
export const whole = (least, most) => (value) =>
  Number.isSafeInteger(value) && value >= least && value <= most;
export const oneOf =
  (...all) =>
  (value) =>
    all.includes(value);
export const yesOrNo = (value) => typeof value === 'boolean';
export const like = (pattern) => (value) => typeof value === 'string' && pattern.test(value);
export const listOf =
  (is, least = 1, most = 1000) =>
  (value) =>
    Array.isArray(value) && value.length >= least && value.length <= most && value.every(is);
export const maybe = (is) => (value) => value === undefined || value === null || is(value);
/** An object with these fields, each as it should be, and with none of any other name. */
export const fields = (all, only) => (value) =>
  value !== null &&
  typeof value === 'object' &&
  !Array.isArray(value) &&
  Object.entries(all).every(([key, is]) => is(value[key])) &&
  (!only || Object.keys(value).every((key) => key in all));
export const isColor = like(/^#[0-9a-f]{6}$/i);

/** An object without the fields that have nothing in them, and so for all that is in it. */
export function withoutNulls(value) {
  if (Array.isArray(value)) return value.map(withoutNulls);
  if (value === null || typeof value !== 'object') return value;
  return Object.fromEntries(
    Object.entries(value).flatMap(([key, one]) => (one === null ? [] : [[key, withoutNulls(one)]])),
  );
}
