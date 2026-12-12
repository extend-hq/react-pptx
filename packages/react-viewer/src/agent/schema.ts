import type { JsonSchema } from './tool';
export function matchesSchema(schema: JsonSchema, value: unknown): boolean {
  if (schema.enum && !schema.enum.includes(value)) return false;
  if ('const' in schema && schema.const !== value) return false;
  if (schema.anyOf && !schema.anyOf.some((s) => matchesSchema(s, value))) return false;
  const types = Array.isArray(schema.type) ? schema.type : [schema.type];
  if (
    !types.some(
      (t) =>
        t === undefined ||
        (t === 'integer'
          ? Number.isSafeInteger(value)
          : t === 'array'
            ? Array.isArray(value)
            : t === 'null'
              ? value === null
              : t === 'object'
                ? !!value && typeof value === 'object' && !Array.isArray(value)
                : typeof value === t),
    )
  )
    return false;
  if (Array.isArray(value))
    return !schema.items || value.every((v) => matchesSchema(schema.items!, v));
  if (!value || typeof value !== 'object') return true;
  if (schema.required?.some((k) => !Object.hasOwn(value, k))) return false;
  return Object.entries(value).every(([k, v]) =>
    schema.properties && Object.hasOwn(schema.properties, k)
      ? matchesSchema(schema.properties[k]!, v)
      : schema.additionalProperties !== false,
  );
}
