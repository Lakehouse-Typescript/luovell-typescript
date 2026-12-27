import { display, type Scalar } from "./cells.js";

export type TemplateData = Readonly<Record<string, unknown>>;
export interface TemplateOptions {
  strict?: boolean;
}
export interface Context {
  data: TemplateData;
  strict: boolean;
  bindings: Map<string, unknown>;
  start?: number;
  end?: number;
  index?: number;
}
export const tags = /\{\{\s*([^{}]+?)\s*\}\}/g;
export function context(data: TemplateData, options: TemplateOptions): Context {
  return { data, strict: options.strict ?? false, bindings: new Map() };
}
function property(value: unknown, key: string): unknown {
  if (value && typeof value === "object" && Object.hasOwn(value, key))
    return (value as TemplateData)[key];
  return undefined;
}
function lookup(ctx: Context, key: string) {
  let value: unknown = ctx.data,
    path = "";
  for (const part of key.split(".")) {
    path = path ? path + "." + part : part;
    value = ctx.bindings.has(path) ? ctx.bindings.get(path) : property(value, part);
    if (Array.isArray(value)) return { path, value };
  }
  return { path, value };
}
export function repetitions(texts: string[], ctx: Context, start = 1): Context[] | undefined {
  let collection: { path: string; value: unknown[] } | undefined;
  for (const text of texts) {
    for (const match of text.matchAll(tags)) {
      const { value, path } = lookup(ctx, match[1]);
      if (!Array.isArray(value)) continue;
      if (collection && collection.path !== path)
        throw new Error("Use one collection per repeating row or paragraph");
      collection = { path, value };
    }
  }
  if (!collection) return;
  const { path, value } = collection;
  return value.map((item, i) => ({
    ...ctx,
    bindings: new Map(ctx.bindings).set(path, item),
    start,
    end: start + value.length - 1,
    index: i + 1,
  }));
}
export function resolve(ctx: Context, key: string): Scalar {
  const value =
    key === "$enumrowstart"
      ? ctx.start
      : key === "$enumrowend"
        ? ctx.end
        : key === "$index"
          ? ctx.index
          : lookup(ctx, key).value;
  if (value === undefined && ctx.strict) throw new Error("Missing template parameter " + key);
  if (value == null) return null;
  if (typeof value === "bigint") return String(value);
  if (
    value instanceof Date ||
    typeof value === "number" ||
    typeof value === "boolean" ||
    typeof value === "string"
  )
    return value;
  throw new TypeError("Expected a scalar template parameter for " + key);
}
export function interpolate(text: string, ctx: Context) {
  return text.replace(tags, (_, key) => display(resolve(ctx, key)));
}
