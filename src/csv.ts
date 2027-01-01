import { Readable } from "node:stream";
import { asCell, display, tabulate, type Layout, type Rows } from "./cells.js";
import { batch, bytes } from "./io.js";

export interface CsvOptions {
  separator?: string;
  emptyAsNull?: boolean;
  encoding?: string;
}
export interface CsvExportOptions extends Layout {
  separator?: string;
  newline?: "\n" | "\r\n" | "\r";
  bom?: boolean;
  escapeFormulas?: boolean;
}
function delimiter(separator = ",") {
  if (separator.length !== 1 || /["\r\n]/.test(separator))
    throw new RangeError("Expected one separator other than a quote or newline");
  return separator;
}

type Chunk = Uint8Array | string;

/** Parse CSV content. Use readRows or query for a file path. */
export async function* parseCsv(
  input: Chunk | Iterable<Chunk> | AsyncIterable<Chunk>,
  options: CsvOptions = {},
): AsyncGenerator<(string | null)[]> {
  const sep = delimiter(options.separator);
  const source = typeof input === "string" || input instanceof Uint8Array ? [input] : input;
  const decoder = new TextDecoder(options.encoding ?? "utf-8", { fatal: true, ignoreBOM: true });
  let row: (string | null)[] = [],
    field = "",
    quoted = false,
    afterQuote = false,
    cr = false,
    initial = true,
    record = 1;
  function finishField() {
    row.push(field === "" && options.emptyAsNull ? null : field);
    field = "";
    afterQuote = false;
  }
  function* consume(text: string) {
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (initial) {
        initial = false;
        if (ch === "\uFEFF") continue;
      }
      if (cr) {
        cr = false;
        if (ch === "\n") continue;
      }
      if (quoted) {
        const end = text.indexOf('"', i);
        if (end < 0) {
          field += text.slice(i);
          return;
        }
        field += text.slice(i, end);
        i = end;
        quoted = false;
        afterQuote = true;
      } else if (ch === sep) finishField();
      else if (ch === "\n" || ch === "\r") {
        finishField();
        yield row;
        row = [];
        cr = ch === "\r";
        record++;
      } else if (ch === '"' && (afterQuote || !field)) {
        if (afterQuote) field += '"';
        afterQuote = false;
        quoted = true;
      } else if (afterQuote || ch === '"')
        throw new SyntaxError("Unexpected character in CSV record " + record);
      else {
        const start = i;
        while (i + 1 < text.length) {
          const next = text[i + 1];
          if (next === sep || next === '"' || next === "\n" || next === "\r") break;
          i++;
        }
        field += text.slice(start, i + 1);
      }
    }
  }
  for await (const chunk of source) {
    if (!chunk.length) continue;
    yield* consume(
      typeof chunk === "string"
        ? decoder.decode() + chunk
        : decoder.decode(chunk, { stream: true }),
    );
  }
  yield* consume(decoder.decode());
  if (quoted) throw new SyntaxError("Unclosed quote in CSV record " + record);
  if (field || row.length || afterQuote) {
    finishField();
    yield row;
  }
}

async function* csvLines(rows: Rows, options: CsvExportOptions) {
  const sep = delimiter(options.separator);
  if (options.bom) yield "\uFEFF";
  let first = true;
  for await (const { values } of tabulate(rows, options)) {
    const fields = Array.from(values, (input, i) => {
      const { value, formula } = asCell(input);
      let text = display(value ?? (formula ? "=" + formula.replace(/^=/, "") : null));
      if (
        options.escapeFormulas &&
        typeof value !== "number" &&
        typeof value !== "bigint" &&
        /^[=+\-@\t\r]/.test(text)
      )
        text = "'" + text;
      return text.includes(sep) ||
        /["\r\n]/.test(text) ||
        (first && i === 0 && text.startsWith("\uFEFF"))
        ? '"' + text.replaceAll('"', '""') + '"'
        : text;
    });
    first = false;
    yield fields.join(sep) + (options.newline ?? "\r\n");
  }
}
export function csvStream(rows: Rows, options: CsvExportOptions = {}): Readable {
  return Readable.from(batch(csvLines(rows, options)), { objectMode: false });
}
export function writeCsv(rows: Rows, options?: CsvExportOptions): Promise<Buffer> {
  return bytes(csvStream(rows, options));
}

export type { Chunk as CsvChunk };
