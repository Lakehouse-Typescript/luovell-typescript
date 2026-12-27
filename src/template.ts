import { Archive } from "./archive.js";
import { fillWorksheet } from "./excel-template.js";
import { bytes, save, type Input, type Output } from "./io.js";
import { context, type TemplateData, type TemplateOptions } from "./placeholders.js";
import { SharedStrings, workbookInfo } from "./workbook.js";
import { fillWord } from "./word.js";
import { serialize } from "./xml.js";

async function render(input: Input, data: TemplateData, options: TemplateOptions, output?: Output) {
  const archive = await Archive.open(input);
  const strings = new SharedStrings();
  const ctx = context(data, options);
  try {
    const part = await archive.mainPart(
      archive.entries.has("word/document.xml") ? "word/document.xml" : "xl/workbook.xml",
    );
    const word = part.endsWith("/document.xml");
    const paths = new Set<string>();
    if (word) {
      paths.add(part);
      for (const rel of (await archive.relationships(part)).values())
        if (["header", "footer", "footnotes", "endnotes"].includes(rel.type)) paths.add(rel.path);
    } else {
      const book = await workbookInfo(archive);
      for (const sheet of book.sheets) paths.add(sheet.path);
      await strings.load(archive, book.strings);
    }
    const stream = archive.rewrite(async (path) => {
      if (!paths.has(path)) return;
      const doc = await archive.xml(path);
      if (word) fillWord(doc, ctx);
      else await fillWorksheet(doc, strings, ctx);
      return serialize(doc);
    });
    if (output === undefined) return await bytes(stream);
    await save(output, stream);
  } finally {
    try {
      await strings.close();
    } finally {
      await archive.close();
    }
  }
}

export async function fillTemplate(
  input: Input,
  data: TemplateData,
  options: TemplateOptions = {},
): Promise<Buffer> {
  return (await render(input, data, options))!;
}
export async function saveAsByTemplate(
  output: Output,
  input: Input,
  data: TemplateData,
  options: TemplateOptions = {},
): Promise<void> {
  await render(input, data, options, output);
}
