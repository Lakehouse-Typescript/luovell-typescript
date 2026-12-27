import { zip } from "./helpers.mjs";
const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const rels = (type, path) =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/${type}" Target="${path}"/></Relationships>`;

export function wordFixture(content) {
  const body =
    content ??
    `<w:p><w:r><w:t>Hello </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>{{per</w:t></w:r><w:r><w:t>son.name}}! {{day}}</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>{{items.title}}</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>{{items.n}}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;
  return zip({
    "_rels/.rels": rels("officeDocument", "word/document.xml"),
    "word/_rels/document.xml.rels": rels("header", "header1.xml"),
    "word/document.xml": `<w:document xmlns:w="${word}"><w:body>${body}</w:body></w:document>`,
    "word/header1.xml": `<w:hdr xmlns:w="${word}"><w:p><w:r><w:t>{{day}}</w:t></w:r></w:p></w:hdr>`,
    "word/media/extra.bin": "unchanged",
  });
}

export function slidesFixture() {
  return zip({
    "_rels/.rels": rels("officeDocument", "ppt/presentation.xml"),
    "ppt/presentation.xml": `<p:presentation xmlns:p="urn:p" xmlns:r="${rel}"><p:sldIdLst><p:sldId id="42" r:id="rId1"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>`,
    "ppt/_rels/presentation.xml.rels": rels("slide", "slides/slide9.xml"),
    "ppt/slides/slide9.xml":
      '<p:sld xmlns:p="urn:p" xmlns:a="urn:a"><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>First slide</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:sld>',
  });
}
