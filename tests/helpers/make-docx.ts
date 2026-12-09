/** Builds small .docx packages from hand-written body XML, for shapes the engine cannot author yet. */
import AdmZip from 'adm-zip';

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const NAMESPACES = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  `xmlns:r="${REL}"`,
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"',
].join(' ');

/** A 1x1 PNG. */
export const PIXEL = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
  'base64',
);

export interface DocxParts {
  body: string;
  styles?: string;
  footnotes?: string;
  comments?: string;
  header?: string;
  footer?: string;
  endnotes?: string;
  /** Adds word/media/logo.png with relationship id rIdLogo. */
  logo?: boolean;
  settings?: string;
}

export const inlinePicture = (id = 1): string =>
  `<w:drawing><wp:inline><wp:extent cx="457200" cy="457200"/><wp:docPr id="${id}" name="Logo ${id}"/>` +
  `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>` +
  `<pic:nvPicPr><pic:cNvPr id="${id}" name="logo.png"/><pic:cNvPicPr/></pic:nvPicPr>` +
  `<pic:blipFill><a:blip r:embed="rIdLogo"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
  `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
  `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`;

export function makeDocx(parts: DocxParts): Buffer {
  const zip = new AdmZip();
  const add = (name: string, text: string | Buffer) => zip.addFile(name, typeof text === 'string' ? Buffer.from(text, 'utf8') : text);
  const xml = (root: string, inner: string) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:${root} ${NAMESPACES}>${inner}</w:${root}>`;
  const overrides = [`<Override PartName="/word/document.xml" ContentType="${CT}.document.main+xml"/>`];
  const relationships: string[] = [];
  const part = (name: string, type: string, text: string) => {
    add(`word/${name}.xml`, text);
    overrides.push(`<Override PartName="/word/${name}.xml" ContentType="${CT}.${type}+xml"/>`);
    relationships.push(`<Relationship Id="rId_${name}" Type="${REL}/${type === 'header' || type === 'footer' ? type : name}" Target="${name}.xml"/>`);
  };

  if (parts.styles !== undefined) part('styles', 'styles', xml('styles', parts.styles));
  if (parts.settings !== undefined) part('settings', 'settings', xml('settings', parts.settings));
  if (parts.footnotes !== undefined) {
    const separators =
      '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
      '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>';
    part('footnotes', 'footnotes', xml('footnotes', separators + parts.footnotes));
  }
  if (parts.endnotes !== undefined) {
    const separators =
      '<w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>' +
      '<w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>';
    part('endnotes', 'endnotes', xml('endnotes', separators + parts.endnotes));
  }
  if (parts.comments !== undefined) part('comments', 'comments', xml('comments', parts.comments));
  let sectPr = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
  if (parts.header !== undefined) {
    part('header1', 'header', xml('hdr', parts.header));
    sectPr = sectPr.replace('<w:sectPr>', '<w:sectPr><w:headerReference w:type="default" r:id="rId_header1"/>');
  }
  if (parts.footer !== undefined) {
    part('footer1', 'footer', xml('ftr', parts.footer));
    sectPr = sectPr.replace('<w:sectPr>', '<w:sectPr><w:footerReference w:type="default" r:id="rId_footer1"/>');
  }
  if (parts.logo) {
    add('word/media/logo.png', PIXEL);
    relationships.push(`<Relationship Id="rIdLogo" Type="${REL}/image" Target="media/logo.png"/>`);
  }

  add('word/document.xml', xml('document', `<w:body>${parts.body}${sectPr}</w:body>`));
  add(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
      `<Default Extension="png" ContentType="image/png"/>${overrides.join('')}</Types>`,
  );
  const rels = (inner: string) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${inner}</Relationships>`;
  add('_rels/.rels', rels(`<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/>`));
  add('word/_rels/document.xml.rels', rels(relationships.join('')));
  return zip.toBuffer();
}
