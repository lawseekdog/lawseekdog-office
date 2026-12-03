import { makeStoredZip } from './ooxml';

const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** A 1x1 PNG. */
const PNG = Uint8Array.from(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
    'base64',
  ),
);

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const image =
  '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0">' +
  '<wp:extent cx="360000" cy="360000"/><wp:docPr id="1" name="Picture 1"/>' +
  '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="0" name="a.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
  `<pic:blipFill><a:blip r:embed="rIdImg" xmlns:r="${R}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="360000" cy="360000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
  '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
const field =
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>' +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>3</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';

/** The paragraphs of the redline fixture, by body index. */
export const REDLINE_PARAGRAPHS = [
  // 0: a bookmark before the match (Word's _GoBack) and one between two runs
  `<w:p><w:bookmarkStart w:id="0" w:name="_GoBack"/><w:bookmarkEnd w:id="0"/>${run('Term is ')}<w:bookmarkStart w:id="1" w:name="mid"/><w:bookmarkEnd w:id="1"/>${run('twelve months, then twelve months.')}</w:p>`,
  // 1: a hyperlink, with a match after it and one inside it
  `<w:p>${run('See ')}<w:hyperlink r:id="rIdLink">${run('the twelve month policy')}</w:hyperlink>${run(' for twelve months.')}</w:p>`,
  // 2: an inline image between two runs
  `<w:p>${run('Pay within twelve months ')}${image}${run(' after signing, twelve months max.')}</w:p>`,
  // 3: a field (PAGE) before the match
  `<w:p>${run('Page ')}${field}${run(' of the twelve months plan.')}</w:p>`,
  // 4: a content control around part of the text
  `<w:p>${run('Start ')}<w:sdt><w:sdtPr><w:alias w:val="cc"/></w:sdtPr><w:sdtContent>${run('inside twelve months')}</w:sdtContent></w:sdt>${run(' end.')}</w:p>`,
];

export function buildRedlineDocx(): Uint8Array {
  return makeStoredZip([
    {
      name: '[Content_Types].xml',
      data:
        XML_HEAD +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>' +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
        '</Types>',
    },
    {
      name: '_rels/.rels',
      data:
        XML_HEAD +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        `<Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
    },
    {
      name: 'word/_rels/document.xml.rels',
      data:
        XML_HEAD +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        `<Relationship Id="rIdImg" Type="${R}/image" Target="media/a.png"/>` +
        `<Relationship Id="rIdLink" Type="${R}/hyperlink" Target="https://example.com/policy" TargetMode="External"/></Relationships>`,
    },
    { name: 'word/media/a.png', data: PNG },
    {
      name: 'word/document.xml',
      data:
        XML_HEAD +
        `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${REDLINE_PARAGRAPHS.join('')}</w:body></w:document>`,
    },
  ]);
}
