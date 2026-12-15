import { DESIGN, DESIGN_VERSION, MANUSCRIPT, themed, type TemplateLook } from './themes';
import { LETTER, buildPackage, field, marker, p, para, ph, phPara, run, type PageSetup } from './lib';

const D = DESIGN;
const slot = (id: number, name: string, inner: string): string => `<w:bookmarkStart w:id="${id}" w:name="astra_slot_${name}"/>${inner}<w:bookmarkEnd w:id="${id}"/>`;

/** A blank document: the design system's styles and page setup, one empty paragraph, nothing visible. */
export function blank(page: PageSetup = LETTER, look?: TemplateLook): Buffer {
  return buildPackage({ theme: themed(D, look), template: 'blank', designVersion: DESIGN_VERSION, body: p('', { style: 'Normal' }), page });
}

export function manuscript(page: PageSetup = LETTER, look?: TemplateLook): Buffer {
  const M = MANUSCRIPT;
  const body = [
    phPara('Author name', 'NoSpacing'),
    phPara('Street address', 'NoSpacing'),
    phPara('City, region, postal code', 'NoSpacing'),
    phPara('Email address · Phone', 'NoSpacing'),
    p('', { style: 'NoSpacing', raw: '<w:spacing w:before="2800"/>' }),
    p(slot(1, 'title', ph('Title')), { style: 'Title' }),
    p(run('by ', {}) + ph('Author name'), { style: 'Subtitle' }),
    p(ph('Approximate word count'), { style: 'Subtitle' }),
    marker(2, 'astra_body_start'),
    para('Chapter One', 'Heading1'),
    p(ph('Chapter title or opening line'), { style: 'BodyText' }),
    phPara('Begin the chapter here. A first-line indent marks each new paragraph; there is no extra space between paragraphs.', 'BodyText'),
    marker(3, 'astra_body_end'),
  ].join('');
  // Header on every page after the title page: surname / title / page number, right aligned.
  const hdr = p([ph('Surname'), run(' / '), ph('Title'), run(' / '), field('PAGE', '2')], { style: 'Header', raw: '<w:pBdr><w:bottom w:val="nil"/></w:pBdr><w:jc w:val="right"/>' });
  return buildPackage({
    theme: themed(M, look), template: 'novel', designVersion: DESIGN_VERSION, body, page,
    parts: { defaultHeader: hdr, firstHeader: '<w:p/>', titlePg: true },
  });
}
