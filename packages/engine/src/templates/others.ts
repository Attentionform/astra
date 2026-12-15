import { DESIGN, DESIGN_VERSION, MANUSCRIPT, themed, type TemplateLook } from './themes';
import { NUM_HEADINGS } from './design';
import { LETTER, buildPackage, textHeight, textWidth, field, marker, p, pageXofY, para, ph, phPara, run, sectionBreak, type PageSetup } from './lib';

const D = DESIGN;
const slot = (id: number, name: string, inner: string): string => `<w:bookmarkStart w:id="${id}" w:name="astra_slot_${name}"/>${inner}<w:bookmarkEnd w:id="${id}"/>`;

/** A blank document: the design system's styles and page setup, one empty paragraph, nothing visible. */
export function blank(page: PageSetup = LETTER, look?: TemplateLook): Buffer {
  return buildPackage({ theme: themed(D, look), template: 'blank', designVersion: DESIGN_VERSION, body: p('', { style: 'Normal' }), page });
}

const numbered = (text: string, level = 0): string => p(run(text), { style: level === 0 ? 'Heading1' : 'Heading2', raw: `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${NUM_HEADINGS}"/></w:numPr>` });

export function researchPaper(page: PageSetup = LETTER, look?: TemplateLook): Buffer {
  const body = [
    p(slot(1, 'title', ph('Paper title')), { style: 'Title' }),
    phPara('Author names', 'CoverValue'),
    phPara('Affiliations and contact', 'Subtitle'),
    para('Abstract', 'Heading3'),
    phPara('Summarise the question, the method, the main result and the conclusion in about 150 to 250 words.', 'BodyText'),
    p([run('Keywords: ', { style: 'Strong' }), ph('keyword'), run(', '), ph('keyword'), run(', '), ph('keyword')], { style: 'BodyText' }),
    marker(2, 'astra_body_start'),
    numbered('Introduction'),
    phPara('State the problem, why it matters and what this paper contributes.', 'BodyText'),
    numbered('Methods'),
    phPara('Describe the data, the procedure and how results were checked.', 'BodyText'),
    numbered('Results'),
    phPara('Report what was found. Refer to each table and figure by number.', 'BodyText'),
    numbered('Discussion'),
    phPara('Interpret the results, name the limits and relate them to earlier work.', 'BodyText'),
    numbered('Conclusion'),
    phPara('Restate the contribution and what should happen next.', 'BodyText'),
    para('References', 'Heading1'),
    phPara('Author. Year. Title. Source.', 'Reference'),
    para('Appendix', 'Heading1'),
    phPara('Supplementary material.', 'BodyText'),
    marker(3, 'astra_body_end'),
  ].join('');
  return buildPackage({ theme: themed(D, look), template: 'research-paper', designVersion: DESIGN_VERSION, body, page, parts: { defaultFooter: pageXofY() } });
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

export function newsletter(page: PageSetup = LETTER, look?: TemplateLook): Buffer {
  const body = [
    p('', { style: 'NoSpacing', raw: `<w:pBdr><w:top w:val="single" w:sz="36" w:space="0" w:color="${themed(D, look).colors.accent}"/></w:pBdr><w:spacing w:before="0" w:after="160"/>` }),
    p(slot(1, 'title', ph('Publication name')), { style: 'Title', raw: '<w:jc w:val="center"/>' }),
    p([ph('Issue'), run('  ·  '), ph('Date')], { style: 'Subtitle', raw: '<w:jc w:val="center"/>' }),
    sectionBreak(page),
    marker(2, 'astra_body_start'),
    para('Lead story headline', 'Heading1'),
    phPara('Open with the most important news in two or three sentences. Keep paragraphs short; columns are narrow.', 'BodyText'),
    phPara('Say what changed, who it affects and what the reader should do next. Put the detail that matters most first.', 'BodyText'),
    para('Second story headline', 'Heading2'),
    phPara('A shorter piece. One idea, one paragraph, one next step.', 'BodyText'),
    phPara('Add a name, a date or a place so that the reader knows where to look.', 'BodyText'),
    para('A pull quote or key fact for the sidebar.', 'Callout'),
    para('Third story headline', 'Heading2'),
    phPara('A short report from a team, a project or an event. Say what happened and what comes next.', 'BodyText'),
    phPara('Close with a line that invites a reply, and say where to send it.', 'BodyText'),
    para('In brief', 'Heading2'),
    phPara('Short item', 'ListBullet'),
    phPara('Short item', 'ListBullet'),
    phPara('Short item', 'ListBullet'),
    phPara('Short item', 'ListBullet'),
    // On a small page the two columns are already full without these.
    ...(textWidth(page) * textHeight(page) >= 0.6 * 9360 * 12960
      ? [
          para('Dates to remember', 'Heading2'),
          phPara('Date and event', 'ListBullet'),
          phPara('Date and event', 'ListBullet'),
          phPara('Date and event', 'ListBullet'),
          para('Contact', 'Heading2'),
          phPara('Name, email address and telephone number for questions about this issue.', 'BodyText'),
        ]
      : []),
    marker(3, 'astra_body_end'),
  ].join('');
  return buildPackage({ theme: themed(D, look), template: 'newsletter', designVersion: DESIGN_VERSION, body, page, parts: { defaultFooter: pageXofY(), cols: 2, continuous: true } });
}
