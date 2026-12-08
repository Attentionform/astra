/**
 * Parser corpus golden (parser/ decomposition witness).
 *
 * Gap filled: no suite pinned byte-identical parse outputs across fixture
 * files. Pins sha256 of `getStructuralSummary()` canonical JSON + `rezip()`
 * bytes for the stable test-gallery corpus. Any behavior change in the
 * parser split (or a future refactor) breaks this loudly.
 *
 * Hashes verified HEAD-vs-split identical (27/27 tracked .docx, summary +
 * rezip) and rerun-deterministic. Runs under default reproducible mode only.
 */
import AdmZip from 'adm-zip';
import crypto from 'crypto';
import fs from 'fs';
import path from 'path';
import { describe, expect, it } from 'vitest';
import { DocxParser } from '@attentionform/astra-engine';
import { useReproducibleOutput } from '../helpers/reproducible';

const GOLDEN: Record<string, { summary: string; rezip: string }> = {
    "test-gallery/T1_coffee_onepager.docx": { summary: "9cb989099abd7e6b086e1e87be1579ab064dbaa7488cd5320ce90c9808c414e3", rezip: "bd0b62ac859b4592a354ad08560ad28b84a9fe8ebc986c290216c34d086cf1fb" },
    "test-gallery/T2_edit_target.docx": { summary: "a628560ffc352556dedde63f6b7bf5af8100df351fc2166f464dbb858afc50e3", rezip: "6fbf34a25e41f040d97ea00a494a94775af80ab11baca64bd22d87a06377c7b7" },
    "test-gallery/T3_proposal.docx": { summary: "28ac8edcca529108bf61e4206153fe895c9856adba9a634b60597356032a29be", rezip: "44d3a116f7aca06cf7891553d50dd2638233f1ea72ed988e81bc47c4911f9430" },
    "test-gallery/T4_budget.docx": { summary: "df13adbb1ccd5290708f00a4731256c4f5b0e6017f960c26d355a72931fd738e", rezip: "cdb2f787ae165a5c639d2ee7c99ab2e7847654d8047856c1c806e39cdc943757" },
    "test-gallery/T5_image_doc.docx": { summary: "6082e96492425947ef11f8eba807e3ba2cfcad6e7bf1c0ab290fb41dc42a7a9e", rezip: "34d996eb387c4ea977197923fbddca900f7353fbbaaf05c86720cab9471ce9bf" },
    "test-gallery/T6_honesty.docx": { summary: "3f89ce01141136a57833c946d082e7371c64bf81fafd9fe83f48a01382e33c25", rezip: "1c10a7a340b7b01af9633b63f96d2e631c80023223d6b2d352d759c2923127e8" },
    "test-gallery/T7_visual_probe.docx": { summary: "fa0f5da780c8712eaf98fcbb16ac3a4654d7d750919a760298685531d6d541c5", rezip: "b31a0c673d6292bdc14dc21a3d66a84a88c7c841a59f41e506413c1774cf16cd" },
    "test-gallery/T8_footnotes_endnotes.docx": { summary: "a50f889d75eff3429068f555e5427b475f5f99e62bab6abadf88e47de495ebc9", rezip: "0871bb3f20c8831c020626ce2a7693515273c877aaed8aa558be808025874463" },
    "test-gallery/T9_postmigration.docx": { summary: "7ff18d62b7173e2e94e6212dca7483fad10e97ade529d74c3c432a9fabf39a1e", rezip: "c4eb522a6e68a9f9ab5a93f0f9680a1a26137a67a015b45e3694a08e44c65781" },
};

const REPO_ROOT = path.resolve(__dirname, '../..');
const OPT_OUT =
  ['1', 'true', 'yes', 'on'].includes(String(process.env.ASTRA_NO_REPRODUCIBLE || '').trim().toLowerCase()) ||
  ['0', 'false', 'no', 'off'].includes(String(process.env.ASTRA_REPRODUCIBLE || '').trim().toLowerCase());

// T1 and T2: the summary hashes changed once, when the page total stopped counting a page after the last node
// (T1 reported 2 pages and T2 reported 6; they are 1 and 5). The rezip hashes did not change.
// T2: and once more, when a page break became a character of the text (its paragraph reads "\f").
// T8: the summary hash changed once more, when a Subtitle paragraph went from heading level 1 to 2.
// T1 to T7 and T9: the rezip hashes changed once, when saving stopped rewriting parts no edit had changed.
useReproducibleOutput();

describe.runIf(!OPT_OUT)('parser corpus golden', () => {
  for (const [rel, want] of Object.entries(GOLDEN)) {
    it(`byte-identical summary+rezip: ${rel}`, () => {
      const buf = fs.readFileSync(path.join(REPO_ROOT, rel));
      const parser = new DocxParser(buf);
      const summarySha = crypto.createHash('sha256').update(JSON.stringify(parser.getStructuralSummary())).digest('hex');
      const rezipSha = crypto.createHash('sha256').update(parser.rezip()).digest('hex');
      expect(summarySha).toBe(want.summary);
      // Nothing was edited, so every part is the file's own.
      const stored = new AdmZip(buf);
      for (const entry of new AdmZip(parser.rezip()).getEntries()) {
        expect(entry.getData().equals(stored.readFile(entry.entryName)!), entry.entryName).toBe(true);
      }
      expect(rezipSha).toBe(want.rezip);
    });
  }
});
