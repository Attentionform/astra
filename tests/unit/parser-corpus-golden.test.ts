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
    "test-gallery/T1_coffee_onepager.docx": { summary: "5536c363956c6f5ac104c1b9ad99163464534a918ddba2efed05f02a792d949c", rezip: "bd0b62ac859b4592a354ad08560ad28b84a9fe8ebc986c290216c34d086cf1fb" },
    "test-gallery/T2_edit_target.docx": { summary: "181425b7b1f8ecb9cd8a825f046c94c68dbaf8a3df07e3bd23d27f6d5fc5ea07", rezip: "6fbf34a25e41f040d97ea00a494a94775af80ab11baca64bd22d87a06377c7b7" },
    "test-gallery/T3_proposal.docx": { summary: "dc7179ee7f6b6125d9981c115ce0293d8aaaa55d64c7fd8c6289abf24b78ccdd", rezip: "44d3a116f7aca06cf7891553d50dd2638233f1ea72ed988e81bc47c4911f9430" },
    "test-gallery/T4_budget.docx": { summary: "b5d39d4c76d882ee6c267a2bea75172bd15f55b180f8448b1f51e8ee75080685", rezip: "cdb2f787ae165a5c639d2ee7c99ab2e7847654d8047856c1c806e39cdc943757" },
    "test-gallery/T5_image_doc.docx": { summary: "27eff9a19009766aa22e82a20d6876b86403f8f3503b6a4dc787fab52e4b5a73", rezip: "34d996eb387c4ea977197923fbddca900f7353fbbaaf05c86720cab9471ce9bf" },
    "test-gallery/T6_honesty.docx": { summary: "1b07db1020d181a2d714d782ebe5e65d82e18ba22977ee857cd7b246dce4578b", rezip: "1c10a7a340b7b01af9633b63f96d2e631c80023223d6b2d352d759c2923127e8" },
    "test-gallery/T7_visual_probe.docx": { summary: "fa0f5da780c8712eaf98fcbb16ac3a4654d7d750919a760298685531d6d541c5", rezip: "b31a0c673d6292bdc14dc21a3d66a84a88c7c841a59f41e506413c1774cf16cd" },
    "test-gallery/T8_footnotes_endnotes.docx": { summary: "a50f889d75eff3429068f555e5427b475f5f99e62bab6abadf88e47de495ebc9", rezip: "0871bb3f20c8831c020626ce2a7693515273c877aaed8aa558be808025874463" },
    "test-gallery/T9_postmigration.docx": { summary: "aaffe2e1b61d485755bbf68abb51edf5d44338a2ef68cd2f188afa776b139695", rezip: "c4eb522a6e68a9f9ab5a93f0f9680a1a26137a67a015b45e3694a08e44c65781" },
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
// T1 to T6 and T9: the summary hashes changed once more, when rows and drawings got the ids Word asks for (the summary holds each block's XML).
// The rezip hashes did not change.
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
