// S0: counts and times the whole-package functions in any process that loads the engine.
// S0_REF names the checkout; each call is written to the file named by S0_LOG.
const { appendFileSync } = require('node:fs');
const path = require('node:path');
const { DocxParser } = require(path.join(process.env.S0_REF, 'packages/engine/dist/parser.js'));

for (const name of ['rezip', 'validateOOXML', 'capturePackageSnapshot']) {
  const original = DocxParser.prototype[name];
  DocxParser.prototype[name] = function (...args) {
    const start = process.hrtime.bigint();
    const done = () => appendFileSync(process.env.S0_LOG, `${name}\t${Number(process.hrtime.bigint() - start) / 1e6}\n`);
    const result = original.apply(this, args);
    if (result && typeof result.then === 'function') return result.finally(done);
    done();
    return result;
  };
}
