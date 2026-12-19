// S0: preloaded into the command line and the MCP server, which carry the engine inside their bundle. It counts and
// times every zip they build, through the adm-zip package that they load from outside.
const { appendFileSync } = require('node:fs');
const Module = require('node:module');

const load = Module._load;
let counted;
Module._load = function (request, ...rest) {
  const exported = load.call(this, request, ...rest);
  if (request !== 'adm-zip') return exported;
  counted ??= Object.assign(function (...args) {
    const zip = new exported(...args);
    const toBuffer = zip.toBuffer;
    zip.toBuffer = (...options) => {
      const start = process.hrtime.bigint();
      const result = toBuffer(...options);
      appendFileSync(process.env.S0_LOG, `zip\t${Number(process.hrtime.bigint() - start) / 1e6}\n`);
      return result;
    };
    return zip;
  }, exported);
  return counted;
};
