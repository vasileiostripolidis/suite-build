// Το [MS-OVBA] (vbaProject.bin) και η εγγραφή CFB είναι κοινά (shared/vba/ovba.js, shared/io/cfb.js)· εδώ μόνο οι ρυθμίσεις του XLS.
import { vbaTools } from '../../../../shared/vba/ovba.js';
import { readCFB } from '../io/xls.js';

export const { extractVba, buildVbaBin } = vbaTools({
  readCfb: (bin) => { const cf = readCFB(bin); return (n) => cf.stream(n); },
  docRe: /^(ThisWorkbook|ThisDocument|Sheet\d+|Φύλλο\d+)$/i, docs: ['ThisWorkbook'],
  docBase: (name) => `0{${/^ThisWorkbook$/i.test(name) ? '00020819' : '00020820'}-0000-0000-C000-000000000046}`, templateDerived: false,
});
export { decompress, compress, writeCfb } from '../../../../shared/vba/ovba.js';
