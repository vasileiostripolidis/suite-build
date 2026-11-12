// Το [MS-OVBA] (vbaProject.bin) και η εγγραφή CFB είναι κοινά (shared/vba/ovba.js, shared/io/cfb.js)· εδώ μόνο οι ρυθμίσεις του DOC.
import { vbaTools } from '../../../../shared/vba/ovba.js';
import { readCFB } from '../io/doc-import.js';

export const { extractVba, buildVbaBin } = vbaTools({
  readCfb: (bin) => readCFB(bin.buffer.slice(bin.byteOffset, bin.byteOffset + bin.byteLength)),
  docRe: /^ThisDocument$/i, docs: ['ThisDocument'], docBase: () => '1Normal.ThisDocument', templateDerived: true,
});
export { decompress, compress, writeCfb } from '../../../../shared/vba/ovba.js';
