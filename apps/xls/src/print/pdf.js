// Κοινό με τις άλλες εφαρμογές της σουίτας (shared/pdf)· η συμπίεση από το fflate της εφαρμογής.
import { zlibSync } from 'fflate';
import { setDeflate } from '../../../../shared/pdf/pdf.js';
setDeflate(zlibSync);
export * from '../../../../shared/pdf/pdf.js';
