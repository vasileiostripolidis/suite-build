// Ο διερμηνέας VBA είναι κοινός για όλες τις εφαρμογές (shared/vba/interp.js)· εδώ ορίζεται μόνο το όνομα της εφαρμογής.
import { configureVba } from '../../../../shared/vba/interp.js';
configureVba({ app: 'DOC', office: 'Microsoft Word', docModule: 'ThisDocument', forbiddenIn: ' στο DOC' });
export * from '../../../../shared/vba/interp.js';
