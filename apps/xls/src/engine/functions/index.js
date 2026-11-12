// Καταχώριση όλων των βιβλιοθηκών συναρτήσεων.
import logical from './logical.js';
import math from './math.js';
import stats from './stats.js';
import text from './text.js';
import date from './date.js';
import lookup from './lookup.js';
import info from './info.js';
import financial from './financial.js';
import engineering from './engineering.js';

export function registerAll(ev) {
  for (const lib of [logical, math, stats, text, date, lookup, info, financial, engineering]) lib(ev);
}
