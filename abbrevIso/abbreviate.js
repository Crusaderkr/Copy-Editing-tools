// Usage: node abbreviate.js <input.txt> <output.txt>
// Input: one journal title per line (UTF-8). Output: one abbreviation per
// line, same order. On any error the output file holds a single line
// starting with "ERROR:" so the calling macro can report it.
const fs = require('fs');
const path = require('path');
const AbbrevIso = require(path.join(__dirname, 'nodeBundle.js'));

const outFile = process.argv[3];
try {
  const inFile = process.argv[2];
  const clean = (s) => s.replace(/^\uFEFF/, '');
  const ltwa = fs.readFileSync(path.join(__dirname, 'LTWA_2024-modified.csv'), 'utf8');
  const shortWords = fs.readFileSync(path.join(__dirname, 'shortwords.txt'), 'utf8');
  const abbrevIso = new AbbrevIso.AbbrevIso(ltwa, shortWords);

  const lines = clean(fs.readFileSync(inFile, 'utf8')).split(/\r?\n/);
  while (lines.length && lines[lines.length - 1] === '') lines.pop();

  const results = lines.map((t) => {
    try { return String(abbrevIso.makeAbbreviation(t)).replace(/[\r\n]+/g, ' '); }
    catch (e) { return ''; }
  });
  fs.writeFileSync(outFile, results.join('\n'), 'utf8');
} catch (e) {
  fs.writeFileSync(outFile, 'ERROR: ' + e.message, 'utf8');
  process.exit(1);
}
