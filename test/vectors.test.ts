import { readdirSync, readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { checkOffice, listRules } from '../src/index.js';
import { buildVector, type Vector } from './build.js';

const dir = new URL('../test-vectors/', import.meta.url);
const files = readdirSync(dir)
  .filter((f) => f.endsWith('.json'))
  .sort();

describe('golden test vectors', () => {
  it('has a substantial number of vectors', () => {
    expect(files.length).toBeGreaterThanOrEqual(60);
  });

  for (const file of files) {
    const vector = JSON.parse(readFileSync(new URL(file, dir), 'utf8')) as Vector;
    it(`${file.replace('.json', '')}: ${vector.description}`, () => {
      const report = checkOffice(buildVector(vector), { fileName: file });
      expect(report.format).toBe(vector.format);
      const counts: Record<string, number> = {};
      for (const f of report.findings) counts[f.ruleId] = (counts[f.ruleId] ?? 0) + 1;
      expect(counts).toEqual(vector.expect.counts);
      for (const [rule, sev] of Object.entries(vector.expect.severity ?? {})) {
        for (const f of report.findings.filter((x) => x.ruleId === rule)) {
          expect(f.severity).toBe(sev);
        }
      }
      for (const [rule, text] of Object.entries(vector.expect.messageContains ?? {})) {
        const msgs = report.findings.filter((x) => x.ruleId === rule).map((x) => x.message);
        expect(msgs.some((m) => m.includes(text))).toBe(true);
      }
    });
  }

  it('covers every rule at least once', () => {
    const covered = new Set<string>();
    for (const file of files) {
      const v = JSON.parse(readFileSync(new URL(file, dir), 'utf8')) as Vector;
      for (const id of Object.keys(v.expect.counts)) covered.add(id);
    }
    const missing = listRules()
      .map((r) => r.id)
      .filter((id) => !covered.has(id));
    expect(missing).toEqual([]);
  });
});
