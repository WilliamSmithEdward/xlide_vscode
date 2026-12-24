import * as fs from 'node:fs';
import * as path from 'node:path';
import { describe, expect, it } from 'vitest';
import { buildLlmsIndexText } from '../../scripts/generate-llms-index.mjs';

describe('llms.txt AI reference index freshness', () => {
    it('matches the auto-generated output of scripts/generate-llms-index.mjs', () => {
        const root = path.resolve(__dirname, '../..');
        const llmsPath = path.join(root, 'llms.txt');
        expect(fs.existsSync(llmsPath), 'llms.txt must exist at repository root').toBe(true);
        const actual = fs.readFileSync(llmsPath, 'utf8').replace(/\r\n/g, '\n');
        const expected = buildLlmsIndexText(root);
        expect(actual).toBe(expected);
        expect(actual).not.toContain('\u2014');
    });
});
