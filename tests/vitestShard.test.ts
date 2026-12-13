import { describe, expect, it } from 'vitest';
import { listTestFiles, selectShardFiles } from '../.github/scripts/vitest-shard.mjs';

describe('CI balanced Vitest sharding', () => {
	it('partitions every test file into 6 disjoint shards with no drops or duplicates', () => {
		const all = listTestFiles();
		expect(all.length).toBeGreaterThan(900);

		const seen = new Set<string>();
		const oracleCommentShards = new Set<number>();

		for (let shard = 1; shard <= 6; shard++) {
			const slice = selectShardFiles(all, shard, 6);
			expect(slice.length).toBeGreaterThan(100);
			for (const file of slice) {
				expect(seen.has(file), `duplicate ${file}`).toBe(false);
				seen.add(file);
				if (file.includes('oracleCommentLines.shard')) {
					oracleCommentShards.add(shard);
				}
			}
		}

		expect(seen.size).toBe(all.length);
		// The 4 heavy oracleCommentLines shards must land on 4 distinct CI shards.
		expect(oracleCommentShards.size).toBe(4);
	});
});
