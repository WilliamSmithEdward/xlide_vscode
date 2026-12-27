import { describe, expect, it } from 'vitest';
import { xlideGlobalSettingManifest } from '../../src/globalSettings';
import { loadPatchedPackageJson } from '../helpers/packageManifestNls';

function contributedConfigurationProperties(): Record<string, Record<string, unknown>> {
	const manifest = loadPatchedPackageJson<{
		contributes?: { configuration?: { properties?: Record<string, Record<string, unknown>> } };
	}>();
	return manifest.contributes?.configuration?.properties ?? {};
}

describe('global settings manifest', () => {
	it('keeps package.json contributes.configuration in sync with the schema registry', () => {
		const properties = contributedConfigurationProperties();
		const expected = xlideGlobalSettingManifest();

		expect(Object.keys(properties).sort()).toEqual(Object.keys(expected).sort());
		for (const [key, schema] of Object.entries(expected)) {
			const { description, ...contributed } = properties[key];
			expect(contributed, `contributed schema for ${key}`).toEqual(schema);
			expect(description, `description for ${key}`).toMatch(/\S/);
		}
	});
});
