import { VBA_VALUE_TYPES as NON_OBJECT_TYPES } from '../runtime/vbaScalarAliases';

/**
 * Refactoring assumes an unknown non-primitive type is a class. Without
 * project type resolution it cannot distinguish classes from Enums/UDTs;
 * preserve that existing assumption consistently in both property generators.
 */
export function isRefactorObjectType(declaredType: string): boolean {
	return !NON_OBJECT_TYPES.has(declaredType.toLowerCase());
}
