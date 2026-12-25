// Shared zero-dependency VBA grammar tables and English wording helpers used
// across diagnostic rules and dataflow passes.

/** Statement heads that write every variable name they mention. */
export const VBA_WRITING_HEADS: ReadonlySet<string> = new Set([
	'set', 'redim', 'erase', 'input', 'get', 'line', 'lset', 'rset', 'mid', 'mid$',
]);

/** Statement heads that transfer control out of straight-line execution. */
export const VBA_LEAVING_HEADS: ReadonlySet<string> = new Set([
	'exit', 'goto', 'gosub', 'return', 'end', 'resume', 'on', 'stop', 'error',
]);

/** Statement heads introducing branch, loop, or case comparison expressions. */
export const VBA_COMPARING_HEADS: ReadonlySet<string> = new Set([
	'if', 'elseif', 'do', 'loop', 'while', 'select', 'case',
]);

/** Comparison, arithmetic, and concatenation operators that require scalar operands. */
export const VBA_SCALAR_OPERATORS: ReadonlySet<string> = new Set([
	'=', '<', '>', '<=', '>=', '<>', '+', '-', '*', '/', '\\', '&', '^',
]);

/** Binary arithmetic operators (excluding string concatenation `&`). */
export const VBA_ARITHMETIC_OPERATORS: ReadonlySet<string> = new Set([
	'+', '-', '*', '/', '\\', '^', 'mod',
]);

/** Value-level binary operators (arithmetic, concatenation, comparison, logical, and `Like`). */
export const VBA_BINARY_OPERATORS: ReadonlySet<string> = new Set([
	...VBA_ARITHMETIC_OPERATORS, '&', '=', '<>', '<', '>', '<=', '>=', 'and', 'or', 'xor', 'eqv', 'imp', 'like',
]);

/** Block keywords that may follow `End` to close a block rather than end execution. */
export const VBA_END_BLOCK_WORDS: ReadonlySet<string> = new Set([
	'if', 'sub', 'function', 'property', 'select', 'with', 'type', 'enum',
]);

/** Members of the built-in VBA `Collection` object. */
export const VBA_COLLECTION_MEMBERS: ReadonlySet<string> = new Set([
	'add', 'count', 'item', 'remove',
]);

/** English indefinite article (`a` or `an`) for a type or construct label. */
export function indefiniteArticle(word: string): 'a' | 'an' {
	return /^[aeiou]/i.test(word) ? 'an' : 'a';
}

/** Upper-cases the first character of a word without altering the remainder. */
export function capitalizeWord(word: string): string {
	return word.charAt(0).toUpperCase() + word.slice(1);
}
