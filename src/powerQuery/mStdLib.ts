// Comprehensive Excel Power Query M standard library catalog.
//
// Powers completion, hover documentation, signature help (parameter names,
// types, optionality, active parameter highlighting), and diagnostics (unknown
// member detection with suggestions and argument count checks) across the
// full Excel Power Query surface.

import { t } from '../analyzer/i18n';
import {
	RAW_M_CONSTANTS,
	RAW_M_FUNCTIONS,
	type RawMConstant,
	type RawMFunction,
	type RawMParam,
} from './mCatalogData';

interface MParameterInfo {
	name: string;
	type: string;
	optional: boolean;
}

export interface MLibraryEntry {
	/** Full qualified name, e.g. `Table.SelectRows`, `JoinKind.LeftOuter`, `#table`. */
	name: string;
	/** Namespace prefix (`Table`, `List`, `JoinKind`, etc.), or `''` for intrinsics. */
	namespace: string;
	/** Member name after `.`, or full name for intrinsics. */
	member: string;
	kind: 'function' | 'constant' | 'type' | 'intrinsic';
	signature: string;
	parameters: MParameterInfo[];
	minArgs: number;
	maxArgs: number;
	returnType: string;
	documentation: string;
}

type CompactFnSpec = [name: string, params: string, ret: string, doc: string];
type CompactConstSpec = [name: string, type: string, doc: string];

function parseParamSpec(params: string): { parameters: MParameterInfo[]; minArgs: number; maxArgs: number } {
	if (!params.trim()) {
		return { parameters: [], minArgs: 0, maxArgs: 0 };
	}
	const parts: string[] = [];
	let depth = 0;
	let start = 0;
	for (let i = 0; i < params.length; i++) {
		const ch = params[i];
		if (ch === '(' || ch === '[' || ch === '{') { depth++; }
		else if (ch === ')' || ch === ']' || ch === '}') { depth--; }
		else if (ch === ',' && depth === 0) {
			parts.push(params.slice(start, i).trim());
			start = i + 1;
		}
	}
	parts.push(params.slice(start).trim());

	const parameters: MParameterInfo[] = [];
	let minArgs = 0;
	for (const part of parts) {
		if (!part) { continue; }
		const optional = /^optional\s+/i.test(part);
		const body = optional ? part.replace(/^optional\s+/i, '').trim() : part;
		const asMatch = /^([A-Za-z_][A-Za-z0-9_]*)\s+as\s+(.+)$/i.exec(body);
		if (asMatch) {
			parameters.push({ name: asMatch[1], type: asMatch[2].trim(), optional });
		} else {
			parameters.push({ name: body, type: 'any', optional });
		}
		if (!optional) { minArgs++; }
	}
	return { parameters, minArgs, maxArgs: parameters.length };
}

function fn(spec: CompactFnSpec): MLibraryEntry {
	const [name, params, returnType, documentation] = spec;
	const dot = name.indexOf('.');
	const namespace = dot > 0 ? name.slice(0, dot) : '';
	const member = dot > 0 ? name.slice(dot + 1) : name;
	const { parameters, minArgs, maxArgs } = parseParamSpec(params);
	return {
		name,
		namespace,
		member,
		kind: name.startsWith('#') ? 'intrinsic' : 'function',
		signature: `${name}(${params}) as ${returnType}`,
		parameters,
		minArgs,
		maxArgs,
		returnType,
		documentation,
	};
}

function cnst(spec: CompactConstSpec, kind: 'constant' | 'type' = 'constant'): MLibraryEntry {
	const [name, returnType, documentation] = spec;
	const dot = name.indexOf('.');
	const namespace = dot > 0 ? name.slice(0, dot) : '';
	const member = dot > 0 ? name.slice(dot + 1) : name;
	return {
		name,
		namespace,
		member,
		kind,
		signature: `${name} as ${returnType}`,
		parameters: [],
		minArgs: 0,
		maxArgs: 0,
		returnType,
		documentation,
	};
}

const FUNCTIONS: CompactFnSpec[] = [
	// --- Intrinsics ---
	['#table', 'columns as any, rows as list', 'table', 'Creates a table value from column names or a table type and a list of row lists.'],
	['#date', 'year as number, month as number, day as number', 'date', 'Creates a date value from year, month, and day numbers.'],
	['#time', 'hour as number, minute as number, second as number', 'time', 'Creates a time value from hour, minute, and second numbers.'],
	['#datetime', 'year as number, month as number, day as number, hour as number, minute as number, second as number', 'datetime', 'Creates a datetime value from year, month, day, hour, minute, and second.'],
	['#datetimezone', 'year as number, month as number, day as number, hour as number, minute as number, second as number, offsetHours as number, offsetMinutes as number', 'datetimezone', 'Creates a datetimezone value with a UTC hour/minute offset.'],
	['#duration', 'days as number, hours as number, minutes as number, seconds as number', 'duration', 'Creates a duration value from days, hours, minutes, and seconds.'],
	['#binary', 'value as any', 'binary', 'Creates a binary value from a list of byte numbers or a base64 text literal.'],

	// --- Excel ---
	['Excel.CurrentWorkbook', '', 'table', 'Returns the tables, named ranges, and dynamic ranges in the current Excel workbook.'],
	['Excel.Workbook', 'workbook as binary, optional useHeaders as any, optional delayTypes as nullable logical', 'table', 'Returns the contents (sheets, tables, defined names) of an Excel workbook binary.'],

	// --- Table ---
	['Table.AddColumn', 'table as table, newColumnName as text, columnGenerator as function, optional columnType as nullable type', 'table', 'Adds a column named newColumnName to the table using columnGenerator for each row.'],
	['Table.AddIndexColumn', 'table as table, newColumnName as text, optional initialValue as nullable number, optional increment as nullable number, optional columnType as nullable type', 'table', 'Appends an index column starting at initialValue (default 0) incrementing by increment (default 1).'],
	['Table.AddJoinColumn', 'table1 as table, key1 as any, table2 as function, key2 as any, newColumnName as text', 'table', 'Joins rows from table1 with table2 based on equality of keys and nests matches into newColumnName.'],
	['Table.AddKey', 'table as table, columns as list, isPrimary as logical', 'table', 'Adds a key constraint on the specified columns of a table.'],
	['Table.AddRankColumn', 'table as table, newColumnName as text, comparisonCriteria as any, optional options as nullable record', 'table', 'Adds a rank column based on comparisonCriteria and optional RankKind.'],
	['Table.AggregateTableColumn', 'table as table, column as text, aggregations as list', 'table', 'Aggregates nested tables in column into multiple columns using aggregation functions.'],
	['Table.AlternateRows', 'table as table, offset as number, skip as number, take as number', 'table', 'Keeps alternating rows starting at offset by skipping and taking repeating counts.'],
	['Table.Buffer', 'table as table, optional options as nullable record', 'table', 'Buffers a table in memory, isolating it from external changes during evaluation.'],
	['Table.Column', 'table as table, column as text', 'list', 'Returns the values of a single column from the table as a list.'],
	['Table.ColumnCount', 'table as table', 'number', 'Returns the number of columns in the table.'],
	['Table.ColumnNames', 'table as table', 'list', 'Returns the column names in the table as a list of text values.'],
	['Table.ColumnsOfType', 'table as table, listOfTypes as list', 'list', 'Returns the names of columns matching any of the given types.'],
	['Table.Combine', 'tables as list, optional columns as any', 'table', 'Appends a list of tables into a single combined table.'],
	['Table.CombineColumns', 'table as table, sourceColumns as list, combiner as function, column as text', 'table', 'Combines the specified columns into a new column using a combiner function.'],
	['Table.CombineColumnsToRecord', 'table as table, newColumnName as text, sourceColumns as list, optional options as nullable record', 'table', 'Combines specified columns into a new record-valued column.'],
	['Table.Contains', 'table as table, row as record, optional equationCriteria as any', 'logical', 'Indicates whether the specified record appears as a row in the table.'],
	['Table.ContainsAll', 'table as table, rows as list, optional equationCriteria as any', 'logical', 'Indicates whether all specified records appear as rows in the table.'],
	['Table.ContainsAny', 'table as table, rows as list, optional equationCriteria as any', 'logical', 'Indicates whether any of the specified records appear as rows in the table.'],
	['Table.DemoteHeaders', 'table as table', 'table', 'Demotes the column headers to the first row of values.'],
	['Table.Distinct', 'table as table, optional equationCriteria as any', 'table', 'Removes duplicate rows from the table, optionally comparing only specified columns.'],
	['Table.DuplicateColumn', 'table as table, columnName as text, newColumnName as text, optional columnType as nullable type', 'table', 'Duplicates columnName into a new column named newColumnName.'],
	['Table.ExpandListColumn', 'table as table, column as text', 'table', 'Expands a column of lists into a new row for each list item.'],
	['Table.ExpandRecordColumn', 'table as table, column as text, fieldNames as list, optional newColumnNames as nullable list', 'table', 'Expands a column of records into columns for each named field.'],
	['Table.ExpandTableColumn', 'table as table, column as text, columnNames as list, optional newColumnNames as nullable list', 'table', 'Expands a column of nested tables into multiple rows and columns.'],
	['Table.FillDown', 'table as table, columns as list', 'table', 'Propagates the last non-null value downward into subsequent null cells in the specified columns.'],
	['Table.FillUp', 'table as table, columns as list', 'table', 'Propagates the next non-null value upward into preceding null cells in the specified columns.'],
	['Table.FindText', 'table as table, text as text', 'table', 'Returns rows in the table that contain the specified text.'],
	['Table.First', 'table as table, optional default as any', 'any', 'Returns the first row of the table as a record, or default if empty.'],
	['Table.FirstN', 'table as table, countOrCondition as any', 'table', 'Returns the first N rows of the table, or leading rows matching a condition.'],
	['Table.FirstValue', 'table as table, optional default as any', 'any', 'Returns the first column of the first row of the table, or default if empty.'],
	['Table.FromColumns', 'lists as list, optional columns as any', 'table', 'Creates a table from a list of column value lists.'],
	['Table.FromList', 'list as list, optional splitter as nullable function, optional columns as any, optional default as any, optional extraValues as nullable number', 'table', 'Converts a list into a table by applying an optional splitter to each item.'],
	['Table.FromPartitions', 'partitionColumn as text, partitions as list, optional partitionColumnType as nullable type', 'table', 'Creates a table from a list of key-table pairs.'],
	['Table.FromRecords', 'records as list, optional columns as any, optional missingField as nullable number', 'table', 'Converts a list of records into a table.'],
	['Table.FromRows', 'rows as list, optional columns as any', 'table', 'Creates a table from a list of row value lists.'],
	['Table.FromValue', 'value as any, optional options as nullable record', 'table', 'Converts a scalar, list, or record into a table.'],
	['Table.FuzzyGroup', 'table as table, key as any, aggregatedColumns as list, optional options as nullable record', 'table', 'Groups rows using fuzzy string matching on key columns.'],
	['Table.FuzzyJoin', 'table1 as table, key1 as any, table2 as table, key2 as any, optional joinKind as nullable number, optional joinOptions as nullable record', 'table', 'Joins two tables using fuzzy matching on key columns.'],
	['Table.FuzzyNestedJoin', 'table1 as table, key1 as any, table2 as table, key2 as any, newColumnName as text, optional joinKind as nullable number, optional joinOptions as nullable record', 'table', 'Performs a fuzzy join and nests matching rows from table2 in newColumnName.'],
	['Table.Group', 'table as table, key as any, aggregatedColumns as list, optional groupKind as nullable number, optional comparer as nullable function', 'table', 'Groups rows of table by key columns and computes aggregatedColumns.'],
	['Table.HasColumns', 'table as table, columns as any', 'logical', 'Indicates whether the table contains all specified column names.'],
	['Table.InsertRows', 'table as table, offset as number, rows as list', 'table', 'Inserts a list of record rows into the table at offset.'],
	['Table.IsDistinct', 'table as table, optional comparisonCriteria as any', 'logical', 'Indicates whether the table contains only distinct rows.'],
	['Table.IsEmpty', 'table as table', 'logical', 'Indicates whether the table contains zero rows.'],
	['Table.Join', 'table1 as table, key1 as any, table2 as table, key2 as any, optional joinKind as nullable number, optional joinAlgorithm as nullable number, optional keyEqualityComparers as nullable list', 'table', 'Joins rows of table1 with table2 based on equality of key columns.'],
	['Table.Keys', 'table as table', 'list', 'Returns the list of key definitions on the table.'],
	['Table.Last', 'table as table, optional default as any', 'any', 'Returns the last row of the table as a record, or default if empty.'],
	['Table.LastN', 'table as table, countOrCondition as any', 'table', 'Returns the last N rows of the table, or trailing rows matching a condition.'],
	['Table.MatchesAllRows', 'table as table, condition as function', 'logical', 'Indicates whether all rows in the table satisfy condition.'],
	['Table.MatchesAnyRows', 'table as table, condition as function', 'logical', 'Indicates whether any row in the table satisfies condition.'],
	['Table.Max', 'table as table, comparisonCriteria as any, optional default as any', 'any', 'Returns the largest row in the table given comparisonCriteria.'],
	['Table.MaxN', 'table as table, comparisonCriteria as any, countOrCondition as any', 'table', 'Returns the largest N rows in the table given comparisonCriteria.'],
	['Table.Min', 'table as table, comparisonCriteria as any, optional default as any', 'any', 'Returns the smallest row in the table given comparisonCriteria.'],
	['Table.MinN', 'table as table, comparisonCriteria as any, countOrCondition as any', 'table', 'Returns the smallest N rows in the table given comparisonCriteria.'],
	['Table.NestedJoin', 'table1 as table, key1 as any, table2 as table, key2 as any, newColumnName as text, optional joinKind as nullable number, optional keyEqualityComparers as nullable list', 'table', 'Joins table1 and table2 and puts matching rows from table2 into a nested table column.'],
	['Table.Partition', 'table as table, column as text, groups as number, hash as function', 'list', 'Partitions a table into a list of groups tables based on hash of column.'],
	['Table.Pivot', 'table as table, pivotValues as list, attributeColumn as text, valueColumn as text, optional aggregationFunction as nullable function', 'table', 'Pivots unique values from attributeColumn into new columns using valueColumn.'],
	['Table.PositionOf', 'table as table, row as record, optional occurrence as any, optional equationCriteria as any', 'any', 'Returns the 0-based row position of the specified record in the table.'],
	['Table.PositionOfAny', 'table as table, rows as list, optional occurrence as any, optional equationCriteria as any', 'any', 'Returns the 0-based row position of any of the specified records.'],
	['Table.PrefixColumns', 'table as table, prefix as text', 'table', 'Prefixes all column names in the table with prefix followed by a dot.'],
	['Table.Profile', 'table as table, optional additionalAggregates as nullable list', 'table', 'Returns a profile summary (min, max, average, count, nulls, distinct) for each column.'],
	['Table.PromoteHeaders', 'table as table, optional options as nullable record', 'table', 'Promotes the first row of values to become the table column headers.'],
	['Table.Range', 'table as table, offset as number, optional count as nullable number', 'table', 'Returns a subset of rows starting at offset for count rows.'],
	['Table.RemoveColumns', 'table as table, columns as any, optional missingField as nullable number', 'table', 'Removes the specified column or list of columns from the table.'],
	['Table.RemoveFirstN', 'table as table, optional countOrCondition as any', 'table', 'Removes the first N rows (default 1) or leading rows matching a condition.'],
	['Table.RemoveLastN', 'table as table, optional countOrCondition as any', 'table', 'Removes the last N rows (default 1) or trailing rows matching a condition.'],
	['Table.RemoveMatchingRows', 'table as table, rows as list, optional equationCriteria as any', 'table', 'Removes all occurrences of the specified record rows from the table.'],
	['Table.RemoveRows', 'table as table, offset as number, optional count as nullable number', 'table', 'Removes count rows (default 1) starting at offset.'],
	['Table.RemoveRowsWithErrors', 'table as table, optional columns as nullable list', 'table', 'Removes rows containing error values in any or the specified columns.'],
	['Table.RenameColumns', 'table as table, renames as list, optional missingField as nullable number', 'table', 'Renames columns according to `{oldName, newName}` pairs.'],
	['Table.ReorderColumns', 'table as table, columnOrder as list, optional missingField as nullable number', 'table', 'Reorders columns to match columnOrder.'],
	['Table.Repeat', 'table as table, count as number', 'table', 'Repeats the rows of the table count times.'],
	['Table.ReplaceErrorValues', 'table as table, errorReplacement as list', 'table', 'Replaces error values in specified columns using `{columnName, replacementValue}` pairs.'],
	['Table.ReplaceMatchingRows', 'table as table, replacements as list, optional equationCriteria as any', 'table', 'Replaces matching rows according to `{oldRow, newRow}` pairs.'],
	['Table.ReplaceRows', 'table as table, offset as number, count as number, rows as list', 'table', 'Replaces count rows starting at offset with rows.'],
	['Table.ReplaceValue', 'table as table, oldValue as any, newValue as any, replacer as function, columnsToSearch as list', 'table', 'Replaces oldValue with newValue in columnsToSearch using replacer (e.g. Replacer.ReplaceText).'],
	['Table.ReverseRows', 'table as table', 'table', 'Reverses the order of rows in the table.'],
	['Table.RowCount', 'table as table', 'number', 'Returns the number of rows in the table.'],
	['Table.Schema', 'table as table', 'table', 'Returns a table describing the schema (names, positions, types, facets) of each column.'],
	['Table.SelectColumns', 'table as table, columns as any, optional missingField as nullable number', 'table', 'Returns a table containing only the specified columns.'],
	['Table.SelectRows', 'table as table, condition as function', 'table', 'Returns a table of rows that match the selection condition (e.g. `each [Amount] > 0`).'],
	['Table.SelectRowsWithErrors', 'table as table, optional columns as nullable list', 'table', 'Returns only rows that contain an error in at least one (or specified) column.'],
	['Table.SingleRow', 'table as table', 'record', 'Returns the single row of a one-row table, or raises an error otherwise.'],
	['Table.Skip', 'table as table, optional countOrCondition as any', 'table', 'Skips the first N rows (default 1) or leading rows matching a condition.'],
	['Table.Sort', 'table as table, comparisonCriteria as any', 'table', 'Sorts rows of the table using comparisonCriteria (e.g. `{{"Col", Order.Descending}}`).'],
	['Table.Split', 'table as table, pageSize as number', 'list', 'Splits a table into a list of tables each with at most pageSize rows.'],
	['Table.SplitAt', 'table as table, count as number', 'list', 'Returns a two-element list containing the first count rows and the remaining rows.'],
	['Table.SplitColumn', 'table as table, sourceColumn as text, splitter as function, optional columnNamesOrNumber as any, optional default as any, optional extraColumns as any', 'table', 'Splits a column into multiple columns using a Splitter function.'],
	['Table.StopFolding', 'table as table', 'table', 'Prevents downstream operations from folding back to the original data source.'],
	['Table.ToColumns', 'table as table', 'list', 'Converts a table into a list of column value lists.'],
	['Table.ToList', 'table as table, optional combiner as nullable function', 'list', 'Converts a table into a list by applying combiner to each row.'],
	['Table.ToRecords', 'table as table', 'list', 'Converts a table into a list of records (one per row).'],
	['Table.ToRows', 'table as table', 'list', 'Converts a table into a list of row value lists.'],
	['Table.TransformColumnNames', 'table as table, nameGenerator as function, optional options as nullable record', 'table', 'Transforms all column names using nameGenerator.'],
	['Table.TransformColumns', 'table as table, transformOperations as list, optional defaultTransformation as nullable function, optional missingField as nullable number', 'table', 'Applies transformation functions to specified columns.'],
	['Table.TransformColumnTypes', 'table as table, typeTransformations as list, optional culture as nullable text', 'table', 'Applies type conversions to specified columns (e.g. `{{"Amount", Int64.Type}}`).'],
	['Table.TransformRows', 'table as table, transform as function', 'list', 'Applies transform to each row record and returns the resulting list.'],
	['Table.Transpose', 'table as table, optional columns as any', 'table', 'Transposes rows into columns and columns into rows.'],
	['Table.Unpivot', 'table as table, pivotColumns as list, attributeColumn as text, valueColumn as text', 'table', 'Unpivots the specified columns into attribute-value pairs.'],
	['Table.UnpivotOtherColumns', 'table as table, pivotColumns as list, attributeColumn as text, valueColumn as text', 'table', 'Unpivots all columns except pivotColumns into attribute-value pairs.'],
	['Table.View', 'table as nullable table, handlers as record', 'table', 'Creates a custom table view with query-folding handlers.'],

	// --- List ---
	['List.Accumulate', 'list as list, seed as any, accumulator as function', 'any', 'Accumulates a summary value from items in list starting with seed.'],
	['List.AllTrue', 'list as list', 'logical', 'Returns true if all expressions in list are true.'],
	['List.Alternate', 'list as list, count as number, optional repeatInterval as nullable number, optional offset as nullable number', 'list', 'Returns a list comprised of alternating elements from list.'],
	['List.AnyTrue', 'list as list', 'logical', 'Returns true if any expression in list is true.'],
	['List.Average', 'list as list, optional precision as nullable number', 'any', 'Returns the average value of non-null items in list.'],
	['List.Buffer', 'list as list', 'list', 'Buffers the list in memory.'],
	['List.Combine', 'lists as list', 'list', 'Merges a list of lists into a single flattened list.'],
	['List.Contains', 'list as list, value as any, optional equationCriteria as any', 'logical', 'Indicates whether list contains value.'],
	['List.ContainsAll', 'list as list, values as list, optional equationCriteria as any', 'logical', 'Indicates whether list contains all items in values.'],
	['List.ContainsAny', 'list as list, values as list, optional equationCriteria as any', 'logical', 'Indicates whether list contains any item in values.'],
	['List.Count', 'list as list', 'number', 'Returns the number of items in list.'],
	['List.Dates', 'start as date, count as number, step as duration', 'list', 'Generates a list of count dates starting at start incrementing by step.'],
	['List.DateTimes', 'start as datetime, count as number, step as duration', 'list', 'Generates a list of count datetimes starting at start incrementing by step.'],
	['List.DateTimeZones', 'start as datetimezone, count as number, step as duration', 'list', 'Generates a list of count datetimezones starting at start incrementing by step.'],
	['List.Difference', 'list1 as list, list2 as list, optional equationCriteria as any', 'list', 'Returns items in list1 that do not appear in list2.'],
	['List.Distinct', 'list as list, optional equationCriteria as any', 'list', 'Returns a list with duplicate values removed.'],
	['List.Durations', 'start as duration, count as number, step as duration', 'list', 'Generates a list of count durations starting at start incrementing by step.'],
	['List.FindText', 'list as list, text as text', 'list', 'Returns text items in list that contain text.'],
	['List.First', 'list as list, optional defaultValue as any', 'any', 'Returns the first item of list, or defaultValue if empty.'],
	['List.FirstN', 'list as list, countOrCondition as any', 'list', 'Returns the first N items or leading items matching a condition.'],
	['List.Generate', 'initial as function, condition as function, next as function, optional selector as nullable function', 'list', 'Generates a list of values iteratively using initial, condition, next, and optional selector.'],
	['List.InsertRange', 'list as list, index as number, values as list', 'list', 'Inserts values into list at index.'],
	['List.Intersect', 'lists as list, optional equationCriteria as any', 'list', 'Returns the intersection of all lists in lists.'],
	['List.IsDistinct', 'list as list, optional equationCriteria as any', 'logical', 'Indicates whether list has no duplicate items.'],
	['List.IsEmpty', 'list as list', 'logical', 'Indicates whether list is empty.'],
	['List.Last', 'list as list, optional defaultValue as any', 'any', 'Returns the last item of list, or defaultValue if empty.'],
	['List.LastN', 'list as list, countOrCondition as any', 'list', 'Returns the last N items or trailing items matching a condition.'],
	['List.MatchesAll', 'list as list, condition as function', 'logical', 'Returns true if all items in list satisfy condition.'],
	['List.MatchesAny', 'list as list, condition as function', 'logical', 'Returns true if any item in list satisfies condition.'],
	['List.Max', 'list as list, optional default as any, optional comparisonCriteria as any, optional includeNulls as nullable logical', 'any', 'Returns the maximum item in list.'],
	['List.MaxN', 'list as list, countOrCondition as any, optional comparisonCriteria as any, optional includeNulls as nullable logical', 'list', 'Returns the largest N items in list.'],
	['List.Median', 'list as list, optional comparisonCriteria as any', 'any', 'Returns the median value of list.'],
	['List.Min', 'list as list, optional default as any, optional comparisonCriteria as any, optional includeNulls as nullable logical', 'any', 'Returns the minimum item in list.'],
	['List.MinN', 'list as list, countOrCondition as any, optional comparisonCriteria as any, optional includeNulls as nullable logical', 'list', 'Returns the smallest N items in list.'],
	['List.Mode', 'list as list, optional equationCriteria as any', 'any', 'Returns the most frequently occurring item in list.'],
	['List.Modes', 'list as list, optional equationCriteria as any', 'list', 'Returns all most frequently occurring items in list.'],
	['List.NonNullCount', 'list as list', 'number', 'Returns the number of non-null items in list.'],
	['List.Numbers', 'start as number, count as number, optional increment as nullable number', 'list', 'Generates a list of count numbers starting at start incrementing by increment.'],
	['List.PositionOf', 'list as list, value as any, optional occurrence as nullable number, optional equationCriteria as any', 'any', 'Returns the 0-based index of value in list.'],
	['List.PositionOfAny', 'list as list, values as list, optional occurrence as nullable number, optional equationCriteria as any', 'any', 'Returns the 0-based index of any item in values within list.'],
	['List.Product', 'numbersList as list, optional precision as nullable number', 'nullable number', 'Returns the product of non-null numbers in numbersList.'],
	['List.Random', 'count as number, optional seed as nullable number', 'list', 'Returns a list of count random numbers between 0 and 1.'],
	['List.Range', 'list as list, offset as number, optional count as nullable number', 'list', 'Returns a subset of list starting at offset.'],
	['List.RemoveFirstN', 'list as list, optional countOrCondition as any', 'list', 'Removes the first N items or leading matching items.'],
	['List.RemoveItems', 'list1 as list, list2 as list', 'list', 'Removes all occurrences of items in list2 from list1.'],
	['List.RemoveLastN', 'list as list, optional countOrCondition as any', 'list', 'Removes the last N items or trailing matching items.'],
	['List.RemoveMatchingItems', 'list1 as list, list2 as list, optional equationCriteria as any', 'list', 'Removes items from list1 that match items in list2.'],
	['List.RemoveNulls', 'list as list', 'list', 'Removes all null values from list.'],
	['List.RemoveRange', 'list as list, index as number, optional count as nullable number', 'list', 'Removes count items starting at index.'],
	['List.Repeat', 'list as list, count as number', 'list', 'Repeats list count times.'],
	['List.ReplaceMatchingItems', 'list as list, replacements as list, optional equationCriteria as any', 'list', 'Replaces items according to `{old, new}` pairs.'],
	['List.ReplaceRange', 'list as list, index as number, count as number, replaceWith as list', 'list', 'Replaces count items starting at index with replaceWith.'],
	['List.ReplaceValue', 'list as list, oldValue as any, newValue as any, replacer as function', 'list', 'Replaces oldValue with newValue using replacer.'],
	['List.Reverse', 'list as list', 'list', 'Reverses the order of items in list.'],
	['List.Select', 'list as list, selection as function', 'list', 'Returns items in list that match the selection predicate.'],
	['List.Single', 'list as list', 'any', 'Returns the single item of a one-element list, or raises an error.'],
	['List.SingleOrDefault', 'list as list, optional default as any', 'any', 'Returns the single item of a one-element list, or default if empty.'],
	['List.Skip', 'list as list, optional countOrCondition as any', 'list', 'Skips the first N items or leading matching items.'],
	['List.Sort', 'list as list, optional comparisonCriteria as any', 'list', 'Sorts list according to comparisonCriteria.'],
	['List.Split', 'list as list, pageSize as number', 'list', 'Splits list into a list of lists each of size pageSize.'],
	['List.StandardDeviation', 'numbersList as list', 'nullable number', 'Returns the sample standard deviation of numbersList.'],
	['List.Sum', 'list as list, optional precision as nullable number', 'any', 'Returns the sum of non-null items in list.'],
	['List.Times', 'start as time, count as number, step as duration', 'list', 'Generates a list of count times starting at start incrementing by step.'],
	['List.Transform', 'list as list, transform as function', 'list', 'Transforms each item in list using transform.'],
	['List.TransformMany', 'list as list, collectionTransform as function, resultTransform as function', 'list', 'Projects each item to a list and flattens with resultTransform.'],
	['List.Union', 'lists as list, optional equationCriteria as any', 'list', 'Returns the distinct union of all lists in lists.'],
	['List.Zip', 'lists as list', 'list', 'Combines corresponding elements of multiple lists into a list of tuples.'],

	// --- Record ---
	['Record.AddField', 'record as record, fieldName as text, value as any, optional delayed as nullable logical', 'record', 'Adds a new field to record.'],
	['Record.Combine', 'records as list', 'record', 'Combines a list of records into one record (later fields overwrite earlier ones).'],
	['Record.Field', 'record as record, field as text', 'any', 'Returns the value of the specified field in record.'],
	['Record.FieldCount', 'record as record', 'number', 'Returns the number of fields in record.'],
	['Record.FieldNames', 'record as record', 'list', 'Returns the field names of record as a list of text.'],
	['Record.FieldOrDefault', 'record as record, field as text, optional defaultValue as any', 'any', 'Returns the value of field, or defaultValue if the field does not exist.'],
	['Record.FieldValues', 'record as record', 'list', 'Returns the field values of record as a list.'],
	['Record.FromList', 'list as list, fields as any', 'record', 'Creates a record from a list of values and a list of field names or record type.'],
	['Record.FromTable', 'table as table', 'record', 'Creates a record from a two-column `[Name, Value]` table.'],
	['Record.HasFields', 'record as record, fields as any', 'logical', 'Indicates whether record contains the specified field(s).'],
	['Record.RemoveFields', 'record as record, fields as any, optional missingField as nullable number', 'record', 'Removes the specified field(s) from record.'],
	['Record.RenameFields', 'record as record, renames as list, optional missingField as nullable number', 'record', 'Renames fields according to `{oldName, newName}` pairs.'],
	['Record.ReorderFields', 'record as record, fieldOrder as list, optional missingField as nullable number', 'record', 'Reorders fields of record to match fieldOrder.'],
	['Record.SelectFields', 'record as record, fields as any, optional missingField as nullable number', 'record', 'Returns a record containing only the specified fields.'],
	['Record.ToList', 'record as record', 'list', 'Returns the field values of record as a list.'],
	['Record.ToTable', 'record as record', 'table', 'Converts record into a two-column `[Name, Value]` table.'],
	['Record.TransformFields', 'record as record, transformOperations as list, optional missingField as nullable number', 'record', 'Applies transformation functions to specified fields of record.'],

	// --- Text ---
	['Text.AfterDelimiter', 'text as nullable text, delimiter as text, optional index as any', 'nullable text', 'Returns the portion of text after the specified delimiter.'],
	['Text.At', 'text as nullable text, index as number', 'nullable text', 'Returns the single character at 0-based index in text.'],
	['Text.BeforeDelimiter', 'text as nullable text, delimiter as text, optional index as any', 'nullable text', 'Returns the portion of text before the specified delimiter.'],
	['Text.BetweenDelimiters', 'text as nullable text, startDelimiter as text, endDelimiter as text, optional startIndex as any, optional endIndex as any', 'nullable text', 'Returns the portion of text between startDelimiter and endDelimiter.'],
	['Text.Clean', 'text as nullable text', 'nullable text', 'Removes control characters from text.'],
	['Text.Combine', 'texts as list, optional separator as nullable text', 'text', 'Concatenates a list of text values using an optional separator.'],
	['Text.Contains', 'text as nullable text, substring as text, optional comparer as nullable function', 'nullable logical', 'Indicates whether text contains substring.'],
	['Text.End', 'text as nullable text, count as number', 'nullable text', 'Returns the last count characters of text.'],
	['Text.EndsWith', 'text as nullable text, substring as text, optional comparer as nullable function', 'nullable logical', 'Indicates whether text ends with substring.'],
	['Text.Format', 'formatString as text, arguments as any, optional culture as nullable text', 'text', 'Formats a template string using positional or named arguments.'],
	['Text.From', 'value as any, optional culture as nullable text', 'nullable text', 'Converts a value to its text representation.'],
	['Text.FromBinary', 'binary as nullable binary, optional encoding as nullable number', 'nullable text', 'Decodes a binary value to text using the specified TextEncoding.'],
	['Text.Insert', 'text as nullable text, offset as number, newText as text', 'nullable text', 'Inserts newText into text at offset.'],
	['Text.Length', 'text as nullable text', 'nullable number', 'Returns the number of characters in text.'],
	['Text.Lower', 'text as nullable text, optional culture as nullable text', 'nullable text', 'Converts text to lowercase.'],
	['Text.Middle', 'text as nullable text, start as number, optional count as nullable number', 'nullable text', 'Returns count characters starting at 0-based start.'],
	['Text.NewGuid', '', 'text', 'Returns a newly generated GUID string.'],
	['Text.PadEnd', 'text as nullable text, count as number, optional character as nullable text', 'nullable text', 'Pads the end of text to length count.'],
	['Text.PadStart', 'text as nullable text, count as number, optional character as nullable text', 'nullable text', 'Pads the start of text to length count.'],
	['Text.PositionOf', 'text as text, substring as text, optional occurrence as nullable number, optional comparer as nullable function', 'any', 'Returns the 0-based position of substring in text.'],
	['Text.PositionOfAny', 'text as text, characters as list, optional occurrence as nullable number', 'any', 'Returns the 0-based position of any character in characters.'],
	['Text.Proper', 'text as nullable text, optional culture as nullable text', 'nullable text', 'Capitalizes the first letter of each word in text.'],
	['Text.Range', 'text as nullable text, offset as number, optional count as nullable number', 'nullable text', 'Returns a substring starting at offset for count characters.'],
	['Text.Remove', 'text as nullable text, removeChars as any', 'nullable text', 'Removes all occurrences of removeChars from text.'],
	['Text.RemoveRange', 'text as nullable text, offset as number, optional count as nullable number', 'nullable text', 'Removes count characters starting at offset.'],
	['Text.Repeat', 'text as nullable text, count as number', 'nullable text', 'Repeats text count times.'],
	['Text.Replace', 'text as nullable text, oldText as text, newText as text', 'nullable text', 'Replaces all occurrences of oldText with newText.'],
	['Text.ReplaceRange', 'text as nullable text, offset as number, count as number, newText as text', 'nullable text', 'Replaces count characters starting at offset with newText.'],
	['Text.Reverse', 'text as nullable text', 'nullable text', 'Reverses the characters in text.'],
	['Text.Select', 'text as nullable text, selectChars as any', 'nullable text', 'Keeps only characters present in selectChars.'],
	['Text.Split', 'text as text, separator as text', 'list', 'Splits text into a list of text values at separator.'],
	['Text.SplitAny', 'text as text, separators as text', 'list', 'Splits text at any character in separators.'],
	['Text.Start', 'text as nullable text, count as number', 'nullable text', 'Returns the first count characters of text.'],
	['Text.StartsWith', 'text as nullable text, substring as text, optional comparer as nullable function', 'nullable logical', 'Indicates whether text starts with substring.'],
	['Text.ToBinary', 'text as nullable text, optional encoding as nullable number, optional includeByteOrderMark as nullable logical', 'nullable binary', 'Encodes text to a binary value.'],
	['Text.ToList', 'text as text', 'list', 'Returns a list of single-character strings from text.'],
	['Text.Trim', 'text as nullable text, optional trim as any', 'nullable text', 'Removes leading and trailing whitespace (or specified characters).'],
	['Text.TrimEnd', 'text as nullable text, optional trim as any', 'nullable text', 'Removes trailing whitespace (or specified characters).'],
	['Text.TrimStart', 'text as nullable text, optional trim as any', 'nullable text', 'Removes leading whitespace (or specified characters).'],
	['Text.Upper', 'text as nullable text, optional culture as nullable text', 'nullable text', 'Converts text to uppercase.'],

	// --- Number ---
	['Number.Abs', 'number as nullable number', 'nullable number', 'Returns the absolute value of number.'],
	['Number.Acos', 'number as nullable number', 'nullable number', 'Returns the arccosine of number in radians.'],
	['Number.Asin', 'number as nullable number', 'nullable number', 'Returns the arcsine of number in radians.'],
	['Number.Atan', 'number as nullable number', 'nullable number', 'Returns the arctangent of number in radians.'],
	['Number.Atan2', 'y as nullable number, x as nullable number', 'nullable number', 'Returns the angle whose tangent is y/x.'],
	['Number.BitwiseAnd', 'number1 as nullable number, number2 as nullable number', 'nullable number', 'Performs bitwise AND on two integers.'],
	['Number.BitwiseNot', 'number as nullable number', 'nullable number', 'Performs bitwise NOT on an integer.'],
	['Number.BitwiseOr', 'number1 as nullable number, number2 as nullable number', 'nullable number', 'Performs bitwise OR on two integers.'],
	['Number.BitwiseShiftLeft', 'number1 as nullable number, number2 as nullable number', 'nullable number', 'Shifts bits left.'],
	['Number.BitwiseShiftRight', 'number1 as nullable number, number2 as nullable number', 'nullable number', 'Shifts bits right.'],
	['Number.BitwiseXor', 'number1 as nullable number, number2 as nullable number', 'nullable number', 'Performs bitwise XOR on two integers.'],
	['Number.Combinations', 'setSize as nullable number, combinationSize as nullable number', 'nullable number', 'Returns the number of unique combinations.'],
	['Number.Cos', 'number as nullable number', 'nullable number', 'Returns the cosine of number.'],
	['Number.Exp', 'number as nullable number', 'nullable number', 'Returns e raised to the power of number.'],
	['Number.Factorial', 'number as nullable number', 'nullable number', 'Returns the factorial of number.'],
	['Number.From', 'value as any, optional culture as nullable text', 'nullable number', 'Converts a value to a number.'],
	['Number.FromText', 'text as nullable text, optional culture as nullable text', 'nullable number', 'Parses a number from text.'],
	['Number.IntegerDivide', 'number1 as nullable number, number2 as nullable number, optional precision as nullable number', 'nullable number', 'Returns the integer quotient of number1 divided by number2.'],
	['Number.IsEven', 'number as number', 'logical', 'Indicates whether number is even.'],
	['Number.IsNaN', 'number as number', 'logical', 'Indicates whether number is NaN.'],
	['Number.IsOdd', 'number as number', 'logical', 'Indicates whether number is odd.'],
	['Number.Ln', 'number as nullable number', 'nullable number', 'Returns the natural logarithm of number.'],
	['Number.Log', 'number as nullable number, optional base as nullable number', 'nullable number', 'Returns the logarithm of number to base (default e).'],
	['Number.Log10', 'number as nullable number', 'nullable number', 'Returns the base-10 logarithm of number.'],
	['Number.Mod', 'number as nullable number, divisor as nullable number, optional precision as nullable number', 'nullable number', 'Returns the remainder of integer division.'],
	['Number.Power', 'number as nullable number, power as nullable number', 'nullable number', 'Raises number to power.'],
	['Number.Random', '', 'number', 'Returns a random number between 0 and 1.'],
	['Number.RandomBetween', 'bottom as number, top as number', 'number', 'Returns a random number between bottom and top.'],
	['Number.Round', 'number as nullable number, optional digits as nullable number, optional roundingMode as nullable number', 'nullable number', 'Rounds number to the specified digits using roundingMode.'],
	['Number.RoundAwayFromZero', 'number as nullable number, optional digits as nullable number', 'nullable number', 'Rounds away from zero.'],
	['Number.RoundDown', 'number as nullable number, optional digits as nullable number', 'nullable number', 'Rounds down toward negative infinity.'],
	['Number.RoundTowardZero', 'number as nullable number, optional digits as nullable number', 'nullable number', 'Rounds toward zero.'],
	['Number.RoundUp', 'number as nullable number, optional digits as nullable number', 'nullable number', 'Rounds up toward positive infinity.'],
	['Number.Sign', 'number as nullable number', 'nullable number', 'Returns -1, 0, or 1 indicating the sign of number.'],
	['Number.Sin', 'number as nullable number', 'nullable number', 'Returns the sine of number.'],
	['Number.Sqrt', 'number as nullable number', 'nullable number', 'Returns the square root of number.'],
	['Number.Tan', 'number as nullable number', 'nullable number', 'Returns the tangent of number.'],
	['Number.ToText', 'number as nullable number, optional format as nullable text, optional culture as nullable text', 'nullable text', 'Formats number as text.'],

	// --- Date / DateTime / DateTimeZone / Time / Duration ---
	['Date.AddDays', 'dateTime as any, numberOfDays as number', 'any', 'Adds numberOfDays to a date/datetime value.'],
	['Date.AddMonths', 'dateTime as any, numberOfMonths as number', 'any', 'Adds numberOfMonths to a date/datetime value.'],
	['Date.AddQuarters', 'dateTime as any, numberOfQuarters as number', 'any', 'Adds numberOfQuarters to a date/datetime value.'],
	['Date.AddWeeks', 'dateTime as any, numberOfWeeks as number', 'any', 'Adds numberOfWeeks to a date/datetime value.'],
	['Date.AddYears', 'dateTime as any, numberOfYears as number', 'any', 'Adds numberOfYears to a date/datetime value.'],
	['Date.Day', 'dateTime as any', 'nullable number', 'Returns the day of the month (1-31).'],
	['Date.DayOfWeek', 'dateTime as any, optional firstDayOfWeek as nullable number', 'nullable number', 'Returns the day of the week (0-6).'],
	['Date.DayOfWeekName', 'date as any, optional culture as nullable text', 'nullable text', 'Returns the localized weekday name.'],
	['Date.DayOfYear', 'dateTime as any', 'nullable number', 'Returns the day of the year (1-366).'],
	['Date.DaysInMonth', 'dateTime as any', 'nullable number', 'Returns the number of days in the month.'],
	['Date.EndOfDay', 'dateTime as any', 'any', 'Returns the end of the day.'],
	['Date.EndOfMonth', 'dateTime as any', 'any', 'Returns the last day of the month.'],
	['Date.EndOfQuarter', 'dateTime as any', 'any', 'Returns the last day of the quarter.'],
	['Date.EndOfWeek', 'dateTime as any, optional firstDayOfWeek as nullable number', 'any', 'Returns the last day of the week.'],
	['Date.EndOfYear', 'dateTime as any', 'any', 'Returns the last day of the year.'],
	['Date.From', 'value as any, optional culture as nullable text', 'nullable date', 'Converts a value to a date.'],
	['Date.FromText', 'text as nullable text, optional options as any', 'nullable date', 'Parses a date from text.'],
	['Date.IsInCurrentDay', 'dateTime as any', 'nullable logical', 'Indicates whether the date is today.'],
	['Date.IsInCurrentMonth', 'dateTime as any', 'nullable logical', 'Indicates whether the date is in the current month.'],
	['Date.IsInCurrentQuarter', 'dateTime as any', 'nullable logical', 'Indicates whether the date is in the current quarter.'],
	['Date.IsInCurrentWeek', 'dateTime as any', 'nullable logical', 'Indicates whether the date is in the current week.'],
	['Date.IsInCurrentYear', 'dateTime as any', 'nullable logical', 'Indicates whether the date is in the current year.'],
	['Date.IsInYearToDate', 'dateTime as any', 'nullable logical', 'Indicates whether the date is in the current year up to today.'],
	['Date.IsLeapYear', 'dateTime as any', 'nullable logical', 'Indicates whether the year is a leap year.'],
	['Date.Month', 'dateTime as any', 'nullable number', 'Returns the month number (1-12).'],
	['Date.MonthName', 'date as any, optional culture as nullable text', 'nullable text', 'Returns the localized month name.'],
	['Date.QuarterOfYear', 'dateTime as any', 'nullable number', 'Returns the quarter (1-4).'],
	['Date.StartOfDay', 'dateTime as any', 'any', 'Returns the start of the day.'],
	['Date.StartOfMonth', 'dateTime as any', 'any', 'Returns the first day of the month.'],
	['Date.StartOfQuarter', 'dateTime as any', 'any', 'Returns the first day of the quarter.'],
	['Date.StartOfWeek', 'dateTime as any, optional firstDayOfWeek as nullable number', 'any', 'Returns the first day of the week.'],
	['Date.StartOfYear', 'dateTime as any', 'any', 'Returns the first day of the year.'],
	['Date.ToRecord', 'date as date', 'record', 'Returns a record with Year, Month, and Day fields.'],
	['Date.ToText', 'date as nullable date, optional options as any, optional culture as nullable text', 'nullable text', 'Formats date as text.'],
	['Date.WeekOfMonth', 'dateTime as any, optional firstDayOfWeek as nullable number', 'nullable number', 'Returns the week of the month.'],
	['Date.WeekOfYear', 'dateTime as any, optional firstDayOfWeek as nullable number', 'nullable number', 'Returns the week of the year.'],
	['Date.Year', 'dateTime as any', 'nullable number', 'Returns the year component.'],
	['DateTime.Date', 'dateTime as any', 'nullable date', 'Returns the date portion of a datetime.'],
	['DateTime.FixedLocalNow', '', 'datetime', 'Returns the current local datetime fixed for the query evaluation.'],
	['DateTime.From', 'value as any, optional culture as nullable text', 'nullable datetime', 'Converts a value to a datetime.'],
	['DateTime.FromText', 'text as nullable text, optional options as any', 'nullable datetime', 'Parses a datetime from text.'],
	['DateTime.LocalNow', '', 'datetime', 'Returns the current local datetime.'],
	['DateTime.Time', 'dateTime as any', 'nullable time', 'Returns the time portion of a datetime.'],
	['DateTime.ToText', 'dateTime as nullable datetime, optional options as any, optional culture as nullable text', 'nullable text', 'Formats datetime as text.'],
	['DateTimeZone.FixedLocalNow', '', 'datetimezone', 'Returns the current local datetimezone fixed for the evaluation.'],
	['DateTimeZone.FixedUtcNow', '', 'datetimezone', 'Returns the current UTC datetimezone fixed for the evaluation.'],
	['DateTimeZone.From', 'value as any, optional culture as nullable text', 'nullable datetimezone', 'Converts a value to a datetimezone.'],
	['DateTimeZone.LocalNow', '', 'datetimezone', 'Returns the current local datetimezone.'],
	['DateTimeZone.RemoveZone', 'dateTimeZone as nullable datetimezone', 'nullable datetime', 'Removes timezone offset information.'],
	['DateTimeZone.SwitchZone', 'dateTimeZone as nullable datetimezone, timezoneHours as number, optional timezoneMinutes as nullable number', 'nullable datetimezone', 'Converts a datetimezone to another timezone offset.'],
	['DateTimeZone.ToLocal', 'dateTimeZone as nullable datetimezone', 'nullable datetimezone', 'Converts a datetimezone to local time.'],
	['DateTimeZone.ToUtc', 'dateTimeZone as nullable datetimezone', 'nullable datetimezone', 'Converts a datetimezone to UTC.'],
	['DateTimeZone.UtcNow', '', 'datetimezone', 'Returns the current UTC datetimezone.'],
	['Time.From', 'value as any, optional culture as nullable text', 'nullable time', 'Converts a value to a time.'],
	['Time.FromText', 'text as nullable text, optional options as any', 'nullable time', 'Parses a time from text.'],
	['Time.Hour', 'dateTime as any', 'nullable number', 'Returns the hour component (0-23).'],
	['Time.Minute', 'dateTime as any', 'nullable number', 'Returns the minute component (0-59).'],
	['Time.Second', 'dateTime as any', 'nullable number', 'Returns the second component.'],
	['Time.ToText', 'time as nullable time, optional options as any, optional culture as nullable text', 'nullable text', 'Formats time as text.'],
	['Duration.Days', 'duration as nullable duration', 'nullable number', 'Returns the whole days portion of duration.'],
	['Duration.From', 'value as any', 'nullable duration', 'Converts a value to a duration.'],
	['Duration.FromText', 'text as nullable text', 'nullable duration', 'Parses a duration from text.'],
	['Duration.Hours', 'duration as nullable duration', 'nullable number', 'Returns the hours component of duration.'],
	['Duration.Minutes', 'duration as nullable duration', 'nullable number', 'Returns the minutes component of duration.'],
	['Duration.Seconds', 'duration as nullable duration', 'nullable number', 'Returns the seconds component of duration.'],
	['Duration.TotalDays', 'duration as nullable duration', 'nullable number', 'Returns total days represented by duration.'],
	['Duration.TotalHours', 'duration as nullable duration', 'nullable number', 'Returns total hours represented by duration.'],
	['Duration.TotalMinutes', 'duration as nullable duration', 'nullable number', 'Returns total minutes represented by duration.'],
	['Duration.TotalSeconds', 'duration as nullable duration', 'nullable number', 'Returns total seconds represented by duration.'],

	// --- Data Sources & Parsers ---
	['File.Contents', 'path as text, optional options as nullable record', 'binary', 'Returns the contents of the file at path as a binary value.'],
	['Folder.Files', 'path as text, optional options as nullable record', 'table', 'Returns a table of all files in path and its subfolders.'],
	['Folder.Contents', 'path as text, optional options as nullable record', 'table', 'Returns a table of immediate files and subfolders in path.'],
	['Csv.Document', 'source as any, optional columns as any, optional delimiter as any, optional extraValues as nullable number, optional encoding as nullable number', 'table', 'Parses a CSV binary or text source into a table.'],
	['Json.Document', 'jsonText as any, optional encoding as nullable number', 'any', 'Parses a JSON binary or text source into M records, lists, and primitives.'],
	['Json.FromValue', 'value as any, optional encoding as nullable number', 'binary', 'Serializes an M value to a JSON binary.'],
	['Xml.Document', 'contents as any, optional encoding as nullable number', 'table', 'Parses an XML document into a nested table representation.'],
	['Xml.Tables', 'contents as any, optional options as nullable record, optional encoding as nullable number', 'table', 'Extracts tables from an XML document.'],
	['Html.Table', 'html as any, columnNameSelectorPairs as list, optional options as nullable record', 'table', 'Extracts a table from HTML using CSS selectors.'],
	['Pdf.Tables', 'file as binary, optional options as nullable record', 'table', 'Extracts tables and pages from a PDF binary.'],
	['Web.Contents', 'url as text, optional options as nullable record', 'binary', 'Downloads content from a URL as a binary value.'],
	['Web.BrowserContents', 'url as text, optional options as nullable record', 'text', 'Returns the rendered HTML of a URL from a headless browser.'],
	['Web.Page', 'html as any', 'table', 'Extracts HTML tables from a web page.'],
	['OData.Feed', 'serviceUri as text, optional headers as nullable record, optional options as any', 'any', 'Connects to an OData feed.'],
	['Sql.Database', 'server as text, database as text, optional options as nullable record', 'table', 'Connects to a SQL Server database.'],
	['Sql.Databases', 'server as text, optional options as nullable record', 'table', 'Lists databases on a SQL Server instance.'],
	['Odbc.DataSource', 'connectionString as any, optional options as nullable record', 'table', 'Returns a table of SQL tables and views from an ODBC data source.'],
	['Odbc.Query', 'connectionString as any, query as text, optional options as nullable record', 'table', 'Evaluates a native SQL query against an ODBC data source.'],
	['OleDb.DataSource', 'connectionString as any, optional options as nullable record', 'table', 'Returns a table of SQL tables and views from an OLE DB data source.'],
	['OleDb.Query', 'connectionString as any, query as text, optional options as nullable record', 'table', 'Evaluates a native SQL query against an OLE DB data source.'],
	['Access.Database', 'database as binary, optional options as nullable record', 'table', 'Returns a structural representation of an Access database binary.'],
	['PostgreSQL.Database', 'server as text, database as text, optional options as nullable record', 'table', 'Connects to a PostgreSQL database.'],
	['MySQL.Database', 'server as text, database as text, optional options as nullable record', 'table', 'Connects to a MySQL database.'],
	['Oracle.Database', 'server as text, optional options as nullable record', 'table', 'Connects to an Oracle database.'],
	['Snowflake.Databases', 'server as text, warehouse as text, optional options as nullable record', 'table', 'Connects to a Snowflake computing warehouse.'],
	['AnalysisServices.Database', 'server as text, database as text, optional options as nullable record', 'table', 'Connects to an Analysis Services database.'],
	['AnalysisServices.Databases', 'server as text, optional options as nullable record', 'table', 'Lists databases on an Analysis Services instance.'],
	['GoogleBigQuery.Database', 'optional options as nullable record', 'table', 'Connects to Google BigQuery.'],
	['AmazonRedshift.Database', 'server as text, database as text, optional options as nullable record', 'table', 'Connects to an Amazon Redshift database.'],
	['Databricks.Catalogs', 'host as text, httpPath as text, optional options as nullable record', 'table', 'Connects to Databricks catalogs.'],
	['SapHana.Database', 'server as text, optional options as nullable record', 'table', 'Connects to an SAP HANA database.'],
	['DB2.Database', 'server as text, database as text, optional options as nullable record', 'table', 'Connects to an IBM DB2 database.'],
	['Teradata.Database', 'server as text, optional options as nullable record', 'table', 'Connects to a Teradata database.'],
	['Sybase.Database', 'server as text, database as text, optional options as nullable record', 'table', 'Connects to a Sybase database.'],
	['Informix.Database', 'server as text, database as text, optional options as nullable record', 'table', 'Connects to an Informix database.'],
	['SharePoint.Files', 'url as text, optional options as nullable record', 'table', 'Lists all files in a SharePoint site.'],
	['SharePoint.Contents', 'url as text, optional options as nullable record', 'table', 'Lists folders and files hierarchically in a SharePoint site.'],
	['SharePoint.Tables', 'url as text, optional options as nullable record', 'table', 'Returns SharePoint lists as tables.'],
	['ActiveDirectory.Domains', 'optional forestRootDomainName as nullable text', 'table', 'Returns Active Directory domains.'],
	['AzureStorage.Blobs', 'account as text, optional options as nullable record', 'table', 'Returns containers from an Azure Blob Storage account.'],
	['AzureStorage.Tables', 'account as text, optional options as nullable record', 'table', 'Returns tables from an Azure Table Storage account.'],

	// --- Binary / Lines / Uri ---
	['Binary.Buffer', 'binary as nullable binary', 'nullable binary', 'Buffers a binary value in memory.'],
	['Binary.Combine', 'binaries as list', 'binary', 'Concatenates a list of binaries.'],
	['Binary.Compress', 'binary as nullable binary, compressionType as number', 'nullable binary', 'Compresses a binary using GZip or Deflate.'],
	['Binary.Decompress', 'binary as nullable binary, compressionType as number', 'nullable binary', 'Decompresses a binary using GZip or Deflate.'],
	['Binary.From', 'value as any, optional encoding as nullable number', 'nullable binary', 'Converts a value to binary.'],
	['Binary.FromList', 'list as list', 'binary', 'Creates a binary from a list of byte numbers.'],
	['Binary.FromText', 'text as nullable text, optional encoding as nullable number', 'nullable binary', 'Decodes base64 or hex text into binary.'],
	['Binary.Length', 'binary as nullable binary', 'nullable number', 'Returns the byte length of binary.'],
	['Binary.ToList', 'binary as binary', 'list', 'Converts binary to a list of byte numbers.'],
	['Binary.ToText', 'binary as nullable binary, optional encoding as nullable number', 'nullable text', 'Encodes binary to base64 or hex text.'],
	['Lines.FromBinary', 'binary as binary, optional quoteStyle as nullable number, optional includeLineSeparators as nullable logical, optional encoding as nullable number', 'list', 'Splits a binary into a list of text lines.'],
	['Lines.FromText', 'text as text, optional quoteStyle as nullable number, optional includeLineSeparators as nullable logical', 'list', 'Splits text into a list of lines.'],
	['Lines.ToBinary', 'lines as list, optional lineSeparator as nullable text, optional encoding as nullable number, optional includeByteOrderMark as nullable logical', 'binary', 'Joins lines into a binary.'],
	['Lines.ToText', 'lines as list, optional lineSeparator as nullable text', 'text', 'Joins lines into a single text value.'],
	['Uri.BuildQueryString', 'query as record', 'text', 'Builds a URL query string from a record.'],
	['Uri.Combine', 'baseUri as text, relativeUri as text', 'text', 'Combines a base URI and a relative URI.'],
	['Uri.EscapeDataString', 'data as text', 'text', 'Percent-encodes a URI component.'],
	['Uri.Parts', 'absoluteUri as text', 'record', 'Parses an absolute URI into a record of Scheme, Host, Port, Path, Query, Fragment.'],

	// --- Logical / Value / Type / Expression / Diagnostics / Error ---
	['Logical.From', 'value as any', 'nullable logical', 'Converts a value to a logical (true/false).'],
	['Logical.FromText', 'text as nullable text', 'nullable logical', 'Parses "true" or "false" from text.'],
	['Logical.ToText', 'logicalValue as nullable logical', 'nullable text', 'Converts a logical value to text.'],
	['Value.Add', 'value1 as any, value2 as any, optional precision as nullable number', 'any', 'Returns the sum of two values.'],
	['Value.As', 'value as any, type as type', 'any', 'Returns value if compatible with type, else raises an error.'],
	['Value.Compare', 'value1 as any, value2 as any, optional precision as nullable number', 'number', 'Compares two values (-1, 0, or 1).'],
	['Value.Equals', 'value1 as any, value2 as any, optional precision as nullable number', 'logical', 'Tests equality of two values.'],
	['Value.FromText', 'text as any, optional culture as nullable text', 'any', 'Decodes a value from its text representation.'],
	['Value.Is', 'value as any, type as type', 'logical', 'Indicates whether value is compatible with type.'],
	['Value.Metadata', 'value as any', 'record', 'Returns the metadata record attached to value.'],
	['Value.NativeQuery', 'target as any, query as text, optional parameters as any, optional options as nullable record', 'any', 'Evaluates a native query against a data source target.'],
	['Value.ReplaceMetadata', 'value as any, metaValue as any', 'any', 'Replaces the metadata record of value.'],
	['Value.ReplaceType', 'value as any, type as type', 'any', 'Replaces the ascribed type of value.'],
	['Value.Type', 'value as any', 'type', 'Returns the type of value.'],
	['Type.AddTableKey', 'tableType as type, columns as list, isPrimary as logical', 'type', 'Adds a key to a table type.'],
	['Type.ForRecord', 'fields as record, open as logical', 'type', 'Creates a record type from a descriptor record.'],
	['Type.FunctionParameters', 'type as type', 'record', 'Returns parameter metadata for a function type.'],
	['Type.FunctionRequiredParameters', 'type as type', 'number', 'Returns the minimum required parameter count for a function type.'],
	['Type.FunctionReturn', 'type as type', 'type', 'Returns the return type of a function type.'],
	['Type.Is', 'type1 as type, type2 as type', 'logical', 'Tests whether type1 is compatible with type2.'],
	['Type.IsNullable', 'type as type', 'logical', 'Indicates whether a type permits null.'],
	['Type.ListItem', 'type as type', 'type', 'Returns the item type of a list type.'],
	['Type.NonNullable', 'type as type', 'type', 'Returns the non-nullable version of a type.'],
	['Type.RecordFields', 'type as type', 'record', 'Returns the field descriptors of a record type.'],
	['Type.TableColumn', 'tableType as type, column as text', 'type', 'Returns the type of a column in a table type.'],
	['Type.TableRow', 'table as type', 'type', 'Returns the row record type of a table type.'],
	['Type.TableSchema', 'tableType as type', 'table', 'Returns the schema table of a table type.'],
	['Expression.Evaluate', 'document as text, optional environment as nullable record', 'any', 'Evaluates an M expression string in an optional environment.'],
	['Expression.Identifier', 'name as text', 'text', 'Formats name as an M identifier literal.'],
	['Expression.Constant', 'value as any', 'text', 'Formats a constant value as M source text.'],
	['Diagnostics.Trace', 'traceLevel as number, message as any, value as any, optional delayed as nullable logical', 'any', 'Writes a trace entry and returns value.'],
	['Error.Record', 'reason as text, optional message as nullable text, optional detail as any', 'record', 'Constructs a structured error record.'],

	// --- Helpers: Replacer, Splitter, Combiner, Comparer ---
	['Replacer.ReplaceText', 'text as nullable text, old as text, new as text', 'nullable text', 'Replaces substring occurrences inside text (for Table.ReplaceValue).'],
	['Replacer.ReplaceValue', 'value as any, old as any, new as any', 'any', 'Replaces exact matching values (for Table.ReplaceValue).'],
	['Splitter.SplitByNothing', '', 'function', 'Returns a splitter that performs no splitting.'],
	['Splitter.SplitTextByAnyDelimiter', 'delimiters as list, optional quoteStyle as nullable number, optional startAtEnd as nullable logical', 'function', 'Returns a splitter that splits text by any delimiter in delimiters.'],
	['Splitter.SplitTextByCharacterTransition', 'before as any, after as any', 'function', 'Returns a splitter that splits on character class transitions.'],
	['Splitter.SplitTextByDelimiter', 'delimiter as text, optional quoteStyle as nullable number', 'function', 'Returns a splitter that splits text on delimiter.'],
	['Splitter.SplitTextByEachDelimiter', 'delimiters as list, optional quoteStyle as nullable number, optional fromEnd as nullable logical', 'function', 'Returns a splitter that splits sequentially by each delimiter.'],
	['Splitter.SplitTextByLengths', 'lengths as list, optional startAtEnd as nullable logical', 'function', 'Returns a splitter that splits text by fixed character lengths.'],
	['Splitter.SplitTextByPositions', 'positions as list, optional startAtEnd as nullable logical', 'function', 'Returns a splitter that splits text at 0-based positions.'],
	['Splitter.SplitTextByRanges', 'ranges as list, optional startAtEnd as nullable logical', 'function', 'Returns a splitter that extracts `{offset, length}` ranges.'],
	['Splitter.SplitTextByRepeatedLengths', 'length as number, optional startAtEnd as nullable logical', 'function', 'Returns a splitter that splits text into equal-length chunks.'],
	['Combiner.CombineTextByDelimiter', 'delimiter as text, optional quoteStyle as nullable number', 'function', 'Returns a combiner that joins text values with delimiter.'],
	['Combiner.CombineTextByEachDelimiter', 'delimiters as list, optional quoteStyle as nullable number', 'function', 'Returns a combiner that joins text values using sequential delimiters.'],
	['Combiner.CombineTextByLengths', 'lengths as list, optional template as nullable text', 'function', 'Returns a combiner that joins text values into fixed lengths.'],
	['Combiner.CombineTextByPositions', 'positions as list, optional template as nullable text', 'function', 'Returns a combiner that places text values at specific positions.'],
	['Combiner.CombineTextByRanges', 'ranges as list, optional template as nullable text', 'function', 'Returns a combiner that places text values at specific ranges.'],
	['Comparer.Equals', 'comparer as function, x as any, y as any', 'logical', 'Tests equality of x and y using comparer.'],
	['Comparer.FromCulture', 'culture as text, optional ignoreCase as nullable logical', 'function', 'Returns a culture-aware text comparer function.'],
	['Comparer.Ordinal', 'x as any, y as any', 'number', 'Case-sensitive ordinal comparer.'],
	['Comparer.OrdinalIgnoreCase', 'x as any, y as any', 'number', 'Case-insensitive ordinal comparer.'],
];

const CONSTANTS: CompactConstSpec[] = [
	['Order.Ascending', 'number', 'Sort order ascending (0).'],
	['Order.Descending', 'number', 'Sort order descending (1).'],
	['JoinKind.Inner', 'number', 'Inner join (0).'],
	['JoinKind.LeftOuter', 'number', 'Left outer join (1).'],
	['JoinKind.RightOuter', 'number', 'Right outer join (2).'],
	['JoinKind.FullOuter', 'number', 'Full outer join (3).'],
	['JoinKind.LeftAnti', 'number', 'Left anti join (4).'],
	['JoinKind.RightAnti', 'number', 'Right anti join (5).'],
	['JoinAlgorithm.Dynamic', 'number', 'Dynamic join algorithm.'],
	['JoinAlgorithm.PairwiseHash', 'number', 'Pairwise hash join algorithm.'],
	['JoinAlgorithm.SortMerge', 'number', 'Sort-merge join algorithm.'],
	['JoinAlgorithm.LeftHash', 'number', 'Left hash join algorithm.'],
	['JoinAlgorithm.RightHash', 'number', 'Right hash join algorithm.'],
	['JoinAlgorithm.LeftIndex', 'number', 'Left index join algorithm.'],
	['JoinAlgorithm.RightIndex', 'number', 'Right index join algorithm.'],
	['GroupKind.Global', 'number', 'Group all matching rows globally (0).'],
	['GroupKind.Local', 'number', 'Group consecutive matching rows locally (1).'],
	['MissingField.Error', 'number', 'Raise an error if a referenced field/column is missing (0).'],
	['MissingField.Ignore', 'number', 'Ignore missing fields/columns (1).'],
	['MissingField.UseNull', 'number', 'Supply null for missing fields/columns (2).'],
	['Occurrence.First', 'number', 'Match first occurrence (0).'],
	['Occurrence.Last', 'number', 'Match last occurrence (1).'],
	['Occurrence.All', 'number', 'Match all occurrences (2).'],
	['QuoteStyle.None', 'number', 'No quote handling (0).'],
	['QuoteStyle.Csv', 'number', 'CSV-style double-quote escaping (1).'],
	['RelativePosition.FromStart', 'number', 'Count from the start (0).'],
	['RelativePosition.FromEnd', 'number', 'Count from the end (1).'],
	['RoundingMode.Up', 'number', 'Round up (0).'],
	['RoundingMode.Down', 'number', 'Round down (1).'],
	['RoundingMode.AwayFromZero', 'number', 'Round away from zero (2).'],
	['RoundingMode.TowardZero', 'number', 'Round toward zero (3).'],
	['RoundingMode.ToEven', 'number', 'Banker rounding to nearest even (4).'],
	['Compression.GZip', 'number', 'GZip compression (0).'],
	['Compression.Deflate', 'number', 'Deflate compression (1).'],
	['BinaryEncoding.Base64', 'number', 'Base64 binary encoding (0).'],
	['BinaryEncoding.Hex', 'number', 'Hexadecimal binary encoding (1).'],
	['TextEncoding.Utf8', 'number', 'UTF-8 encoding (65001).'],
	['TextEncoding.Utf16', 'number', 'UTF-16 encoding (1200).'],
	['TextEncoding.Windows', 'number', 'Windows-1252 encoding (1252).'],
	['TextEncoding.Ascii', 'number', 'ASCII encoding (20127).'],
	['Day.Sunday', 'number', 'Sunday (0).'],
	['Day.Monday', 'number', 'Monday (1).'],
	['Day.Tuesday', 'number', 'Tuesday (2).'],
	['Day.Wednesday', 'number', 'Wednesday (3).'],
	['Day.Thursday', 'number', 'Thursday (4).'],
	['Day.Friday', 'number', 'Friday (5).'],
	['Day.Saturday', 'number', 'Saturday (6).'],
	['Precision.Double', 'number', 'IEEE 754 double precision (0).'],
	['Precision.Decimal', 'number', 'Fixed decimal precision (1).'],
	['ExtraValues.List', 'number', 'Put extra values into a list.'],
	['ExtraValues.Ignore', 'number', 'Ignore extra values.'],
	['ExtraValues.Error', 'number', 'Raise an error on extra values.'],
	['TraceLevel.Critical', 'number', 'Critical trace level (0).'],
	['TraceLevel.Error', 'number', 'Error trace level (1).'],
	['TraceLevel.Warning', 'number', 'Warning trace level (2).'],
	['TraceLevel.Information', 'number', 'Information trace level (3).'],
	['TraceLevel.Verbose', 'number', 'Verbose trace level (4).'],
	['#shared', 'record', 'Record of all built-in Power Query M standard library definitions and shared queries.'],
	['#sections', 'record', 'Record of all sections in the current mashup document.'],
	['#infinity', 'number', 'Positive floating-point infinity.'],
	['#nan', 'number', 'IEEE 754 Not-a-Number value.'],
];

const TYPES: CompactConstSpec[] = [
	['Int8.Type', 'type', '8-bit signed integer type.'],
	['Int16.Type', 'type', '16-bit signed integer type.'],
	['Int32.Type', 'type', '32-bit signed integer type.'],
	['Int64.Type', 'type', '64-bit signed whole number type.'],
	['Byte.Type', 'type', '8-bit unsigned integer type.'],
	['Single.Type', 'type', '32-bit floating-point number type.'],
	['Double.Type', 'type', '64-bit floating-point number type.'],
	['Decimal.Type', 'type', 'Fixed-point decimal number type.'],
	['Currency.Type', 'type', 'Currency fixed-decimal number type.'],
	['Percentage.Type', 'type', 'Percentage number type.'],
	['Number.Type', 'type', 'General number type.'],
	['Text.Type', 'type', 'Unicode text string type.'],
	['Logical.Type', 'type', 'Boolean true/false type.'],
	['Date.Type', 'type', 'Calendar date type.'],
	['Time.Type', 'type', 'Time-of-day type.'],
	['DateTime.Type', 'type', 'Date and time type.'],
	['DateTimeZone.Type', 'type', 'Date, time, and UTC offset type.'],
	['Duration.Type', 'type', 'Elapsed duration type.'],
	['Binary.Type', 'type', 'Raw binary data type.'],
	['Any.Type', 'type', 'Base type compatible with all values.'],
	['Table.Type', 'type', 'Table value type.'],
	['List.Type', 'type', 'List value type.'],
	['Record.Type', 'type', 'Record value type.'],
	['Function.Type', 'type', 'Function value type.'],
	['Type.Type', 'type', 'Type of type values.'],
	['Null.Type', 'type', 'Null value type.'],
];

function rawParamType(param: RawMParam): string {
	const baseType = param[1];
	const nullable = (param[2] & 2) !== 0;
	if (!nullable || baseType === 'any' || baseType.startsWith('nullable ')) {
		return baseType;
	}
	return `nullable ${baseType}`;
}

function entryFromRawFunction(raw: RawMFunction): MLibraryEntry {
	const [name, category, returnType, minArgs, rawParams] = raw;
	const dot = name.indexOf('.');
	const namespace = dot >= 0 ? name.slice(0, dot) : '';
	const member = dot >= 0 ? name.slice(dot + 1) : name;
	const parameters: MParameterInfo[] = rawParams.map((param) => ({
		name: param[0],
		type: rawParamType(param),
		optional: (param[2] & 1) !== 0,
	}));
	const paramSpec = parameters
		.map((p) => `${p.optional ? 'optional ' : ''}${p.name} as ${p.type}`)
		.join(', ');
	return {
		name,
		namespace,
		member,
		kind: name.startsWith('#') ? 'intrinsic' : 'function',
		signature: `${name}(${paramSpec}) as ${returnType}`,
		parameters,
		minArgs,
		maxArgs: parameters.length,
		returnType,
		get documentation(): string {
			return category
				? t('pq.doc.categoryFunction', { category })
				: t('pq.doc.stdlibFunction');
		},
	};
}

function entryFromRawConstant(raw: RawMConstant): MLibraryEntry {
	const [name, rawKind, value, typeName] = raw;
	const dot = name.indexOf('.');
	const namespace = dot >= 0 ? name.slice(0, dot) : '';
	const member = dot >= 0 ? name.slice(dot + 1) : name;
	const kind: MLibraryEntry['kind'] = rawKind === 'type' ? 'type' : 'constant';
	const displayType = typeName || (kind === 'type' ? 'type' : 'any');
	return {
		name,
		namespace,
		member,
		kind,
		signature: `${name} as ${displayType}`,
		parameters: [],
		minArgs: 0,
		maxArgs: 0,
		returnType: displayType,
		get documentation(): string {
			return kind === 'type'
				? t('pq.doc.type', { name })
				: value
					? t('pq.doc.constantWithValue', { type: displayType, value })
					: t('pq.doc.constant', { type: displayType });
		},
	};
}

export const M_STDLIB_ENTRIES: readonly MLibraryEntry[] = (() => {
	const curated: MLibraryEntry[] = [
		...FUNCTIONS.map(fn),
		...CONSTANTS.map((c) => cnst(c, 'constant')),
		...TYPES.map((t) => cnst(t, 'type')),
	];
	const seen = new Set(curated.map((e) => e.name));
	for (const raw of RAW_M_FUNCTIONS) {
		if (!seen.has(raw[0])) {
			curated.push(entryFromRawFunction(raw));
			seen.add(raw[0]);
		}
	}
	for (const raw of RAW_M_CONSTANTS) {
		if (!seen.has(raw[0])) {
			curated.push(entryFromRawConstant(raw));
			seen.add(raw[0]);
		}
	}
	return curated;
})();

export const M_STDLIB_BY_NAME: ReadonlyMap<string, MLibraryEntry> = new Map(
	M_STDLIB_ENTRIES.map((e) => [e.name, e]),
);

export const M_STDLIB_BY_NAMESPACE: ReadonlyMap<string, readonly MLibraryEntry[]> = (() => {
	const map = new Map<string, MLibraryEntry[]>();
	for (const entry of M_STDLIB_ENTRIES) {
		if (!entry.namespace) { continue; }
		const list = map.get(entry.namespace) ?? [];
		list.push(entry);
		map.set(entry.namespace, list);
	}
	return map;
})();

export const M_STDLIB_NAMESPACES: readonly string[] = [...M_STDLIB_BY_NAMESPACE.keys()].sort();

export const M_KEYWORDS_LIST: readonly string[] = [
	'and', 'as', 'each', 'else', 'error', 'false', 'if', 'in', 'is', 'let',
	'meta', 'not', 'null', 'nullable', 'optional', 'or', 'otherwise',
	'section', 'shared', 'then', 'true', 'try', 'type',
];

export const M_PRIMITIVE_TYPES: readonly string[] = [
	'any', 'anynonnull', 'binary', 'date', 'datetime', 'datetimezone',
	'duration', 'function', 'list', 'logical', 'none', 'number',
	'record', 'table', 'text', 'time',
];
