/*
 * Purpose: Provide the single general-purpose data access layer for Excel tables.
 * Responsibilities:
 * - Read table schemas and records through Table_HeaderRegistry.
 * - Map technical ColumnName values to actual ExcelHeader values.
 * - Create and update records using controlled field-write policies.
 * - Verify persisted values by reading the workbook again.
 * Relationships:
 * - Uses DataAccessPolicy for table and field write authorization checks.
 * - Uses WorkbookSchemaService as the workbook-wide schema validator when explicitly requested.
 * - Business services call this service and must not write directly to worksheet ranges.
 * - ChangeLog coordination is handled by DataOperationCoordinator, not by this service.
 */
"use strict";

const WorkbookDataAccessService = (function () {

    const REGISTRY_TABLE = "Table_HeaderRegistry";

    const REQUIRED_REGISTRY_COLUMNS = [
        "TableName",
        "ColumnName",
        "ExcelHeader",
        "DisplayName",
        "DataType",
        "ValueSource",
        "IsSystemField",
        "IsDirectlyEditable",
        "DisplayOrder"
    ];

    /**
     * Creates a standardized data-access error.
     * @param {string} code - Stable error code.
     * @param {string} message - User-readable error message.
     * @returns {Error} Data-access error.
     */
    function createError(code, message) {
        const error = new Error(message);
        error.code = code;
        return error;
    }

    /**
     * Finds a required column in a header row.
     * @param {Array<*>} headers - Header values.
     * @param {string} columnName - Required header name.
     * @returns {number} Zero-based column index.
     * @throws {Error} When the required header is missing.
     */
    function getColumnIndex(headers, columnName) {
        const index = headers.indexOf(columnName);
        if (index < 0) {
            throw createError(
                "REGISTRY_COLUMN_MISSING",
                "ستون " + columnName + " در Table_HeaderRegistry پیدا نشد."
            );
        }
        return index;
    }

    /**
     * Determines whether a worksheet table row contains no values.
     * @param {Array<*>} row - Worksheet row values.
     * @returns {boolean} True when every cell is empty.
     */
    function isBlankRow(row) {
        return row.every(function (value) {
            return value === null || value === undefined || value === "";
        });
    }

    /**
     * Converts a registry cell to a Boolean value.
     * @param {*} value - Registry value.
     * @returns {boolean} Normalized Boolean value.
     */
    function toBoolean(value) {
        return value === true || value === 1 || String(value).trim().toLowerCase() === "true";
    }

    /**
     * Loads a table, its registered schema, headers, and body values.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @param {string} tableName - Target Excel table name.
     * @returns {Promise<Object>} Internal table snapshot and technical mapping.
     * @throws {Error} When the registry, table, or registered headers are invalid.
     */
    async function loadTableSnapshot(context, tableName) {
        if (!tableName || typeof tableName !== "string") {
            throw createError("INVALID_TABLE_NAME", "نام جدول برای دسترسی به داده معتبر نیست.");
        }

        const workbook = context.workbook;
        const registryTable = workbook.tables.getItemOrNullObject(REGISTRY_TABLE);
        registryTable.load("name");
        await context.sync();

        if (registryTable.isNullObject) {
            throw createError("REGISTRY_TABLE_NOT_FOUND", "جدول مرجع Table_HeaderRegistry در Workbook پیدا نشد.");
        }

        const registryHeaderRange = registryTable.getHeaderRowRange();
        const registryBodyRange = registryTable.getDataBodyRange();
        registryHeaderRange.load("values");
        registryBodyRange.load("values");
        await context.sync();

        const registryHeaders = registryHeaderRange.values[0] || [];
        const registryIndex = {};
        REQUIRED_REGISTRY_COLUMNS.forEach(function (columnName) {
            registryIndex[columnName] = getColumnIndex(registryHeaders, columnName);
        });

        const definitions = (registryBodyRange.values || [])
            .filter(function (row) {
                return row[registryIndex.TableName] === tableName;
            })
            .map(function (row) {
                return {
                    columnName: String(row[registryIndex.ColumnName]),
                    excelHeader: String(row[registryIndex.ExcelHeader]),
                    displayName: String(row[registryIndex.DisplayName] || ""),
                    dataType: String(row[registryIndex.DataType] || ""),
                    valueSource: String(row[registryIndex.ValueSource] || ""),
                    isSystemField: toBoolean(row[registryIndex.IsSystemField]),
                    isDirectlyEditable: toBoolean(row[registryIndex.IsDirectlyEditable]),
                    displayOrder: Number(row[registryIndex.DisplayOrder])
                };
            })
            .sort(function (left, right) {
                return left.displayOrder - right.displayOrder;
            });

        if (definitions.length === 0) {
            throw createError("TABLE_SCHEMA_NOT_FOUND", "تعریف جدول " + tableName + " در HeaderRegistry پیدا نشد.");
        }

        const table = workbook.tables.getItemOrNullObject(tableName);
        table.load("name");
        await context.sync();
        if (table.isNullObject) {
            throw createError("WORKBOOK_TABLE_NOT_FOUND", "جدول " + tableName + " در Workbook پیدا نشد.");
        }

        const headerRange = table.getHeaderRowRange();
        const bodyRange = table.getDataBodyRange();
        headerRange.load("values");
        bodyRange.load("values");
        await context.sync();

        const actualHeaders = headerRange.values[0] || [];
        const columnIndexes = {};
        definitions.forEach(function (definition) {
            const index = actualHeaders.indexOf(definition.excelHeader);
            if (index < 0) {
                throw createError(
                    "WORKBOOK_HEADER_MISSING",
                    "سرستون «" + definition.excelHeader + "» در جدول " + tableName + " پیدا نشد."
                );
            }
            columnIndexes[definition.columnName] = index;
        });

        const sourceRows = bodyRange.values || [];
        const records = [];
        sourceRows.forEach(function (row, sourceRowIndex) {
            if (isBlankRow(row)) return;
            const record = {};
            definitions.forEach(function (definition) {
                record[definition.columnName] = row[columnIndexes[definition.columnName]];
            });
            records.push(record);
        });

        return {
            tableName: tableName,
            table: table,
            definitions: definitions,
            actualHeaders: actualHeaders,
            columnIndexes: columnIndexes,
            sourceRows: sourceRows,
            records: records
        };
    }

    /**
     * Compares two values using Excel's primitive value representation.
     * @param {*} left - Existing value.
     * @param {*} right - Expected value.
     * @returns {boolean} True when values are equivalent.
     */
    function valuesEqual(left, right) {
        if (left === right) return true;
        if ((left === null || left === undefined || left === "") &&
            (right === null || right === undefined || right === "")) return true;
        return false;
    }

    /**
     * Normalizes a record key argument.
     * @param {Object} key - Key descriptor containing fieldName and value.
     * @returns {Object} Validated key descriptor.
     * @throws {Error} When the key descriptor is invalid.
     */
    function normalizeKey(key) {
        if (!key || typeof key.fieldName !== "string" || !key.fieldName ||
            key.value === null || key.value === undefined || key.value === "") {
            throw createError("INVALID_RECORD_KEY", "کلید فنی رکورد معتبر نیست.");
        }
        return { fieldName: key.fieldName, value: key.value };
    }

    /**
     * Finds matching source rows by a technical key.
     * @param {Object} snapshot - Loaded table snapshot.
     * @param {Object} key - Technical key descriptor.
     * @returns {Array<number>} Matching zero-based body row indexes.
     */
    function findRowIndexes(snapshot, key) {
        const definition = snapshot.definitions.find(function (item) {
            return item.columnName === key.fieldName;
        });
        if (!definition) {
            throw createError("FIELD_NOT_REGISTERED", "فیلد کلید در HeaderRegistry تعریف نشده است: " + key.fieldName);
        }
        const columnIndex = snapshot.columnIndexes[key.fieldName];
        const matches = [];
        snapshot.sourceRows.forEach(function (row, index) {
            if (valuesEqual(row[columnIndex], key.value)) matches.push(index);
        });
        return matches;
    }

    /**
     * Returns the public table data contract without exposing Office.js objects.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @param {string} tableName - Target Excel table name.
     * @param {Object} options - Reserved read options.
     * @returns {Promise<Object>} Table schema and records.
     */
    async function readTable(context, tableName, options) {
        const snapshot = await loadTableSnapshot(context, tableName);
        return {
            tableName: snapshot.tableName,
            rowCount: snapshot.records.length,
            columns: snapshot.definitions,
            records: snapshot.records
        };
    }

    /**
     * Creates one record using technical field names and registered write policy.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @param {string} tableName - Target Excel table name.
     * @param {Object} record - ColumnName-to-value map.
     * @param {Object} options - Write policy and optional key descriptor.
     * @returns {Promise<Object>} Applied write result and field changes.
     */
    async function createRecord(context, tableName, record, options) {
        const settings = options || {};
        const snapshot = await loadTableSnapshot(context, tableName);
        const writableDefinitions = DataAccessPolicy.validateWrite(
            tableName,
            snapshot.definitions,
            record,
            settings
        );

        if (!settings.key) {
            throw createError("INVALID_RECORD_KEY", "برای ایجاد رکورد، کلید فنی یکتا باید مشخص شود.");
        }
        const key = normalizeKey(settings.key);
        if (record[key.fieldName] === undefined || record[key.fieldName] === null || record[key.fieldName] === "") {
            throw createError("RECORD_KEY_VALUE_MISSING", "مقدار فیلد کلید در رکورد جدید ارسال نشده است.");
        }
        if (findRowIndexes(snapshot, key).length > 0) {
            throw createError("DUPLICATE_RECORD_KEY", "رکوردی با همین کلید قبلاً در جدول ثبت شده است.");
        }

        const tableRange = snapshot.table.getRange();
        const expandedTableRange = tableRange.getResizedRange(1, 0);
        const newRowRange = tableRange.getLastRow().getOffsetRange(1, 0);
        snapshot.table.resize(expandedTableRange);

        writableDefinitions.forEach(function (definition) {
            const columnIndex = snapshot.columnIndexes[definition.columnName];
            newRowRange.getCell(0, columnIndex).values = [[record[definition.columnName]]];
        });
        await context.sync();

        const changes = writableDefinitions.map(function (definition) {
            return {
                fieldName: definition.columnName,
                oldValue: null,
                newValue: record[definition.columnName]
            };
        });

        return {
            tableName: tableName,
            operation: "Create",
            status: "Applied",
            key: { fieldName: key.fieldName, value: record[key.fieldName] },
            changes: changes
        };
    }

    /**
     * Updates only changed, policy-approved fields on one uniquely identified record.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @param {string} tableName - Target Excel table name.
     * @param {Object} key - Technical record key.
     * @param {Object} changes - ColumnName-to-new-value map.
     * @param {Object} options - Write policy options.
     * @returns {Promise<Object>} Applied write result and old/new field values.
     */
    async function updateRecord(context, tableName, key, changes, options) {
        const normalizedKey = normalizeKey(key);
        const snapshot = await loadTableSnapshot(context, tableName);
        const writableDefinitions = DataAccessPolicy.validateWrite(
            tableName,
            snapshot.definitions,
            changes,
            options || {}
        );
        const matches = findRowIndexes(snapshot, normalizedKey);

        if (matches.length === 0) {
            throw createError("RECORD_NOT_FOUND", "رکورد موردنظر در جدول پیدا نشد.");
        }
        if (matches.length > 1) {
            throw createError("DUPLICATE_RECORD_KEY", "کلید رکورد در جدول یکتا نیست.");
        }

        const rowIndex = matches[0];
        const actualChanges = [];
        writableDefinitions.forEach(function (definition) {
            const columnIndex = snapshot.columnIndexes[definition.columnName];
            const oldValue = snapshot.sourceRows[rowIndex][columnIndex];
            const newValue = changes[definition.columnName];
            if (valuesEqual(oldValue, newValue)) return;
            snapshot.table.getRange().getCell(rowIndex + 1, columnIndex).values = [[newValue]];
            actualChanges.push({
                fieldName: definition.columnName,
                oldValue: oldValue,
                newValue: newValue
            });
        });

        if (actualChanges.length > 0) await context.sync();

        return {
            tableName: tableName,
            operation: "Update",
            status: "Applied",
            key: normalizedKey,
            sourceRowIndex: rowIndex,
            changes: actualChanges
        };
    }

    /**
     * Sets one field through the same policy and update path as all other writes.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @param {string} tableName - Target Excel table name.
     * @param {Object} key - Technical record key.
     * @param {string} fieldName - Technical field name.
     * @param {*} value - New field value.
     * @param {Object} options - Write policy options.
     * @returns {Promise<Object>} Applied write result.
     */
    async function setFieldValue(context, tableName, key, fieldName, value, options) {
        const changes = {};
        changes[fieldName] = value;
        const result = await updateRecord(context, tableName, key, changes, options || {});
        result.operation = "SetFieldValue";
        return result;
    }

    /**
     * Reads a record again and verifies the expected technical field values.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @param {string} tableName - Target Excel table name.
     * @param {Object} key - Technical record key.
     * @param {Object} expectedValues - ColumnName-to-expected-value map.
     * @returns {Promise<Object>} Verification status and mismatched fields.
     */
    async function verifyRecord(context, tableName, key, expectedValues) {
        const normalizedKey = normalizeKey(key);
        const snapshot = await loadTableSnapshot(context, tableName);
        const matches = findRowIndexes(snapshot, normalizedKey);

        if (matches.length === 0) {
            return { status: "Failed", verified: false, code: "RECORD_NOT_FOUND", mismatches: [] };
        }
        if (matches.length > 1) {
            return { status: "Failed", verified: false, code: "DUPLICATE_RECORD_KEY", mismatches: [] };
        }

        const rowIndex = matches[0];
        const mismatches = [];
        Object.keys(expectedValues || {}).forEach(function (fieldName) {
            if (snapshot.columnIndexes[fieldName] === undefined) {
                mismatches.push({ fieldName: fieldName, reason: "FIELD_NOT_REGISTERED" });
                return;
            }
            const actualValue = snapshot.sourceRows[rowIndex][snapshot.columnIndexes[fieldName]];
            const expectedValue = expectedValues[fieldName];
            if (!valuesEqual(actualValue, expectedValue)) {
                mismatches.push({ fieldName: fieldName, expectedValue: expectedValue, actualValue: actualValue });
            }
        });

        return {
            status: mismatches.length === 0 ? "Verified" : "Failed",
            verified: mismatches.length === 0,
            key: normalizedKey,
            mismatches: mismatches
        };
    }

    return {
        readTable: readTable,
        createRecord: createRecord,
        updateRecord: updateRecord,
        setFieldValue: setFieldValue,
        verifyRecord: verifyRecord
    };

})();
