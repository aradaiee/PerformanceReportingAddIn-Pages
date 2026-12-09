/*
 * Purpose: Provide the business data-access operations for strategies and their objective relationships.
 * Responsibilities:
 * - Read and validate strategy records and many-to-many objective relationships.
 * - Route every official Create, Update, Delete, and Restore mutation through DataOperationCoordinator.
 * - Preserve existing links to objectives that have since been logically deleted.
 * - Require verified ChangeLog persistence before reporting a mutation as successful.
 * Relationships:
 * - Uses WorkbookDataAccessService for registered table schemas and coordinated writes.
 * - Uses DataOperationCoordinator to coordinate workbook persistence and ChangeLog.
 * - Uses ChangeLogService as the required history writer.
 * - Is called by Home.js for strategy management operations.
 */
"use strict";

const StrategyDataAccessService = (function () {
    const STRATEGY_TABLE = "Table_strategies";
    const OBJECTIVE_TABLE = "Table_objectives";
    const ENTITY_TYPE = "Strategy";
    const STRATEGY_HEADERS = ["ردیف", "راهبردها", "کد راهبرد", "عنوان کوتاه", "IsDeleted"];

    /**
     * Throws a service error with a stable error code.
     * @param {string} message - User-readable error message.
     * @param {string} code - Stable error code.
     * @returns {never} This function always throws.
     */
    function fail(message, code) {
        const error = new Error(message);
        error.code = code;
        throw error;
    }

    /**
     * Normalizes user-entered text for validation and persistence.
     * @param {*} value - Input value.
     * @returns {string} Trimmed text with repeated whitespace collapsed.
     */
    function normalize(value) {
        return String(value === null || value === undefined ? "" : value).replace(/\s+/g, " ").trim();
    }

    /**
     * Converts an Excel cell value to a Boolean value.
     * @param {*} value - Cell value.
     * @returns {boolean} Normalized Boolean value.
     */
    function toBoolean(value) {
        return value === true || value === 1 || String(value).trim().toLowerCase() === "true";
    }

    /**
     * Finds a required header and raises a stable error when it is absent.
     * @param {Array<string>} headers - Excel table headers.
     * @param {string} name - Required header.
     * @returns {number} Zero-based header index.
     */
    function indexOf(headers, name) {
        const index = headers.indexOf(name);
        if (index < 0) fail("سرستون «" + name + "» در جدول راهبردها پیدا نشد.", "HEADER_MISSING");
        return index;
    }

    /**
     * Loads strategy table data for business validation.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @returns {Promise<Object>} Strategy table, headers, rows, and relationship headers.
     */
    async function getStrategyData(context) {
        const table = context.workbook.tables.getItemOrNullObject(STRATEGY_TABLE);
        table.load("name");
        await context.sync();
        if (table.isNullObject) fail("جدول Table_strategies در Workbook پیدا نشد.", "TABLE_NOT_FOUND");
        const headerRange = table.getHeaderRowRange();
        const bodyRange = table.getDataBodyRange();
        headerRange.load("values");
        bodyRange.load("values");
        await context.sync();
        const headers = headerRange.values[0] || [];
        STRATEGY_HEADERS.forEach(function (header) { indexOf(headers, header); });
        const objectiveColumns = headers.filter(function (header) {
            return /^O\d{3}$/i.test(String(header).trim());
        });
        if (!objectiveColumns.length) {
            fail("ستون‌های ارتباط راهبرد با اهداف (O001 و ...) در جدول راهبردها پیدا نشد.", "OBJECTIVE_RELATION_COLUMNS_MISSING");
        }
        return { table: table, headers: headers, rows: bodyRange.values || [], objectiveColumns: objectiveColumns };
    }

    /**
     * Loads objective records for relationship validation.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @returns {Promise<Array<Object>>} Objective identity, labels, and lifecycle state.
     */
    async function getObjectiveData(context) {
        const table = context.workbook.tables.getItemOrNullObject(OBJECTIVE_TABLE);
        table.load("name");
        await context.sync();
        if (table.isNullObject) fail("جدول Table_objectives در Workbook پیدا نشد.", "OBJECTIVE_TABLE_NOT_FOUND");
        const headerRange = table.getHeaderRowRange();
        const bodyRange = table.getDataBodyRange();
        headerRange.load("values");
        bodyRange.load("values");
        await context.sync();
        const headers = headerRange.values[0] || [];
        const codeIndex = headers.indexOf("کدهدف");
        const titleIndex = headers.indexOf("هدف");
        const shortIndex = headers.indexOf("عنوان کوتاه");
        const deletedIndex = headers.indexOf("IsDeleted");
        if ([codeIndex, titleIndex, shortIndex, deletedIndex].some(function (index) { return index < 0; })) {
            fail("ساختار جدول اهداف برای انتخاب اهداف مرتبط کامل نیست.", "OBJECTIVE_HEADER_MISSING");
        }
        return (bodyRange.values || []).map(function (row) {
            return {
                objectiveCode: String(row[codeIndex] || "").trim(),
                objectiveTitle: String(row[titleIndex] || ""),
                objectiveShortTitle: String(row[shortIndex] || ""),
                isDeleted: toBoolean(row[deletedIndex])
            };
        }).filter(function (item) { return item.objectiveCode; });
    }

    /**
     * Validates strategy titles and their uniqueness across active and deleted records.
     * @param {string} title - Full strategy title.
     * @param {string} shortTitle - Short strategy title.
     * @param {Array<Array<*>>} rows - Existing strategy body values.
     * @param {Array<string>} headers - Existing strategy headers.
     * @param {string|null} currentCode - Current strategy code during update.
     * @returns {Object} Normalized title values.
     */
    function validateTitles(title, shortTitle, rows, headers, currentCode) {
        const normalizedTitle = normalize(title);
        const normalizedShort = normalize(shortTitle);
        if (!normalizedTitle) fail("عنوان راهبرد الزامی است.", "TITLE_REQUIRED");
        if (!normalizedShort) fail("عنوان کوتاه راهبرد الزامی است.", "SHORT_TITLE_REQUIRED");
        const titleIndex = indexOf(headers, "راهبردها");
        const shortIndex = indexOf(headers, "عنوان کوتاه");
        const codeIndex = indexOf(headers, "کد راهبرد");
        rows.forEach(function (row) {
            const code = String(row[codeIndex] || "").trim();
            if (currentCode && code === currentCode) return;
            if (normalize(row[titleIndex]) === normalizedTitle) {
                fail("عنوان راهبرد واردشده قبلاً ثبت شده است؛ حتی اگر راهبرد قبلی حذف شده باشد.", "TITLE_DUPLICATE");
            }
            if (normalize(row[shortIndex]) === normalizedShort) {
                fail("عنوان کوتاه واردشده قبلاً ثبت شده است؛ حتی اگر راهبرد قبلی حذف شده باشد.", "SHORT_TITLE_DUPLICATE");
            }
        });
        return { title: normalizedTitle, shortTitle: normalizedShort };
    }

    /**
     * Builds strategy records from the current worksheet representation.
     * @param {Object} data - Strategy table snapshot.
     * @returns {Array<Object>} Strategy records for the management interface.
     */
    function readRecords(data) {
        const codeIndex = indexOf(data.headers, "کد راهبرد");
        const titleIndex = indexOf(data.headers, "راهبردها");
        const shortIndex = indexOf(data.headers, "عنوان کوتاه");
        const deletedIndex = indexOf(data.headers, "IsDeleted");
        const rowIndex = indexOf(data.headers, "ردیف");
        return data.rows.map(function (row, index) {
            const relatedObjectives = data.objectiveColumns.filter(function (objectiveCode) {
                return toBoolean(row[indexOf(data.headers, objectiveCode)]);
            });
            return {
                rowNumber: row[rowIndex] === null || row[rowIndex] === undefined ? index + 1 : row[rowIndex],
                strategyCode: String(row[codeIndex] || "").trim(),
                strategyTitle: String(row[titleIndex] || ""),
                strategyShortTitle: String(row[shortIndex] || ""),
                relatedObjectiveCodes: relatedObjectives,
                isDeleted: toBoolean(row[deletedIndex]),
                sourceRowIndex: index
            };
        }).filter(function (record) {
            return record.strategyCode || record.strategyTitle || record.strategyShortTitle;
        });
    }

    /**
     * Builds the next strategy code without reusing codes from deleted records.
     * @param {Array<Array<*>>} rows - Existing strategy body values.
     * @param {Array<string>} headers - Existing strategy headers.
     * @returns {string} Next sequential strategy code.
     */
    function nextCode(rows, headers) {
        const codeIndex = indexOf(headers, "کد راهبرد");
        let max = 0;
        rows.forEach(function (row) {
            const match = /^S(\d+)$/i.exec(String(row[codeIndex] || "").trim());
            if (match) max = Math.max(max, Number(match[1]));
        });
        return "S" + String(max + 1).padStart(3, "0");
    }

    /**
     * Validates selected objective codes against active objectives and available relation columns.
     * @param {Array<string>} selectedCodes - Codes selected in the form.
     * @param {Array<Object>} objectiveRecords - Existing objective records.
     * @param {Array<string>} objectiveColumns - Relationship headers available in the strategy table.
     * @returns {Array<string>} Unique validated objective codes.
     */
    function validateSelectedObjectives(selectedCodes, objectiveRecords, objectiveColumns) {
        const selected = Array.isArray(selectedCodes)
            ? selectedCodes.map(function (code) { return String(code).trim(); }) : [];
        const activeCodes = objectiveRecords.filter(function (item) { return !item.isDeleted; })
            .map(function (item) { return item.objectiveCode; });
        const allowed = new Set(objectiveColumns);
        selected.forEach(function (code) {
            if (!allowed.has(code)) fail("ستون ارتباط برای هدف «" + code + "» در جدول راهبردها وجود ندارد.", "OBJECTIVE_RELATION_COLUMN_MISSING");
            if (activeCodes.indexOf(code) < 0) fail("فقط اهداف فعال را می‌توان به‌عنوان ارتباط جدید انتخاب کرد.", "OBJECTIVE_NOT_ACTIVE");
        });
        if (!selected.length) fail("برای ثبت راهبرد، انتخاب حداقل یک هدف استراتژیک فعال الزامی است.", "OBJECTIVE_REQUIRED");
        return Array.from(new Set(selected));
    }

    /**
     * Loads registered strategy relationship fields and maps them to their Excel objective codes.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @returns {Promise<Array<Object>>} Relationship field metadata.
     */
    async function getRelationshipDefinitions(context) {
        const schema = await WorkbookDataAccessService.readTable(context, STRATEGY_TABLE);
        const definitions = schema.columns.filter(function (column) {
            return /^O\d{3}$/i.test(String(column.excelHeader || "").trim());
        });
        if (!definitions.length) {
            fail("تعریف ستون‌های ارتباط راهبرد با اهداف در HeaderRegistry پیدا نشد.", "OBJECTIVE_RELATION_COLUMNS_MISSING");
        }
        return definitions;
    }

    /**
     * Collects environment details that are available in the current client.
     * @returns {Object} Non-sensitive client environment metadata.
     */
    function getEnvironment() {
        return {
            platform: typeof Office !== "undefined" && Office.context ? String(Office.context.platform || "") : "",
            browserInfo: typeof navigator !== "undefined" ? String(navigator.userAgent || "") : "",
            officeVersion: ""
        };
    }

    /**
     * Executes an official strategy mutation and requires verified ChangeLog persistence.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @param {Object} request - Coordinator request.
     * @param {string} strategyCode - Strategy identity for the returned result.
     * @param {Object} resultFields - Additional operation result fields.
     * @returns {Promise<Object>} Business result after data and history verification.
     * @throws {Error} When data persistence or ChangeLog persistence is not confirmed.
     */
    async function executeOfficial(context, request, strategyCode, resultFields) {
        const result = await DataOperationCoordinator.execute(context, request, {
            changeLogService: ChangeLogService
        });
        if (!result || result.success !== true) {
            const detail = result && result.errors && result.errors.length
                ? result.errors.map(function (item) { return item.message; }).join("؛ ")
                : "نتیجه عملیات از سوی هماهنگ‌کننده تأیید نشد.";
            const message = result && result.status === "DataApplied_LogPending"
                ? "اطلاعات راهبرد در Workbook اعمال شده، اما ثبت یا تأیید تاریخچه تغییرات ناموفق بوده است. " + detail
                : "عملیات راهبرد با موفقیت کامل انجام نشد. " + detail;
            const error = new Error(message);
            error.code = result && result.errors && result.errors[0] ? result.errors[0].code : "STRATEGY_OPERATION_FAILED";
            error.operationResult = result;
            throw error;
        }
        return Object.assign({ strategyCode: strategyCode, operationResult: result }, resultFields || {});
    }

    /**
     * Reads strategy and objective records for the management interface.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @returns {Promise<Object>} Strategy and objective collections.
     */
    async function read(context) {
        const strategyData = await WorkbookDataAccessService.readTable(context, STRATEGY_TABLE);
        const objectiveData = await WorkbookDataAccessService.readTable(context, OBJECTIVE_TABLE);
        const relationshipColumns = strategyData.columns.filter(function (column) {
            return /^O\d{3}$/i.test(String(column.excelHeader || "").trim());
        });
        if (!relationshipColumns.length) {
            fail("تعریف ستون‌های ارتباط راهبرد با اهداف در HeaderRegistry پیدا نشد.", "OBJECTIVE_RELATION_COLUMNS_MISSING");
        }
        const strategies = strategyData.records.map(function (record, index) {
            const relatedObjectiveCodes = relationshipColumns.filter(function (column) {
                return toBoolean(record[column.columnName]);
            }).map(function (column) { return String(column.excelHeader).trim(); });
            return {
                rowNumber: record.RowNumber === null || record.RowNumber === undefined ? index + 1 : record.RowNumber,
                strategyCode: String(record.StrategyCode || "").trim(),
                strategyTitle: String(record.StrategyTitle || ""),
                strategyShortTitle: String(record.StrategyShortTitle || ""),
                relatedObjectiveCodes: relatedObjectiveCodes,
                isDeleted: toBoolean(record.IsDeleted),
                sourceRowIndex: index
            };
        }).filter(function (record) {
            return record.strategyCode || record.strategyTitle || record.strategyShortTitle;
        });
        const objectives = objectiveData.records.map(function (record) {
            return {
                objectiveCode: String(record.ObjectiveCode || "").trim(),
                objectiveTitle: String(record.ObjectiveTitle || ""),
                objectiveShortTitle: String(record.ObjectiveShortTitle || ""),
                isDeleted: toBoolean(record.IsDeleted)
            };
        }).filter(function (record) { return record.objectiveCode; });
        return { strategies: strategies, objectives: objectives };
    }

    /**
     * Creates a strategy and its selected objective relationships through the coordinator.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @param {Object} input - Strategy titles and selected objective codes.
     * @returns {Promise<Object>} Created strategy identity and verified operation result.
     */
    async function create(context, input) {
        const data = await getStrategyData(context);
        const objectives = await getObjectiveData(context);
        const values = validateTitles(input.title, input.shortTitle, data.rows, data.headers, null);
        const selected = validateSelectedObjectives(input.objectiveCodes, objectives, data.objectiveColumns);
        const relationshipDefinitions = await getRelationshipDefinitions(context);
        const code = nextCode(data.rows, data.headers);
        const record = {
            StrategyTitle: values.title,
            StrategyCode: code,
            StrategyShortTitle: values.shortTitle,
            IsDeleted: false
        };
        relationshipDefinitions.forEach(function (definition) {
            record[definition.columnName] = selected.indexOf(String(definition.excelHeader).trim()) >= 0;
        });
        return executeOfficial(context, {
            operation: "Create",
            tableName: STRATEGY_TABLE,
            entityType: ENTITY_TYPE,
            entityId: code,
            key: { fieldName: "StrategyCode", value: code },
            record: record,
            actor: { name: "اعلام‌نشده" },
            environment: getEnvironment(),
            source: "PerformanceReportingAddIn"
        }, code);
    }

    /**
     * Updates strategy titles and objective relationships through the coordinator.
     * Existing links to deleted objectives are retained and cannot be newly selected.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @param {Object} input - Strategy code, titles, and selected objective codes.
     * @returns {Promise<Object>} Updated strategy identity and verified operation result.
     */
    async function update(context, input) {
        const data = await getStrategyData(context);
        const objectives = await getObjectiveData(context);
        const codeIndex = indexOf(data.headers, "کد راهبرد");
        const deletedIndex = indexOf(data.headers, "IsDeleted");
        const rowIndex = data.rows.findIndex(function (row) {
            return String(row[codeIndex] || "").trim() === input.code;
        });
        if (rowIndex < 0) fail("راهبرد موردنظر برای ویرایش پیدا نشد.", "STRATEGY_NOT_FOUND");
        if (toBoolean(data.rows[rowIndex][deletedIndex])) fail("ویرایش راهبرد حذف‌شده مجاز نیست.", "STRATEGY_DELETED");
        const values = validateTitles(input.title, input.shortTitle, data.rows, data.headers, input.code);
        const selected = validateSelectedObjectives(input.objectiveCodes, objectives, data.objectiveColumns);
        const existingDeletedObjectiveCodes = data.objectiveColumns.filter(function (objectiveCode) {
            const objective = objectives.find(function (item) { return item.objectiveCode === objectiveCode; });
            return objective && objective.isDeleted && toBoolean(data.rows[rowIndex][indexOf(data.headers, objectiveCode)]);
        });
        const finalCodes = selected.concat(existingDeletedObjectiveCodes);
        const relationshipDefinitions = await getRelationshipDefinitions(context);
        const changes = {
            StrategyTitle: values.title,
            StrategyShortTitle: values.shortTitle
        };
        relationshipDefinitions.forEach(function (definition) {
            const objectiveCode = String(definition.excelHeader).trim();
            changes[definition.columnName] = finalCodes.indexOf(objectiveCode) >= 0;
        });
        return executeOfficial(context, {
            operation: "Update",
            tableName: STRATEGY_TABLE,
            entityType: ENTITY_TYPE,
            entityId: input.code,
            key: { fieldName: "StrategyCode", value: input.code },
            changes: changes,
            actor: { name: "اعلام‌نشده" },
            environment: getEnvironment(),
            source: "PerformanceReportingAddIn"
        }, input.code, { preservedDeletedObjectiveCodes: existingDeletedObjectiveCodes });
    }

    /**
     * Changes a strategy's logical deletion state through the coordinator.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @param {string} code - Strategy code.
     * @param {boolean} targetDeleted - True for deletion; false for restoration.
     * @returns {Promise<Object>} Verified lifecycle state and operation result.
     */
    async function setDeleted(context, code, targetDeleted) {
        const normalizedCode = String(code || "").trim();
        if (!normalizedCode) fail("کد راهبرد مشخص نشده است.", "STRATEGY_CODE_REQUIRED");
        const data = await getStrategyData(context);
        const codeIndex = indexOf(data.headers, "کد راهبرد");
        const deletedIndex = indexOf(data.headers, "IsDeleted");
        const rowIndex = data.rows.findIndex(function (row) {
            return String(row[codeIndex] || "").trim() === normalizedCode;
        });
        if (rowIndex < 0) fail("راهبرد با کد «" + normalizedCode + "» پیدا نشد.", "STRATEGY_NOT_FOUND");
        const currentDeleted = toBoolean(data.rows[rowIndex][deletedIndex]);
        if (currentDeleted === targetDeleted) {
            fail(targetDeleted ? "این راهبرد قبلاً حذف شده است." : "این راهبرد در وضعیت فعال قرار دارد.",
                targetDeleted ? "STRATEGY_ALREADY_DELETED" : "STRATEGY_NOT_DELETED");
        }
        return executeOfficial(context, {
            operation: targetDeleted ? "Delete" : "Restore",
            tableName: STRATEGY_TABLE,
            entityType: ENTITY_TYPE,
            entityId: normalizedCode,
            key: { fieldName: "StrategyCode", value: normalizedCode },
            fieldName: "IsDeleted",
            actor: { name: "اعلام‌نشده" },
            environment: getEnvironment(),
            source: "PerformanceReportingAddIn"
        }, normalizedCode, { isDeleted: targetDeleted });
    }

    /**
     * Marks a strategy as logically deleted.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @param {string} code - Strategy code.
     * @returns {Promise<Object>} Verified deletion result.
     */
    async function softDelete(context, code) {
        return setDeleted(context, code, true);
    }

    /**
     * Restores a logically deleted strategy.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @param {string} code - Strategy code.
     * @returns {Promise<Object>} Verified restoration result.
     */
    async function restore(context, code) {
        return setDeleted(context, code, false);
    }

    return {
        read: read,
        create: create,
        update: update,
        softDelete: softDelete,
        restore: restore
    };
})();
