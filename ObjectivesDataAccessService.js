/*
 * Purpose: Provide the business data-access operations for strategic objectives.
 * Responsibilities:
 * - Read and validate objective records using the workbook's existing table structure.
 * - Route every official Create, Update, Delete, and Restore mutation through DataOperationCoordinator.
 * - Return success only after the workbook write and its ChangeLog records have both been verified.
 * - Keep presentation-only row formatting separate from official data mutations.
 * Relationships:
 * - Uses WorkbookDataAccessService for coordinated writes and schema-aware access.
 * - Uses DataOperationCoordinator to coordinate workbook persistence and ChangeLog.
 * - Uses ChangeLogService as the required history writer.
 * - Is called by Home.js for objective management operations.
 */
"use strict";

const ObjectivesDataAccessService = (function () {
    const TABLE_NAME = "Table_objectives";
    const ENTITY_TYPE = "Objective";
    const EXPECTED_HEADERS = ["ردیف", "کدهدف", "هدف", "عنوان کوتاه", "IsDeleted"];

    /**
     * Normalizes user-entered text for validation and persistence.
     * @param {*} value - Input value.
     * @returns {string} Trimmed text with repeated whitespace collapsed.
     */
    function normalize(value) {
        return String(value === null || value === undefined ? "" : value)
            .replace(/\s+/g, " ").trim();
    }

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
     * Loads the objective table headers and rows for business validation.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @returns {Promise<Object>} Table proxy, headers, and body values.
     * @throws {Error} When the table or a required header is missing.
     */
    async function getTableData(context) {
        const table = context.workbook.tables.getItemOrNullObject(TABLE_NAME);
        table.load("name");
        await context.sync();
        if (table.isNullObject) fail("جدول Table_objectives در Workbook پیدا نشد.", "TABLE_NOT_FOUND");
        const headerRange = table.getHeaderRowRange();
        const bodyRange = table.getDataBodyRange();
        headerRange.load("values");
        bodyRange.load("values");
        await context.sync();
        const headers = headerRange.values[0] || [];
        EXPECTED_HEADERS.forEach(function (header) {
            if (headers.indexOf(header) < 0) {
                fail("سرستون «" + header + "» در جدول اهداف پیدا نشد.", "HEADER_MISSING");
            }
        });
        return { table: table, headers: headers, rows: bodyRange.values || [] };
    }

    /**
     * Finds a header index and raises a stable error when it is absent.
     * @param {Array<string>} headers - Excel table headers.
     * @param {string} name - Required header.
     * @returns {number} Zero-based header index.
     */
    function indexOf(headers, name) {
        const index = headers.indexOf(name);
        if (index < 0) fail("سرستون «" + name + "» پیدا نشد.", "HEADER_MISSING");
        return index;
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
     * Validates objective titles and their uniqueness across active and deleted records.
     * @param {string} title - Full objective title.
     * @param {string} shortTitle - Short objective title.
     * @param {Array<Array<*>>} rows - Existing table body values.
     * @param {Array<string>} headers - Existing table headers.
     * @param {string|null} currentCode - Current objective code during update.
     * @returns {Object} Normalized title values.
     */
    function validateTitles(title, shortTitle, rows, headers, currentCode) {
        const normalizedTitle = normalize(title);
        const normalizedShort = normalize(shortTitle);
        if (!normalizedTitle) fail("عنوان کامل هدف الزامی است.", "TITLE_REQUIRED");
        if (!normalizedShort) fail("عنوان کوتاه الزامی است.", "SHORT_TITLE_REQUIRED");
        const titleIndex = indexOf(headers, "هدف");
        const shortIndex = indexOf(headers, "عنوان کوتاه");
        const codeIndex = indexOf(headers, "کدهدف");
        rows.forEach(function (row) {
            const code = String(row[codeIndex] || "");
            if (currentCode && code === currentCode) return;
            if (normalize(row[titleIndex]) === normalizedTitle) {
                fail("عنوان کامل واردشده قبلاً برای یک هدف (حتی هدف حذف‌شده) ثبت شده است.", "TITLE_DUPLICATE");
            }
            if (normalize(row[shortIndex]) === normalizedShort) {
                fail("عنوان کوتاه واردشده قبلاً برای یک هدف (حتی هدف حذف‌شده) ثبت شده است.", "SHORT_TITLE_DUPLICATE");
            }
        });
        return { title: normalizedTitle, shortTitle: normalizedShort };
    }

    /**
     * Builds the next objective code without reusing codes from deleted records.
     * @param {Array<Array<*>>} rows - Existing table body values.
     * @param {Array<string>} headers - Existing table headers.
     * @returns {string} Next sequential objective code.
     */
    function nextCode(rows, headers) {
        const codeIndex = indexOf(headers, "کدهدف");
        let max = 0;
        rows.forEach(function (row) {
            const match = /^O(\d+)$/i.exec(String(row[codeIndex] || "").trim());
            if (match) max = Math.max(max, Number(match[1]));
        });
        return "O" + String(max + 1).padStart(3, "0");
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
     * Executes an official objective mutation and requires verified ChangeLog persistence.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @param {Object} request - Coordinator request.
     * @param {string} objectiveCode - Objective identity for the returned result.
     * @param {Object} resultFields - Additional operation result fields.
     * @returns {Promise<Object>} Business result after both data and history verification.
     * @throws {Error} When data persistence or ChangeLog persistence is not confirmed.
     */
    async function executeOfficial(context, request, objectiveCode, resultFields) {
        const result = await DataOperationCoordinator.execute(context, request, {
            changeLogService: ChangeLogService
        });
        if (!result || result.success !== true) {
            const detail = result && result.errors && result.errors.length
                ? result.errors.map(function (item) { return item.message; }).join("؛ ")
                : "نتیجه عملیات از سوی هماهنگ‌کننده تأیید نشد.";
            const message = result && result.status === "DataApplied_LogPending"
                ? "اطلاعات هدف در Workbook اعمال شده، اما ثبت یا تأیید تاریخچه تغییرات ناموفق بوده است. " + detail
                : "عملیات هدف با موفقیت کامل انجام نشد. " + detail;
            const error = new Error(message);
            error.code = result && result.errors && result.errors[0] ? result.errors[0].code : "OBJECTIVE_OPERATION_FAILED";
            error.operationResult = result;
            throw error;
        }
        return Object.assign({ objectiveCode: objectiveCode, operationResult: result }, resultFields || {});
    }

    /**
     * Reads all objective records for the management interface.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @returns {Promise<Array<Object>>} Objective records.
     */
    async function read(context) {
        const data = await getTableData(context);
        const codeIndex = indexOf(data.headers, "کدهدف");
        const titleIndex = indexOf(data.headers, "هدف");
        const shortIndex = indexOf(data.headers, "عنوان کوتاه");
        const deletedIndex = indexOf(data.headers, "IsDeleted");
        const rowIndex = indexOf(data.headers, "ردیف");
        return data.rows.map(function (row, index) {
            return {
                rowNumber: row[rowIndex] === null || row[rowIndex] === undefined ? index + 1 : row[rowIndex],
                objectiveCode: String(row[codeIndex] || ""),
                objectiveTitle: String(row[titleIndex] || ""),
                objectiveShortTitle: String(row[shortIndex] || ""),
                isDeleted: toBoolean(row[deletedIndex]),
                sourceRowIndex: index
            };
        }).filter(function (record) {
            return record.objectiveCode || record.objectiveTitle || record.objectiveShortTitle;
        });
    }

    /**
     * Creates an objective through the coordinated data and ChangeLog pipeline.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @param {Object} input - Objective title and short title.
     * @returns {Promise<Object>} Created objective identity and verified operation result.
     */
    async function create(context, input) {
        const data = await getTableData(context);
        const values = validateTitles(input.title, input.shortTitle, data.rows, data.headers, null);
        const code = nextCode(data.rows, data.headers);
        const record = {
            ObjectiveCode: code,
            ObjectiveTitle: values.title,
            ObjectiveShortTitle: values.shortTitle,
            IsDeleted: false
        };
        return executeOfficial(context, {
            operation: "Create",
            tableName: TABLE_NAME,
            entityType: ENTITY_TYPE,
            entityId: code,
            key: { fieldName: "ObjectiveCode", value: code },
            record: record,
            actor: { name: "اعلام‌نشده" },
            environment: getEnvironment(),
            source: "PerformanceReportingAddIn"
        }, code);
    }

    /**
     * Clears the fill of the most recently added objective row as a presentation-only operation.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @returns {Promise<Object>} Formatting result.
     */
    async function clearLastRowFill(context) {
        const table = context.workbook.tables.getItem(TABLE_NAME);
        const body = table.getDataBodyRange();
        const lastRow = body.getLastRow();
        lastRow.format.fill.clear();
        await context.sync();
        return { formattingApplied: true };
    }

    /**
     * Updates objective titles through the coordinated data and ChangeLog pipeline.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @param {Object} input - Objective code and new title values.
     * @returns {Promise<Object>} Updated objective identity and verified operation result.
     */
    async function update(context, input) {
        const data = await getTableData(context);
        const codeIndex = indexOf(data.headers, "کدهدف");
        const titleIndex = indexOf(data.headers, "هدف");
        const shortIndex = indexOf(data.headers, "عنوان کوتاه");
        const deletedIndex = indexOf(data.headers, "IsDeleted");
        const rowIndex = data.rows.findIndex(function (row) {
            return String(row[codeIndex] || "") === input.code;
        });
        if (rowIndex < 0) fail("هدف موردنظر برای ویرایش پیدا نشد.", "OBJECTIVE_NOT_FOUND");
        if (toBoolean(data.rows[rowIndex][deletedIndex])) fail("ویرایش هدف حذف‌شده مجاز نیست.", "OBJECTIVE_DELETED");
        const values = validateTitles(input.title, input.shortTitle, data.rows, data.headers, input.code);
        const changes = {
            ObjectiveTitle: values.title,
            ObjectiveShortTitle: values.shortTitle
        };
        return executeOfficial(context, {
            operation: "Update",
            tableName: TABLE_NAME,
            entityType: ENTITY_TYPE,
            entityId: input.code,
            key: { fieldName: "ObjectiveCode", value: input.code },
            changes: changes,
            actor: { name: "اعلام‌نشده" },
            environment: getEnvironment(),
            source: "PerformanceReportingAddIn"
        }, input.code);
    }

    /**
     * Changes the objective's logical deletion state through the coordinator.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @param {string} code - Objective code.
     * @param {boolean} targetDeleted - True for deletion; false for restoration.
     * @returns {Promise<Object>} Updated lifecycle state and verified operation result.
     */
    async function setDeleted(context, code, targetDeleted) {
        const normalizedCode = String(code || "").trim();
        if (!normalizedCode) fail("کد هدف مشخص نشده است.", "OBJECTIVE_CODE_REQUIRED");
        const data = await getTableData(context);
        const codeIndex = indexOf(data.headers, "کدهدف");
        const deletedIndex = indexOf(data.headers, "IsDeleted");
        const rowIndex = data.rows.findIndex(function (row) {
            return String(row[codeIndex] || "").trim() === normalizedCode;
        });
        if (rowIndex < 0) fail("هدف با کد «" + normalizedCode + "» پیدا نشد.", "OBJECTIVE_NOT_FOUND");
        const currentDeleted = toBoolean(data.rows[rowIndex][deletedIndex]);
        if (currentDeleted === targetDeleted) {
            fail(targetDeleted ? "این هدف قبلاً حذف شده است." : "این هدف در وضعیت فعال قرار دارد.",
                targetDeleted ? "OBJECTIVE_ALREADY_DELETED" : "OBJECTIVE_NOT_DELETED");
        }
        return executeOfficial(context, {
            operation: targetDeleted ? "Delete" : "Restore",
            tableName: TABLE_NAME,
            entityType: ENTITY_TYPE,
            entityId: normalizedCode,
            key: { fieldName: "ObjectiveCode", value: normalizedCode },
            fieldName: "IsDeleted",
            actor: { name: "اعلام‌نشده" },
            environment: getEnvironment(),
            source: "PerformanceReportingAddIn"
        }, normalizedCode, { isDeleted: targetDeleted });
    }

    /**
     * Marks an objective as logically deleted.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @param {string} code - Objective code.
     * @returns {Promise<Object>} Verified deletion result.
     */
    async function softDelete(context, code) {
        return setDeleted(context, code, true);
    }

    /**
     * Restores a logically deleted objective.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @param {string} code - Objective code.
     * @returns {Promise<Object>} Verified restoration result.
     */
    async function restore(context, code) {
        return setDeleted(context, code, false);
    }

    return {
        read: read,
        create: create,
        clearLastRowFill: clearLastRowFill,
        update: update,
        softDelete: softDelete,
        restore: restore
    };
})();
