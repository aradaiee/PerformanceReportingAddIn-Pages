/*
 * Purpose: Persist and verify field-level change history in Table_ChangeLog.
 * Responsibilities:
 * - Ensure the approved 14-field ChangeLog schema is registered in Table_HeaderRegistry.
 * - Append ChangeLog records through WorkbookDataAccessService only.
 * - Avoid duplicate ChangeId values during retry.
 * - Verify every requested ChangeId after append.
 * Relationships:
 * - Called by DataOperationCoordinator for official business mutations.
 * - Uses WorkbookDataAccessService for ChangeLog data writes and reads.
 * - Performs a one-time, idempotent metadata bootstrap in Table_HeaderRegistry when required.
 */
"use strict";

const ChangeLogService = (function () {
    const REGISTRY_TABLE = "Table_HeaderRegistry";
    const CHANGELOG_TABLE = "Table_ChangeLog";
    const REGISTRY_HEADERS = [
        "TableName", "ColumnName", "ExcelHeader", "DisplayName", "DataType",
        "ValueSource", "IsRequired", "IsMvpField", "IsSystemField", "ValidationStage",
        "ValidationRule", "DisplayOrder", "Description", "IsDirectlyEditable"
    ];
    const DEFINITIONS = [
        ["ChangeId", "ChangeId", "Text", true, "شناسه یکتای رکورد تاریخچه"],
        ["ChangeDateTime", "ChangeDateTime", "DateTime", true, "زمان ثبت تغییر به UTC"],
        ["Actor", "Actor", "Text", true, "عامل اعلام‌شده انجام تغییر"],
        ["ActorType", "ActorType", "Text", true, "نوع اعتبار هویت عامل؛ در نبود احراز هویت Verified نباشد"],
        ["EntityType", "EntityType", "Text", true, "نوع موجودیت تغییرکرده"],
        ["EntityId", "EntityId", "Text", true, "شناسه موجودیت تغییرکرده"],
        ["Operation", "Operation", "Text", true, "نوع عملیات رسمی"],
        ["FieldName", "FieldName", "Text", true, "نام فنی فیلد تغییرکرده"],
        ["OldValue", "OldValue", "Text", false, "مقدار قبلی فیلد"],
        ["NewValue", "NewValue", "Text", false, "مقدار جدید فیلد"],
        ["Platform", "Platform", "Text", false, "بستر اجرا در صورت دسترسی"],
        ["BrowserInfo", "BrowserInfo", "Text", false, "اطلاعات مرورگر در صورت دسترسی"],
        ["OfficeVersion", "OfficeVersion", "Text", false, "نسخه Office در صورت دسترسی"],
        ["Source", "Source", "Text", true, "منشأ تغییر"]
    ];

    /**
     * Creates a standardized ChangeLog error.
     * @param {string} code - Stable error code.
     * @param {string} message - User-readable error message.
     * @returns {Error} ChangeLog error.
     */
    function createError(code, message) {
        const error = new Error(message);
        error.code = code;
        return error;
    }

    /**
     * Reads the current HeaderRegistry and returns its registered ChangeLog fields.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @returns {Promise<Object>} Registry table, headers, rows, and matching definitions.
     */
    async function readRegistry(context) {
        const table = context.workbook.tables.getItemOrNullObject(REGISTRY_TABLE);
        table.load("name");
        await context.sync();
        if (table.isNullObject) throw createError("REGISTRY_TABLE_NOT_FOUND", "Table_HeaderRegistry در Workbook پیدا نشد.");
        const headerRange = table.getHeaderRowRange();
        const bodyRange = table.getDataBodyRange();
        headerRange.load("values");
        bodyRange.load("values");
        await context.sync();
        const headers = headerRange.values[0] || [];
        const index = {};
        REGISTRY_HEADERS.forEach(function (name) {
            index[name] = headers.indexOf(name);
            if (index[name] < 0) throw createError("REGISTRY_COLUMN_MISSING", "ستون " + name + " در HeaderRegistry پیدا نشد.");
        });
        return {
            table: table,
            headers: headers,
            rows: bodyRange.values || [],
            index: index
        };
    }

    /**
     * Creates the approved metadata row for one ChangeLog field.
     * @param {Array<*>} definition - Field definition tuple.
     * @param {number} displayOrder - One-based field order.
     * @returns {Array<*>} Fourteen-column HeaderRegistry row.
     */
    function buildRegistryRow(definition, displayOrder) {
        const columnName = definition[0];
        const excelHeader = definition[1];
        const dataType = definition[2];
        const required = definition[3];
        const description = definition[4];
        return [
            CHANGELOG_TABLE, columnName, excelHeader, columnName, dataType,
            "SystemGenerated", required, true, true, "System",
            "فیلد سیستمی تاریخچه؛ فقط از طریق ChangeLogService قابل ثبت است.",
            displayOrder, description, false
        ];
    }

    /**
     * Ensures all fourteen approved ChangeLog fields are registered, without duplicating existing keys.
     * This is a schema-metadata bootstrap, not a ChangeLog data write.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @returns {Promise<Object>} Schema bootstrap result.
     */
    async function ensureSchema(context) {
        const registry = await readRegistry(context);
        const existing = new Set();
        registry.rows.forEach(function (row) {
            if (row[registry.index.TableName] === CHANGELOG_TABLE) {
                existing.add(String(row[registry.index.ColumnName]));
            }
        });
        const missing = DEFINITIONS.filter(function (definition) {
            return !existing.has(definition[0]);
        });
        if (missing.length > 0) {
            const currentRows = registry.rows.length;
            const tableRange = registry.table.getRange();
            const expandedRange = tableRange.getResizedRange(missing.length, 0);
            registry.table.resize(expandedRange);
            await context.sync();

            // پس از Resize، محدوده‌ها را دوباره از جدول دریافت می‌کنیم تا مسیر شیء معتبر باشد.
            const refreshedTable = context.workbook.tables.getItem(REGISTRY_TABLE);
            const refreshedBodyRange = refreshedTable.getDataBodyRange();
            const firstNewRow = refreshedBodyRange.getCell(currentRows, 0);
            const rows = missing.map(function (definition) {
                return buildRegistryRow(definition, DEFINITIONS.indexOf(definition) + 1);
            });
            firstNewRow.getResizedRange(rows.length - 1, REGISTRY_HEADERS.length - 1).values = rows;
            await context.sync();
            return { initialized: true, addedCount: missing.length, previousRegistryRowCount: currentRows };
        }
        return { initialized: false, addedCount: 0, previousRegistryRowCount: registry.rows.length };
    }

    /**
     * Reads existing ChangeLog IDs and appends only entries that are not already present.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @param {Array<Object>} entries - Field-level ChangeLog records.
     * @returns {Promise<Object>} Append result.
     */
    async function appendEntries(context, entries) {
        if (!Array.isArray(entries) || entries.length === 0) return { appendedCount: 0, skippedCount: 0 };
        await ensureSchema(context);
        const current = await WorkbookDataAccessService.readTable(context, CHANGELOG_TABLE);
        const existingIds = new Set(current.records.map(function (record) { return String(record.ChangeId || ""); }));
        let appendedCount = 0;
        let skippedCount = 0;
        for (const entry of entries) {
            const changeId = String(entry.ChangeId || "");
            if (!changeId) throw createError("CHANGE_ID_REQUIRED", "ChangeId برای ثبت تاریخچه الزامی است.");
            if (existingIds.has(changeId)) {
                skippedCount += 1;
                continue;
            }
            await WorkbookDataAccessService.createRecord(
                context,
                CHANGELOG_TABLE,
                entry,
                {
                    key: { fieldName: "ChangeId", value: changeId },
                    writeMode: "System",
                    systemOperation: "ChangeLogAppend"
                }
            );
            existingIds.add(changeId);
            appendedCount += 1;
        }
        return { appendedCount: appendedCount, skippedCount: skippedCount };
    }

    /**
     * Verifies that every requested ChangeId exists in the ChangeLog table.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @param {Array<string>} changeIds - Expected unique ChangeId values.
     * @returns {Promise<Object>} Verification status and count.
     */
    async function verifyEntries(context, changeIds) {
        await ensureSchema(context);
        const data = await WorkbookDataAccessService.readTable(context, CHANGELOG_TABLE);
        const existingIds = new Set(data.records.map(function (record) { return String(record.ChangeId || ""); }));
        const missing = (changeIds || []).filter(function (id) { return !existingIds.has(String(id)); });
        return {
            verified: missing.length === 0,
            recordCount: (changeIds || []).length - missing.length,
            missingChangeIds: missing
        };
    }

    return {
        ensureSchema: ensureSchema,
        appendEntries: appendEntries,
        verifyEntries: verifyEntries
    };
})();
