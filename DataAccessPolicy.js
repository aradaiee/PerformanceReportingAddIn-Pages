/*
 * Purpose: Centralize field-level write policy for Workbook tables.
 * Responsibilities:
 * - Validate that requested fields exist in the registered table schema.
 * - Prevent writes to calculated and non-editable fields.
 * - Allow controlled system writes for generated identity and lifecycle fields.
 * Relationships:
 * - Consumed by WorkbookDataAccessService before every write operation.
 * - Reads metadata supplied by WorkbookDataAccessService from Table_HeaderRegistry.
 * - This policy is an application consistency guard, not a security boundary.
 */
"use strict";

const DataAccessPolicy = (function () {

    const ALLOWED_WRITE_TABLES = [
        "Table_objectives",
        "Table_strategies",
        "Table_action",
        "Table_ActionDependencies",
        "Table_ChangeLog"
    ];

    const SYSTEM_OPERATIONS = [
        "Create",
        "SoftDelete",
        "Restore",
        "SystemUpdate",
        "ChangeLogAppend"
    ];

    /**
     * Creates a standardized policy error.
     * @param {string} code - Stable error code.
     * @param {string} message - User-readable error message.
     * @returns {Error} Policy error.
     */
    function createError(code, message) {
        const error = new Error(message);
        error.code = code;
        return error;
    }

    /**
     * Checks whether a table is approved for ordinary data writes.
     * @param {string} tableName - Excel table name.
     * @returns {boolean} True when the table is in the approved write list.
     */
    function isWriteTableAllowed(tableName) {
        return ALLOWED_WRITE_TABLES.indexOf(tableName) >= 0;
    }

    /**
     * Validates requested fields against registered metadata and write mode.
     * @param {string} tableName - Target Excel table name.
     * @param {Array<Object>} definitions - Registered column definitions.
     * @param {Object} values - ColumnName-to-value map to be written.
     * @param {Object} options - Write options including writeMode and systemOperation.
     * @returns {Array<Object>} Validated column definitions in request order.
     * @throws {Error} When a table or field is not writable.
     */
    function validateWrite(tableName, definitions, values, options) {
        const settings = options || {};
        const writeMode = settings.writeMode || "User";
        const systemOperation = settings.systemOperation || "";

        if (!isWriteTableAllowed(tableName)) {
            throw createError(
                "TABLE_NOT_WRITABLE",
                "نوشتن مستقیم در جدول " + tableName + " از مسیر عمومی مجاز نیست."
            );
        }

        if (writeMode !== "User" && writeMode !== "System") {
            throw createError("INVALID_WRITE_MODE", "حالت نوشتن معتبر نیست.");
        }

        if (writeMode === "System" && SYSTEM_OPERATIONS.indexOf(systemOperation) < 0) {
            throw createError(
                "SYSTEM_OPERATION_NOT_ALLOWED",
                "نوع عملیات سیستمی برای نوشتن مشخص نشده یا مجاز نیست."
            );
        }

        if (!values || typeof values !== "object" || Array.isArray(values)) {
            throw createError("INVALID_RECORD_VALUES", "مقادیر رکورد برای نوشتن معتبر نیستند.");
        }

        const definitionMap = new Map();
        definitions.forEach(function (definition) {
            definitionMap.set(definition.columnName, definition);
        });

        return Object.keys(values).map(function (fieldName) {
            const definition = definitionMap.get(fieldName);

            if (!definition) {
                throw createError(
                    "FIELD_NOT_REGISTERED",
                    "فیلد فنی " + fieldName + " در HeaderRegistry برای جدول " + tableName + " تعریف نشده است."
                );
            }

            if (String(definition.valueSource || "").toLowerCase() === "calculated") {
                throw createError(
                    "FIELD_NOT_WRITABLE",
                    "فیلد محاسباتی " + fieldName + " فقط‌خواندنی است."
                );
            }

            if (definition.isSystemField) {
                if (writeMode !== "System") {
                    throw createError(
                        "SYSTEM_FIELD_REQUIRES_SYSTEM_OPERATION",
                        "نوشتن در فیلد سیستمی " + fieldName + " فقط از مسیر عملیات سیستمی مجاز است."
                    );
                }
            } else if (!definition.isDirectlyEditable) {
                throw createError(
                    "FIELD_NOT_WRITABLE",
                    "فیلد " + fieldName + " طبق HeaderRegistry قابل ویرایش مستقیم نیست."
                );
            }

            return definition;
        });
    }

    return {
        isWriteTableAllowed: isWriteTableAllowed,
        validateWrite: validateWrite
    };

})();
