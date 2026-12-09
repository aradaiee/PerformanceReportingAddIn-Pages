"use strict";

// مدیریت دامنه رکوردهای فعال و کنترل وضعیت حذف نرم‌افزاری
const ActiveRecordScope = (function () {

    const TABLES = Object.freeze([
        { key: "actions", tableName: "Table_action" },
        { key: "strategies", tableName: "Table_strategies" },
        { key: "objectives", tableName: "Table_objectives" }
    ]);

    function isActive(record) {
        return !!record && record.IsDeleted === false;
    }

    function isDeleted(record) {
        return !!record && record.IsDeleted === true;
    }

    function getActiveRecords(records) {
        return (records || []).filter(isActive);
    }

    function addStatusIssue(result, tableName, record) {
        const isBlank = record.IsDeleted === null ||
            record.IsDeleted === undefined ||
            (typeof record.IsDeleted === "string" &&
                ValidationEngine.normalizeText(record.IsDeleted) === "");

        ValidationEngine.addIssue(result, {
            ruleCode: "SYS-DEL-001",
            tableName: tableName,
            columnName: "IsDeleted",
            validationStage: "Identity",
            inProgressSeverity: "Error",
            finalSeverity: "Error",
            message: isBlank
                ? "وضعیت حذف نرم‌افزاری رکورد تکمیل نشده است؛ مقدار IsDeleted باید صریحاً TRUE یا FALSE باشد."
                : "وضعیت حذف نرم‌افزاری رکورد معتبر نیست؛ مقدار IsDeleted باید از نوع Boolean و برابر TRUE یا FALSE باشد."
        }, {
            tableName: tableName,
            columnName: "IsDeleted",
            recordId: record.ActionId || null,
            recordCode: record.ActionCode || record.StrategyCode || record.ObjectiveCode || null
        });
    }

    function validateStatuses(data, result) {
        if (!data || !result) {
            throw new Error("داده‌ها و نتیجه اعتبارسنجی برای کنترل وضعیت حذف نرم‌افزاری الزامی هستند.");
        }

        TABLES.forEach(function (table) {
            (data[table.key] || []).forEach(function (record) {
                if (typeof record.IsDeleted !== "boolean") {
                    addStatusIssue(result, table.tableName, record);
                }
            });
        });

        return result;
    }

    return Object.freeze({
        isActive: isActive,
        isDeleted: isDeleted,
        getActiveRecords: getActiveRecords,
        validateStatuses: validateStatuses
    });

})();
