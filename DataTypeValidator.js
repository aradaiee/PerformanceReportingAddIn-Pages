"use strict";

// کنترل نوع داده‌ها بر اساس تعاریف HeaderRegistry
const DataTypeValidator = (function () {

    const GUID_PATTERN = /^[{]?[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}[}]?$/;
    const MAX_EXCEL_DATE_SERIAL = 2958465;

    function isBlank(value) {
        return value === null || value === undefined ||
            (typeof value === "string" && ValidationEngine.normalizeText(value) === "");
    }

    function isValidExcelDate(value) {
        if (value instanceof Date) {
            return Number.isFinite(value.getTime());
        }

        return typeof value === "number" && Number.isFinite(value) &&
            value >= 0 && value <= MAX_EXCEL_DATE_SERIAL;
    }

    function isValidType(value, dataType) {
        switch (dataType) {
            case "Text":
                return typeof value === "string";
            case "Integer":
                return typeof value === "number" && Number.isFinite(value) && Number.isInteger(value);
            case "Decimal":
                return typeof value === "number" && Number.isFinite(value);
            case "Boolean":
                return typeof value === "boolean";
            case "Date":
                return isValidExcelDate(value);
            case "GUID":
                return typeof value === "string" && GUID_PATTERN.test(value.trim());
            default:
                return false;
        }
    }

    function tableLabel(tableName) {
        if (tableName === "Table_action") return "اقدام";
        if (tableName === "Table_strategies") return "راهبرد";
        if (tableName === "Table_objectives") return "هدف";
        if (tableName === "Table_ActionDependencies") return "رابطه پیش‌نیازی";
        return tableName;
    }

    function recordIdentity(record, tableName) {
        if (tableName === "Table_action") {
            return { recordId: record.ActionId || null, recordCode: record.ActionCode || null };
        }
        if (tableName === "Table_strategies") {
            return { recordId: null, recordCode: record.StrategyCode || null };
        }
        if (tableName === "Table_objectives") {
            return { recordId: null, recordCode: record.ObjectiveCode || null };
        }
        return { recordId: record.DependencyId || null, recordCode: null };
    }

    function isDependencyPlaceholder(record) {
        const meaningfulFields = [
            "DependencyId",
            "DependentActionId",
            "PrerequisiteActionId",
            "DependencyDescription",
            "DependencyType",
            "Lag"
        ];

        return meaningfulFields.every(function (field) {
            return isBlank(record[field]);
        });
    }

    function validate(data, definitions, result) {
        if (!data || !definitions || !result) {
            throw new Error("داده‌ها، تعاریف فیلدها و نتیجه اعتبارسنجی برای کنترل نوع داده الزامی هستند.");
        }

        const tableRecords = {
            Table_action: data.actions || [],
            Table_strategies: data.strategies || [],
            Table_objectives: data.objectives || [],
            Table_ActionDependencies: data.dependencies || []
        };

        Object.keys(tableRecords).forEach(function (tableName) {
            const records = tableRecords[tableName];
            const columns = definitions[tableName] || [];

            records.forEach(function (record) {
                if (tableName === "Table_ActionDependencies" && isDependencyPlaceholder(record)) {
                    return;
                }

                if (tableName === "Table_action" && !ActiveRecordScope.isActive(record)) return;
                if (tableName === "Table_strategies" && !ActiveRecordScope.isActive(record)) return;
                if (tableName === "Table_objectives" && !ActiveRecordScope.isActive(record)) return;

                columns.forEach(function (column) {
                    if (column.columnName === "IsDeleted") return;

                    const value = record[column.columnName];

                    if (isBlank(value)) {
                        return;
                    }

                    if (!isValidType(value, column.dataType)) {
                        const identity = recordIdentity(record, tableName);
                        ValidationEngine.addIssue(result, {
                            ruleCode: "DTY-001",
                            tableName: tableName,
                            columnName: column.columnName,
                            validationStage: "Optional",
                            inProgressSeverity: "Error",
                            finalSeverity: "Error",
                            message: "نوع داده فیلد «" + column.displayName + "» در جدول «" + tableLabel(tableName) + "» با تعریف فرهنگ داده سازگار نیست؛ نوع مورد انتظار: " + column.dataType + "."
                        }, {
                            tableName: tableName,
                            columnName: column.columnName,
                            recordId: identity.recordId,
                            recordCode: identity.recordCode
                        });
                    }
                });

                if (tableName === "Table_action" && !isBlank(record.ActualPerformance) &&
                    typeof record.ActualPerformance === "number" && record.ActualPerformance < 0) {
                    const identity = recordIdentity(record, tableName);
                    ValidationEngine.addIssue(result, {
                        ruleCode: "DAT-002",
                        tableName: tableName,
                        columnName: "ActualPerformance",
                        validationStage: "Execution",
                        inProgressSeverity: "Error",
                        finalSeverity: "Error",
                        message: "عملکرد واقعی نمی‌تواند منفی باشد."
                    }, {
                        tableName: tableName,
                        columnName: "ActualPerformance",
                        recordId: identity.recordId,
                        recordCode: identity.recordCode
                    });
                }
            });
        });

        return result;
    }

    return Object.freeze({ validate: validate });

})();
