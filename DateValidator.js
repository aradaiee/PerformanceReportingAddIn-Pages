"use strict";

// اعتبارسنجی ترتیب و سازگاری تاریخ‌ها
const DateValidator = (function () {

    function isBlank(value) {
        return value === null || value === undefined ||
            (typeof value === "string" && ValidationEngine.normalizeText(value) === "");
    }

    function toSerial(value) {
        if (value instanceof Date) {
            if (!Number.isFinite(value.getTime())) return null;
            return value.getTime() / 86400000 + 25569;
        }
        if (typeof value === "number" && Number.isFinite(value) && value >= 0 && value <= 2958465) {
            return value;
        }
        return null;
    }

    function addIssue(result, code, columnName, record, message) {
        ValidationEngine.addIssue(result, {
            ruleCode: code,
            tableName: "Table_action",
            columnName: columnName,
            validationStage: "Execution",
            inProgressSeverity: "Error",
            finalSeverity: "Error",
            message: message
        }, {
            tableName: "Table_action",
            columnName: columnName,
            recordId: record.ActionId || null,
            recordCode: record.ActionCode || null
        });
    }

    function validate(data, result) {
        if (!data || !Array.isArray(data.actions) || !result) {
            throw new Error("داده اقدامات و نتیجه اعتبارسنجی برای کنترل تاریخ‌ها الزامی هستند.");
        }

        ActiveRecordScope.getActiveRecords(data.actions).forEach(function (record) {
            const plannedStart = toSerial(record.PlannedStartDate);
            const plannedFinish = toSerial(record.PlannedFinishDate);
            const actualStart = toSerial(record.ActualStartDate);
            const actualFinish = toSerial(record.ActualFinishDate);

            if (!isBlank(record.PlannedStartDate) && plannedStart === null) {
                addIssue(result, "DTE-001", "PlannedStartDate", record, "تاریخ شروع برنامه‌ای معتبر نیست.");
            }
            if (!isBlank(record.PlannedFinishDate) && plannedFinish === null) {
                addIssue(result, "DTE-002", "PlannedFinishDate", record, "تاریخ پایان برنامه‌ای معتبر نیست.");
            }
            if (plannedStart !== null && plannedFinish !== null && plannedFinish < plannedStart) {
                addIssue(result, "DTE-003", "PlannedFinishDate", record,
                    "تاریخ پایان برنامه‌ای نباید قبل از تاریخ شروع برنامه‌ای باشد.");
            }
            if (!isBlank(record.ActualStartDate) && actualStart === null) {
                addIssue(result, "DTE-004", "ActualStartDate", record, "تاریخ شروع واقعی معتبر نیست.");
            }
            if (!isBlank(record.ActualFinishDate) && actualFinish === null) {
                addIssue(result, "DTE-005", "ActualFinishDate", record, "تاریخ پایان واقعی معتبر نیست.");
            }
            if (actualStart !== null && actualFinish !== null && actualFinish < actualStart) {
                addIssue(result, "DTE-006", "ActualFinishDate", record,
                    "تاریخ پایان واقعی نباید قبل از تاریخ شروع واقعی باشد.");
            }
        });
        return result;
    }

    return Object.freeze({ validate: validate });

})();
