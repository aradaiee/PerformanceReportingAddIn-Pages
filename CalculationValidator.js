"use strict";

// کنترل سازگاری خروجی‌های محاسباتی بدون تغییر داده‌های Workbook
const CalculationValidator = (function () {

    const TOLERANCE = 0.0000001;

    function isBlank(value) {
        return value === null || value === undefined ||
            (typeof value === "string" && ValidationEngine.normalizeText(value) === "");
    }

    function toSerial(value) {
        if (value instanceof Date) {
            if (!Number.isFinite(value.getTime())) return null;
            return value.getTime() / 86400000 + 25569;
        }
        return typeof value === "number" && Number.isFinite(value) ? value : null;
    }

    function toNumber(value) {
        return typeof value === "number" && Number.isFinite(value) ? value : null;
    }

    function addIssue(result, code, columnName, record, message) {
        ValidationEngine.addIssue(result, {
            ruleCode: code,
            tableName: "Table_action",
            columnName: columnName,
            validationStage: "Reporting",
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

    function checkDerived(record, result, code, field, expected, message) {
        const actual = record[field];
        if (expected === null) {
            if (!isBlank(actual)) {
                addIssue(result, code, field, record, message);
            }
            return;
        }
        const actualNumber = toNumber(actual);
        if (actualNumber === null || Math.abs(actualNumber - expected) > TOLERANCE) {
            addIssue(result, code, field, record, message);
        }
    }

    function validate(data, result) {
        if (!data || !Array.isArray(data.actions) || !result) {
            throw new Error("داده اقدامات و نتیجه اعتبارسنجی برای کنترل محاسبات الزامی هستند.");
        }

        ActiveRecordScope.getActiveRecords(data.actions).forEach(function (record) {
            const plannedStart = toSerial(record.PlannedStartDate);
            const plannedFinish = toSerial(record.PlannedFinishDate);
            const actualStart = toSerial(record.ActualStartDate);
            const actualFinish = toSerial(record.ActualFinishDate);
            const plannedPerformance = toNumber(record.PlannedPerformance);
            const actualPerformance = toNumber(record.ActualPerformance);

            const plannedDuration = plannedStart !== null && plannedFinish !== null && plannedFinish >= plannedStart
                ? plannedFinish - plannedStart : null;
            checkDerived(record, result, "CAL-001", "PlannedDurationDays", plannedDuration,
                "مدت برنامه‌ای با تفاضل تاریخ پایان و شروع برنامه‌ای سازگار نیست.");

            const actualDuration = actualStart !== null && actualFinish !== null && actualFinish >= actualStart
                ? actualFinish - actualStart : null;
            checkDerived(record, result, "CAL-002", "ActualDurationDays", actualDuration,
                "مدت واقعی با تفاضل تاریخ پایان و شروع واقعی سازگار نیست.");

            const achievement = !isBlank(record.ActualPerformance) && actualPerformance !== null &&
                plannedPerformance !== null && plannedPerformance > 0
                ? actualPerformance / plannedPerformance : null;
            checkDerived(record, result, "CAL-003", "AchievementPercentage", achievement,
                "درصد تحقق برنامه با نسبت عملکرد واقعی به عملکرد برنامه‌ریزی‌شده سازگار نیست.");

            const startVariance = actualStart !== null && plannedStart !== null
                ? actualStart - plannedStart : null;
            checkDerived(record, result, "CAL-004", "StartVarianceDays", startVariance,
                "انحراف شروع با تفاضل تاریخ شروع واقعی و برنامه‌ای سازگار نیست.");

            const finishVariance = actualFinish !== null && plannedFinish !== null
                ? actualFinish - plannedFinish : null;
            checkDerived(record, result, "CAL-005", "FinishVarianceDays", finishVariance,
                "انحراف پایان با تفاضل تاریخ پایان واقعی و برنامه‌ای سازگار نیست.");
        });
        return result;
    }

    return Object.freeze({ validate: validate });

})();
