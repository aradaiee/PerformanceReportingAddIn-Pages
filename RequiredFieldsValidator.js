"use strict";

// کنترل فیلدهای الزامی و قواعد پایه عملکرد برنامه‌ای
const RequiredFieldsValidator = (function () {

    const RULES = Object.freeze({
        ACTION_TITLE: makeRule("ACT-001", "ActionTitle", "عنوان اقدام خالی است."),
        ACTION_DOMAIN: makeRule("ACT-002", "ActionDomain", "حوزه اقدام انتخاب نشده است."),
        PERFORMANCE_INDICATOR: makeRule("ACT-003", "PerformanceIndicator", "شاخص ارزیابی عملکرد وارد نشده است."),
        MEASUREMENT_UNIT: makeRule("ACT-004", "MeasurementUnit", "واحد سنجش انتخاب نشده است."),
        PLANNED_PERFORMANCE: makeRule("ACT-005", "PlannedPerformance", "عملکرد برنامه‌ریزی‌شده وارد نشده است."),
        PLANNED_PERFORMANCE_POSITIVE: makeRule("ACT-006", "PlannedPerformance", "عملکرد برنامه‌ریزی‌شده در ثبت نهایی باید بزرگ‌تر از صفر باشد."),
        ACTION_TYPE: makeRule("ACT-007", "ActionType", "نوع اقدام انتخاب نشده است."),
        PLANNED_START: makeRule("ACT-008", "PlannedStartDate", "تاریخ شروع برنامه‌ای وارد نشده است."),
        PLANNED_FINISH: makeRule("ACT-009", "PlannedFinishDate", "تاریخ پایان برنامه‌ای وارد نشده است."),
        RESPONSIBLE_PERSON: makeRule("ACT-010", "ResponsiblePerson", "مسئول اقدام انتخاب نشده است."),
        STRATEGY_TITLE: makeRule("STR-001", "StrategyTitle", "عنوان راهبرد خالی است.", "Table_strategies"),
        STRATEGY_SHORT_TITLE: makeRule("STR-002", "StrategyShortTitle", "عنوان کوتاه راهبرد خالی است.", "Table_strategies"),
        OBJECTIVE_TITLE: makeRule("OBJ-001", "ObjectiveTitle", "عنوان هدف خالی است.", "Table_objectives"),
        OBJECTIVE_SHORT_TITLE: makeRule("OBJ-002", "ObjectiveShortTitle", "عنوان کوتاه هدف خالی است.", "Table_objectives")
    });

    function makeRule(code, columnName, message, tableName) {
        return Object.freeze({
            ruleCode: code,
            tableName: tableName || "Table_action",
            columnName: columnName,
            validationStage: "Registration",
            inProgressSeverity: "Warning",
            finalSeverity: "Error",
            message: message
        });
    }

    function isBlank(value) {
        return value === null || value === undefined ||
            (typeof value === "string" && ValidationEngine.normalizeText(value) === "");
    }

    function details(record, columnName, message, tableName) {
        return {
            tableName: tableName || "Table_action",
            columnName: columnName,
            recordId: record.ActionId || null,
            recordCode: record.ActionCode || null,
            message: message
        };
    }

    function addMissing(result, rule, record, customMessage) {
        ValidationEngine.addIssue(
            result,
            rule,
            details(record, rule.columnName, customMessage || rule.message, rule.tableName)
        );
    }

    function validate(data, result) {
        if (!data || !Array.isArray(data.actions) || !Array.isArray(data.strategies) ||
            !Array.isArray(data.objectives) || !result) {
            throw new Error("جداول اقدامات، راهبردها، اهداف و نتیجه اعتبارسنجی برای کنترل فیلدهای الزامی الزامی هستند.");
        }

        ActiveRecordScope.getActiveRecords(data.objectives).forEach(function (record) {
            if (isBlank(record.ObjectiveTitle)) {
                addMissing(result, RULES.OBJECTIVE_TITLE, record);
            }
            if (isBlank(record.ObjectiveShortTitle)) {
                addMissing(result, RULES.OBJECTIVE_SHORT_TITLE, record);
            }
        });

        ActiveRecordScope.getActiveRecords(data.strategies).forEach(function (record) {
            if (isBlank(record.StrategyTitle)) {
                addMissing(result, RULES.STRATEGY_TITLE, record);
            }
            if (isBlank(record.StrategyShortTitle)) {
                addMissing(result, RULES.STRATEGY_SHORT_TITLE, record);
            }
        });

        ActiveRecordScope.getActiveRecords(data.actions).forEach(function (record) {
            if (isBlank(record.ActionTitle)) {
                addMissing(result, RULES.ACTION_TITLE, record);
            }

            if (isBlank(record.ActionDomain)) {
                addMissing(result, RULES.ACTION_DOMAIN, record);
            }

            if (isBlank(record.PerformanceIndicator)) {
                addMissing(result, RULES.PERFORMANCE_INDICATOR, record);
            }

            if (isBlank(record.ActionType)) {
                addMissing(result, RULES.ACTION_TYPE, record);
            }

            if (isBlank(record.ResponsiblePerson)) {
                addMissing(result, RULES.RESPONSIBLE_PERSON, record);
            }

            if (isBlank(record.PlannedStartDate)) {
                addMissing(result, RULES.PLANNED_START, record);
            }

            if (isBlank(record.PlannedFinishDate)) {
                addMissing(result, RULES.PLANNED_FINISH, record);
            }

            const plannedPerformance = record.PlannedPerformance;
            const hasPlannedPerformance = !isBlank(plannedPerformance);

            if (!hasPlannedPerformance) {
                addMissing(result, RULES.PLANNED_PERFORMANCE, record);
            } else if (typeof plannedPerformance !== "number" || !Number.isFinite(plannedPerformance)) {
                addMissing(result, {
                    ruleCode: "ACT-005A",
                    tableName: "Table_action",
                    columnName: "PlannedPerformance",
                    validationStage: "Registration",
                    inProgressSeverity: "Error",
                    finalSeverity: "Error",
                    message: "عملکرد برنامه‌ریزی‌شده باید مقدار عددی معتبر داشته باشد."
                }, record);
            } else if (plannedPerformance < 0) {
                addMissing(result, {
                    ruleCode: "ACT-005B",
                    tableName: "Table_action",
                    columnName: "PlannedPerformance",
                    validationStage: "Registration",
                    inProgressSeverity: "Error",
                    finalSeverity: "Error",
                    message: "عملکرد برنامه‌ریزی‌شده نمی‌تواند منفی باشد."
                }, record);
            } else if (plannedPerformance === 0) {
                addMissing(result, RULES.PLANNED_PERFORMANCE_POSITIVE, record);
            }

            // واحد سنجش در صورت ورود عملکرد برنامه‌ای الزامی است.
            if (hasPlannedPerformance && isBlank(record.MeasurementUnit)) {
                addMissing(result, RULES.MEASUREMENT_UNIT, record);
            }
        });

        return result;
    }

    return Object.freeze({ validate: validate });

})();
