"use strict";

// کنترل شناسه‌ها، کدها و یکتایی عنوان‌ها
const IdentityValidator = (function () {

    const RULES = Object.freeze({
        ACTION_ID_REQUIRED: {
            ruleCode: "IDN-ACT-001",
            tableName: "Table_action",
            columnName: "ActionId",
            validationStage: "Identity",
            inProgressSeverity: "Error",
            finalSeverity: "Error",
            message: "شناسه اقدام باید یک GUID معتبر باشد."
        },
        ACTION_ID_DUPLICATE: {
            ruleCode: "IDN-ACT-002",
            tableName: "Table_action",
            columnName: "ActionId",
            validationStage: "Identity",
            inProgressSeverity: "Error",
            finalSeverity: "Error",
            message: "شناسه اقدام تکراری است."
        },
        ACTION_CODE_REQUIRED: {
            ruleCode: "IDN-ACT-003",
            tableName: "Table_action",
            columnName: "ActionCode",
            validationStage: "Identity",
            inProgressSeverity: "Error",
            finalSeverity: "Error",
            message: "کد اقدام خالی است."
        },
        ACTION_CODE_DUPLICATE: {
            ruleCode: "IDN-ACT-004",
            tableName: "Table_action",
            columnName: "ActionCode",
            validationStage: "Identity",
            inProgressSeverity: "Error",
            finalSeverity: "Error",
            message: "کد اقدام تکراری است."
        },
        ACTION_TITLE_DUPLICATE: {
            ruleCode: "IDN-ACT-005",
            tableName: "Table_action",
            columnName: "ActionTitle",
            validationStage: "Identity",
            inProgressSeverity: "Error",
            finalSeverity: "Error",
            message: "عنوان اقدام پس از نرمال‌سازی تکراری است."
        },
        STRATEGY_CODE_REQUIRED: {
            ruleCode: "IDN-STR-001",
            tableName: "Table_strategies",
            columnName: "StrategyCode",
            validationStage: "Identity",
            inProgressSeverity: "Error",
            finalSeverity: "Error",
            message: "کد راهبرد خالی است."
        },
        STRATEGY_CODE_DUPLICATE: {
            ruleCode: "IDN-STR-002",
            tableName: "Table_strategies",
            columnName: "StrategyCode",
            validationStage: "Identity",
            inProgressSeverity: "Error",
            finalSeverity: "Error",
            message: "کد راهبرد تکراری است."
        },
        STRATEGY_TITLE_DUPLICATE: {
            ruleCode: "IDN-STR-003",
            tableName: "Table_strategies",
            columnName: "StrategyTitle",
            validationStage: "Identity",
            inProgressSeverity: "Error",
            finalSeverity: "Error",
            message: "عنوان راهبرد پس از نرمال‌سازی تکراری است."
        },
        STRATEGY_SHORT_TITLE_DUPLICATE: {
            ruleCode: "IDN-STR-004",
            tableName: "Table_strategies",
            columnName: "StrategyShortTitle",
            validationStage: "Identity",
            inProgressSeverity: "Error",
            finalSeverity: "Error",
            message: "عنوان کوتاه راهبرد پس از نرمال‌سازی تکراری است."
        },
        OBJECTIVE_CODE_REQUIRED: {
            ruleCode: "IDN-OBJ-001",
            tableName: "Table_objectives",
            columnName: "ObjectiveCode",
            validationStage: "Identity",
            inProgressSeverity: "Error",
            finalSeverity: "Error",
            message: "کد هدف خالی است."
        },
        OBJECTIVE_CODE_DUPLICATE: {
            ruleCode: "IDN-OBJ-002",
            tableName: "Table_objectives",
            columnName: "ObjectiveCode",
            validationStage: "Identity",
            inProgressSeverity: "Error",
            finalSeverity: "Error",
            message: "کد هدف تکراری است."
        },
        OBJECTIVE_TITLE_DUPLICATE: {
            ruleCode: "IDN-OBJ-003",
            tableName: "Table_objectives",
            columnName: "ObjectiveTitle",
            validationStage: "Identity",
            inProgressSeverity: "Error",
            finalSeverity: "Error",
            message: "عنوان هدف پس از نرمال‌سازی تکراری است."
        },
        OBJECTIVE_SHORT_TITLE_DUPLICATE: {
            ruleCode: "IDN-OBJ-004",
            tableName: "Table_objectives",
            columnName: "ObjectiveShortTitle",
            validationStage: "Identity",
            inProgressSeverity: "Error",
            finalSeverity: "Error",
            message: "عنوان کوتاه هدف پس از نرمال‌سازی تکراری است."
        }
    });

    function isBlank(value) {
        return value === null || value === undefined ||
            (typeof value === "string" && ValidationEngine.normalizeText(value) === "");
    }

    function recordDetails(tableName, columnName, record, message) {
        return {
            tableName: tableName,
            columnName: columnName,
            recordId: record.ActionId || null,
            recordCode: record.ActionCode || record.StrategyCode || record.ObjectiveCode || null,
            message: message
        };
    }

    function add(result, rule, tableName, columnName, record, message) {
        ValidationEngine.addIssue(
            result,
            rule,
            recordDetails(tableName, columnName, record, message || rule.message)
        );
    }

    function validateUnique(records, tableName, columnName, rule, result) {
        const seen = new Map();

        records.forEach(function (record) {
            const value = record[columnName];
            if (isBlank(value)) {
                return;
            }

            const key = ValidationEngine.normalizeText(value);
            if (seen.has(key)) {
                add(result, rule, tableName, columnName, record,
                    rule.message + " مقدار تکراری: «" + String(value) + "». ");
            } else {
                seen.set(key, record);
            }
        });
    }

    function validateCode(records, tableName, columnName, requiredRule, duplicateRule, result) {
        const seen = new Map();

        records.forEach(function (record) {
            const value = record[columnName];
            if (isBlank(value)) {
                add(result, requiredRule, tableName, columnName, record);
                return;
            }

            const key = ValidationEngine.normalizeText(value);
            if (seen.has(key)) {
                add(result, duplicateRule, tableName, columnName, record,
                    duplicateRule.message + " مقدار: «" + String(value) + "». ");
            } else {
                seen.set(key, record);
            }
        });
    }

    function validateActionIds(records, result) {
        const guidPattern = /^[{]?[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}[}]?$/;
        const seen = new Set();

        records.forEach(function (record) {
            const value = record.ActionId;
            if (isBlank(value) || !guidPattern.test(String(value).trim())) {
                add(result, RULES.ACTION_ID_REQUIRED, "Table_action", "ActionId", record,
                    "شناسه اقدام خالی است یا قالب GUID معتبر ندارد.");
                return;
            }

            const key = String(value).trim().toLowerCase();
            if (seen.has(key)) {
                add(result, RULES.ACTION_ID_DUPLICATE, "Table_action", "ActionId", record);
            } else {
                seen.add(key);
            }
        });
    }

    function validate(data, result) {
        if (!data || !result) {
            throw new Error("داده‌ها و نتیجه اعتبارسنجی برای کنترل هویت الزامی هستند.");
        }

        const actions = data.actions || [];
        const strategies = data.strategies || [];
        const objectives = data.objectives || [];

        validateActionIds(actions, result);
        validateCode(actions, "Table_action", "ActionCode",
            RULES.ACTION_CODE_REQUIRED, RULES.ACTION_CODE_DUPLICATE, result);
        validateUnique(actions, "Table_action", "ActionTitle", RULES.ACTION_TITLE_DUPLICATE, result);

        validateCode(strategies, "Table_strategies", "StrategyCode",
            RULES.STRATEGY_CODE_REQUIRED, RULES.STRATEGY_CODE_DUPLICATE, result);
        validateUnique(strategies, "Table_strategies", "StrategyTitle", RULES.STRATEGY_TITLE_DUPLICATE, result);
        validateUnique(strategies, "Table_strategies", "StrategyShortTitle", RULES.STRATEGY_SHORT_TITLE_DUPLICATE, result);

        validateCode(objectives, "Table_objectives", "ObjectiveCode",
            RULES.OBJECTIVE_CODE_REQUIRED, RULES.OBJECTIVE_CODE_DUPLICATE, result);
        validateUnique(objectives, "Table_objectives", "ObjectiveTitle", RULES.OBJECTIVE_TITLE_DUPLICATE, result);
        validateUnique(objectives, "Table_objectives", "ObjectiveShortTitle", RULES.OBJECTIVE_SHORT_TITLE_DUPLICATE, result);

        return result;
    }

    return Object.freeze({ validate: validate });

})();
