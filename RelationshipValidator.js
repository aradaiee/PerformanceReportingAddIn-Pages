"use strict";

// کنترل روابط چندبه‌چند اقدامات، راهبردها و اهداف
const RelationshipValidator = (function () {

    function isBlank(value) {
        return value === null || value === undefined ||
            (typeof value === "string" && ValidationEngine.normalizeText(value) === "");
    }

    function isSelected(value) {
        return value === true;
    }

    function identity(record, tableName) {
        if (tableName === "Table_action") {
            return {
                recordId: record.ActionId || null,
                recordCode: record.ActionCode || null
            };
        }
        if (tableName === "Table_strategies") {
            return {
                recordId: null,
                recordCode: record.StrategyCode || null
            };
        }
        return {
            recordId: null,
            recordCode: record.ObjectiveCode || null
        };
    }

    function addIssue(result, config, record, tableName) {
        const id = identity(record, tableName);

        ValidationEngine.addIssue(result, {
            ruleCode: config.ruleCode,
            tableName: tableName,
            columnName: config.columnName,
            validationStage: "Registration",
            inProgressSeverity: config.inProgressSeverity,
            finalSeverity: config.finalSeverity,
            message: config.message
        }, {
            tableName: tableName,
            columnName: config.columnName,
            recordId: id.recordId,
            recordCode: id.recordCode
        });
    }

    function getMatrixColumns(definitions, tableName, prefix) {
        const columns = definitions[tableName] || [];
        return columns.filter(function (column) {
            return column.columnName.indexOf(prefix) === 0;
        });
    }

    function createCodeIndex(records, codeField) {
        const index = new Map();

        records.forEach(function (record) {
            const code = record[codeField];
            if (isBlank(code)) return;

            const key = String(code).trim().toUpperCase();
            if (!index.has(key)) {
                index.set(key, []);
            }
            index.get(key).push(record);
        });

        return index;
    }

    function validateActionStrategyLinks(actions, strategies, actionMatrix, result) {
        const strategyIndex = createCodeIndex(strategies, "StrategyCode");

        actions.forEach(function (action) {
            if (!ActiveRecordScope.isActive(action)) return;

            const selectedColumns = actionMatrix.filter(function (column) {
                return isSelected(action[column.columnName]);
            });

            if (selectedColumns.length === 0) {
                addIssue(result, {
                    ruleCode: "RLT-001",
                    columnName: "StrategyLinks",
                    inProgressSeverity: "Warning",
                    finalSeverity: "Error",
                    message: "برای اقدام، حداقل یک راهبرد فعال انتخاب نشده است."
                }, action, "Table_action");
                return;
            }

            selectedColumns.forEach(function (column) {
                const strategyCode = column.columnName.substring("Strategy_".length).toUpperCase();
                const matches = strategyIndex.get(strategyCode) || [];
                const activeMatches = matches.filter(function (strategy) {
                    return ActiveRecordScope.isActive(strategy);
                });

                if (activeMatches.length !== 1) {
                    addIssue(result, {
                        ruleCode: "RLT-002",
                        columnName: column.columnName,
                        inProgressSeverity: "Error",
                        finalSeverity: "Error",
                        message: matches.length === 0
                            ? "راهبرد انتخاب‌شده در جدول راهبردها وجود ندارد."
                            : "راهبرد انتخاب‌شده حذف شده یا کد آن یکتا نیست."
                    }, action, "Table_action");
                }
            });
        });
    }

    function validateStrategyObjectiveLinks(strategies, objectives, strategyMatrix, result) {
        const objectiveIndex = createCodeIndex(objectives, "ObjectiveCode");

        strategies.forEach(function (strategy) {
            if (!ActiveRecordScope.isActive(strategy)) return;

            const selectedColumns = strategyMatrix.filter(function (column) {
                return isSelected(strategy[column.columnName]);
            });

            if (selectedColumns.length === 0) {
                addIssue(result, {
                    ruleCode: "RLT-003",
                    columnName: "ObjectiveLinks",
                    inProgressSeverity: "Warning",
                    finalSeverity: "Error",
                    message: "برای راهبرد، حداقل یک هدف فعال انتخاب نشده است."
                }, strategy, "Table_strategies");
                return;
            }

            selectedColumns.forEach(function (column) {
                const objectiveCode = column.columnName.substring("Objective_".length).toUpperCase();
                const matches = objectiveIndex.get(objectiveCode) || [];
                const activeMatches = matches.filter(function (objective) {
                    return ActiveRecordScope.isActive(objective);
                });

                if (activeMatches.length !== 1) {
                    addIssue(result, {
                        ruleCode: "RLT-004",
                        columnName: column.columnName,
                        inProgressSeverity: "Error",
                        finalSeverity: "Error",
                        message: matches.length === 0
                            ? "هدف انتخاب‌شده در جدول اهداف وجود ندارد."
                            : "هدف انتخاب‌شده حذف شده یا کد آن یکتا نیست."
                    }, strategy, "Table_strategies");
                }
            });
        });
    }

    function validate(data, definitions, result) {
        if (!data || !Array.isArray(data.actions) ||
            !Array.isArray(data.strategies) ||
            !Array.isArray(data.objectives) ||
            !definitions || !result) {
            throw new Error("جداول اقدامات، راهبردها، اهداف، تعاریف ستون‌ها و نتیجه اعتبارسنجی برای کنترل روابط الزامی هستند.");
        }

        const actionMatrix = getMatrixColumns(definitions, "Table_action", "Strategy_");
        const strategyMatrix = getMatrixColumns(definitions, "Table_strategies", "Objective_");

        if (actionMatrix.length === 0 || strategyMatrix.length === 0) {
            throw new Error("ستون‌های ماتریس روابط اقدامات ـ راهبردها یا راهبردها ـ اهداف در HeaderRegistry پیدا نشدند.");
        }

        validateActionStrategyLinks(data.actions, data.strategies, actionMatrix, result);
        validateStrategyObjectiveLinks(data.strategies, data.objectives, strategyMatrix, result);

        return result;
    }

    return Object.freeze({ validate: validate });

})();
