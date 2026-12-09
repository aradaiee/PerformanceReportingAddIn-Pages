"use strict";

// اعتبارسنجی منطقی شبکه وابستگی اقدامات
const DependencyValidator = (function () {

    function isBlank(value) {
        return value === null || value === undefined ||
            (typeof value === "string" && ValidationEngine.normalizeText(value) === "");
    }

    function normalizeId(value) {
        return isBlank(value) ? "" : String(value).trim().toLowerCase();
    }

    function isPlaceholder(record) {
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

    function addIssue(result, ruleCode, record, columnName, message) {
        ValidationEngine.addIssue(result, {
            ruleCode: ruleCode,
            tableName: "Table_ActionDependencies",
            columnName: columnName,
            validationStage: "Registration",
            inProgressSeverity: "Error",
            finalSeverity: "Error",
            message: message
        }, {
            tableName: "Table_ActionDependencies",
            columnName: columnName,
            recordId: record.DependencyId || null,
            recordCode: null,
            message: message
        });
    }

    function buildActionIndex(actions) {
        const index = new Map();

        actions.forEach(function (action) {
            const key = normalizeId(action.ActionId);
            if (!key) return;
            if (!index.has(key)) index.set(key, []);
            index.get(key).push(action);
        });

        return index;
    }

    function validateIncompleteAndSelfReferences(dependencies, result) {
        const validRows = [];

        dependencies.forEach(function (record) {
            if (isPlaceholder(record)) return;

            const dependentId = normalizeId(record.DependentActionId);
            const prerequisiteId = normalizeId(record.PrerequisiteActionId);

            if (!dependentId || !prerequisiteId) {
                addIssue(
                    result,
                    "DEP-001",
                    record,
                    !dependentId ? "DependentActionId" : "PrerequisiteActionId",
                    "رابطه وابستگی ناقص است؛ شناسه اقدام وابسته و شناسه اقدام پیش‌نیاز باید هر دو تکمیل شوند."
                );
                return;
            }

            if (dependentId === prerequisiteId) {
                addIssue(
                    result,
                    "DEP-002",
                    record,
                    "PrerequisiteActionId",
                    "یک اقدام نمی‌تواند پیش‌نیاز خودش باشد."
                );
                return;
            }

            validRows.push(record);
        });

        return validRows;
    }

    function validateDuplicateDependencyIds(dependencies, result) {
        const seen = new Set();

        dependencies.forEach(function (record) {
            if (isPlaceholder(record) || isBlank(record.DependencyId)) return;

            const key = normalizeId(record.DependencyId);
            if (seen.has(key)) {
                addIssue(
                    result,
                    "DEP-005",
                    record,
                    "DependencyId",
                    "شناسه وابستگی تکراری است."
                );
            } else {
                seen.add(key);
            }
        });
    }

    function buildActiveGraph(validRows, actionIndex, result) {
        const graph = new Map();
        const pairGroups = new Map();
        const graphRows = [];

        validRows.forEach(function (record) {
            const dependentId = normalizeId(record.DependentActionId);
            const prerequisiteId = normalizeId(record.PrerequisiteActionId);
            const dependentMatches = actionIndex.get(dependentId) || [];
            const prerequisiteMatches = actionIndex.get(prerequisiteId) || [];

            if (dependentMatches.length !== 1 || prerequisiteMatches.length !== 1) return;

            if (!ActiveRecordScope.isActive(dependentMatches[0]) || !ActiveRecordScope.isActive(prerequisiteMatches[0])) return;

            const pairKey = prerequisiteId + "->" + dependentId;
            if (!pairGroups.has(pairKey)) {
                pairGroups.set(pairKey, []);
            }
            pairGroups.get(pairKey).push(record);
        });

        pairGroups.forEach(function (records, pairKey) {
            const representative = records[0];
            const separatorIndex = pairKey.indexOf("->");
            const prerequisiteId = pairKey.substring(0, separatorIndex);
            const dependentId = pairKey.substring(separatorIndex + 2);

            if (records.length > 1) {
                addIssue(
                    result,
                    "DEP-003",
                    records[1],
                    "PrerequisiteActionId",
                    "رابطه وابستگی فعال تکراری است؛ زوج جهت‌دار اقدام پیش‌نیاز و اقدام وابسته باید یکتا باشد."
                );
            }

            if (!graph.has(prerequisiteId)) graph.set(prerequisiteId, []);
            if (!graph.has(dependentId)) graph.set(dependentId, []);
            graph.get(prerequisiteId).push(dependentId);
            graphRows.push(representative);
        });

        return { graph: graph, rows: graphRows };
    }

    function findStronglyConnectedComponents(graph) {
        let nextIndex = 0;
        const indices = new Map();
        const lowLinks = new Map();
        const stack = [];
        const onStack = new Set();
        const components = [];

        function strongConnect(node) {
            indices.set(node, nextIndex);
            lowLinks.set(node, nextIndex);
            nextIndex += 1;
            stack.push(node);
            onStack.add(node);

            (graph.get(node) || []).forEach(function (neighbor) {
                if (!indices.has(neighbor)) {
                    strongConnect(neighbor);
                    lowLinks.set(node, Math.min(lowLinks.get(node), lowLinks.get(neighbor)));
                } else if (onStack.has(neighbor)) {
                    lowLinks.set(node, Math.min(lowLinks.get(node), indices.get(neighbor)));
                }
            });

            if (lowLinks.get(node) === indices.get(node)) {
                const component = [];
                let current;
                do {
                    current = stack.pop();
                    onStack.delete(current);
                    component.push(current);
                } while (current !== node);
                components.push(component);
            }
        }

        graph.forEach(function (_, node) {
            if (!indices.has(node)) strongConnect(node);
        });

        return components;
    }

    function validateCycles(graphData, result) {
        findStronglyConnectedComponents(graphData.graph).forEach(function (component) {
            if (component.length < 2) return;

            const members = new Set(component);
            const representative = graphData.rows.find(function (record) {
                return members.has(normalizeId(record.PrerequisiteActionId)) &&
                    members.has(normalizeId(record.DependentActionId));
            });

            if (!representative) return;

            addIssue(
                result,
                "DEP-004",
                representative,
                "DependencyGraph",
                "چرخه وابستگی در شبکه اقدامات شناسایی شد. شناسه اقدامات در چرخه: " + component.join("، ") + "."
            );
        });
    }

    function validate(data, result) {
        if (!data || !Array.isArray(data.dependencies) ||
            !Array.isArray(data.actions) || !result) {
            throw new Error("جدول وابستگی‌ها، جدول اقدامات و نتیجه اعتبارسنجی برای کنترل وابستگی‌ها الزامی هستند.");
        }

        const meaningfulRows = data.dependencies.filter(function (record) {
            return !isPlaceholder(record);
        });

        validateDuplicateDependencyIds(meaningfulRows, result);

        const structurallyValidRows = validateIncompleteAndSelfReferences(
            meaningfulRows,
            result
        );

        const actionIndex = buildActionIndex(data.actions);
        const graphData = buildActiveGraph(structurallyValidRows, actionIndex, result);
        validateCycles(graphData, result);

        return result;
    }

    return Object.freeze({ validate: validate });

})();
