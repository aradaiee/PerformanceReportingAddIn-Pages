"use strict";

// کنترل مقادیر مرجع و ارجاع شناسه‌ها
const ReferenceValidator = (function () {

    const REFERENCE_FIELDS = Object.freeze({
        ActionDomain: "ActionDomain",
        MeasurementUnit: "MeasurementUnit",
        ActionType: "ActionType",
        ResponsiblePerson: "ResponsiblePerson",
        Participant1: "ResponsiblePerson",
        Participant2: "ResponsiblePerson",
        Participant3: "ResponsiblePerson",
        Participant4: "ResponsiblePerson",
        Participant5: "ResponsiblePerson",
        Participant6: "ResponsiblePerson",
        Participant7: "ResponsiblePerson"
    });

    const DEPENDENCY_FIELDS = Object.freeze({
        DependencyType: "DependencyType",
        LagUnit: "LagUnit",
        LagTimeMode: "LagTimeMode"
    });

    function isBlank(value) {
        return value === null || value === undefined ||
            (typeof value === "string" && ValidationEngine.normalizeText(value) === "");
    }

    function normalize(value) {
        return ValidationEngine.normalizeText(value);
    }

    function canonicalDependencyType(value) {
        const text = normalize(value);
        const codeMatch = text.match(/\((FS|FF|SS|SF)\)\s*$/i);
        if (codeMatch) return codeMatch[1].toUpperCase();
        if (/^(FS|FF|SS|SF)$/i.test(text)) return text.toUpperCase();
        return text;
    }

    function recordDetails(record, tableName, columnName) {
        if (tableName === "Table_action") {
            return {
                tableName: tableName,
                columnName: columnName,
                recordId: record.ActionId || null,
                recordCode: record.ActionCode || null
            };
        }

        return {
            tableName: tableName,
            columnName: columnName,
            recordId: record.DependencyId || null,
            recordCode: null
        };
    }

    function addReferenceIssue(result, ruleCode, tableName, columnName, record, message, stage) {
        ValidationEngine.addIssue(result, {
            ruleCode: ruleCode,
            tableName: tableName,
            columnName: columnName,
            validationStage: stage || "Registration",
            inProgressSeverity: "Error",
            finalSeverity: "Error",
            message: message
        }, recordDetails(record, tableName, columnName));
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

    function validateReferenceListConfiguration(referenceLists, result) {
        Object.keys(referenceLists).forEach(function (listName) {
            const values = referenceLists[listName] || [];
            const seen = new Set();

            values.forEach(function (value) {
                const key = normalize(value);
                if (seen.has(key)) {
                    ValidationEngine.addIssue(result, {
                        ruleCode: "REF-CFG-001",
                        tableName: "categories",
                        columnName: listName,
                        validationStage: "Identity",
                        inProgressSeverity: "Error",
                        finalSeverity: "Error",
                        message: "مقدار تکراری در فهرست مرجع «" + listName + "» وجود دارد: «" + String(value) + "»."
                    }, {
                        tableName: "categories",
                        columnName: listName,
                        message: "مقدار تکراری در فهرست مرجع «" + listName + "» وجود دارد: «" + String(value) + "»."
                    });
                }
                seen.add(key);
            });
        });
    }

    function addMissingDependencyReference(result, record, fieldName, message) {
        ValidationEngine.addIssue(result, {
            ruleCode: "REF-004",
            tableName: "Table_ActionDependencies",
            columnName: fieldName,
            validationStage: "Registration",
            inProgressSeverity: "Warning",
            finalSeverity: "Error",
            message: message
        }, recordDetails(record, "Table_ActionDependencies", fieldName));
    }

    function validateReferenceField(records, tableName, fieldName, listName, referenceLists, result) {
        const list = referenceLists[listName] || [];
        const allowed = new Set(list.map(normalize));

        records.forEach(function (record) {
            const value = record[fieldName];
            if (isBlank(value)) return;

            if (!allowed.has(normalize(value))) {
                addReferenceIssue(
                    result,
                    "REF-001",
                    tableName,
                    fieldName,
                    record,
                    "مقدار فیلد «" + fieldName + "» در فهرست مرجع «" + listName + "» وجود ندارد: «" + String(value) + "»."
                );
            }
        });
    }

    function validateDependencyField(records, fieldName, listName, referenceLists, result) {
        const list = referenceLists[listName] || [];
        const allowed = new Set();

        list.forEach(function (item) {
            allowed.add(normalize(item));
            if (fieldName === "DependencyType") {
                allowed.add(canonicalDependencyType(item));
            }
        });

        records.forEach(function (record) {
            if (isDependencyPlaceholder(record)) return;
            const value = record[fieldName];
            if (isBlank(value)) {
                addMissingDependencyReference(
                    result,
                    record,
                    fieldName,
                    "مقدار «" + fieldName + "» برای رابطه پیش‌نیازی تکمیل نشده است."
                );
                return;
            }

            const candidate = fieldName === "DependencyType"
                ? canonicalDependencyType(value)
                : normalize(value);

            if (!allowed.has(normalize(value)) && !allowed.has(candidate)) {
                addReferenceIssue(
                    result,
                    "REF-002",
                    "Table_ActionDependencies",
                    fieldName,
                    record,
                    "مقدار فیلد «" + fieldName + "» با فهرست مرجع «" + listName + "» سازگار نیست: «" + String(value) + "»."
                );
            }
        });
    }

    function validateDependencyActionReferences(dependencies, actions, result) {
        const actionIds = new Set();
        actions.forEach(function (action) {
            if (!isBlank(action.ActionId)) {
                actionIds.add(String(action.ActionId).trim().toLowerCase());
            }
        });

        dependencies.forEach(function (record) {
            if (isDependencyPlaceholder(record)) return;

            ["DependentActionId", "PrerequisiteActionId"].forEach(function (fieldName) {
                const value = record[fieldName];
                // کامل‌بودن دو سر رابطه بر عهده DependencyValidator است.
                if (isBlank(value)) return;

                if (!actionIds.has(String(value).trim().toLowerCase())) {
                    addReferenceIssue(
                        result,
                        "REF-003",
                        "Table_ActionDependencies",
                        fieldName,
                        record,
                        "شناسه اقدام ارجاع‌شده در جدول اقدامات وجود ندارد."
                    );
                }
            });
        });
    }

    function validate(data, referenceLists, result) {
        if (!data || !referenceLists || !result) {
            throw new Error("داده‌ها، فهرست‌های مرجع و نتیجه اعتبارسنجی برای کنترل مقادیر مرجع الزامی هستند.");
        }

        validateReferenceListConfiguration(referenceLists, result);

        Object.keys(REFERENCE_FIELDS).forEach(function (fieldName) {
            validateReferenceField(
                ActiveRecordScope.getActiveRecords(data.actions),
                "Table_action",
                fieldName,
                REFERENCE_FIELDS[fieldName],
                referenceLists,
                result
            );
        });

        Object.keys(DEPENDENCY_FIELDS).forEach(function (fieldName) {
            validateDependencyField(
                data.dependencies || [],
                fieldName,
                DEPENDENCY_FIELDS[fieldName],
                referenceLists,
                result
            );
        });

        validateDependencyActionReferences(data.dependencies || [], data.actions || [], result);

        return result;
    }

    return Object.freeze({ validate: validate });

})();
