"use strict";

const WorkbookSchemaService = (function () {

    const REGISTRY_TABLE = "Table_HeaderRegistry";

    const EXPECTED_CORE_TABLES = [
        "Table_objectives",
        "Table_strategies",
        "Table_action",
        "Table_ActionDependencies"
    ];

    const REQUIRED_REGISTRY_COLUMNS = [
        "TableName",
        "ColumnName",
        "ExcelHeader",
        "DisplayName",
        "DataType",
        "ValueSource",
        "IsRequired",
        "IsMvpField",
        "IsSystemField",
        "ValidationStage",
        "ValidationRule",
        "DisplayOrder",
        "Description",
        "IsDirectlyEditable"
    ];

    function addIssue(issues, code, message, tableName) {
        issues.push({
            code: code,
            message: message,
            tableName: tableName || null
        });
    }

    function isBlank(value) {
        return value === null ||
            value === undefined ||
            String(value).trim().length === 0;
    }

    function normalizeHeaderForDuplicateCheck(value) {
        return String(value === null || value === undefined ? "" : value);
    }

    function readTableHeaders(table) {
        const headerRange = table.getHeaderRowRange();
        headerRange.load("values");
        return headerRange;
    }

    async function validate(context) {
        const workbook = context.workbook;
        const issues = [];
        const warnings = [];
        const tables = {};

        let registryTable;

        try {
            registryTable = workbook.tables.getItemOrNullObject(REGISTRY_TABLE);
            registryTable.load("name");
        } catch (error) {
            addIssue(
                issues,
                "REGISTRY_TABLE_NOT_FOUND",
                "جدول مرجع Table_HeaderRegistry در Workbook پیدا نشد."
            );

            return {
                isValid: false,
                registryRecordCount: 0,
                validatedTableCount: 0,
                issues: issues,
                warnings: warnings
            };
        }

        let registryHeaderRange;
        let registryBodyRange;

        try {
            await context.sync();

            if (registryTable.isNullObject) {
                addIssue(
                    issues,
                    "REGISTRY_TABLE_NOT_FOUND",
                    "جدول مرجع Table_HeaderRegistry در Workbook پیدا نشد."
                );

                return {
                    isValid: false,
                    registryRecordCount: 0,
                    validatedTableCount: 0,
                    issues: issues,
                    warnings: warnings
                };
            }

            registryHeaderRange = readTableHeaders(registryTable);
            registryBodyRange = registryTable.getDataBodyRange();
            registryBodyRange.load("values");
            await context.sync();
        } catch (error) {
            addIssue(
                issues,
                "REGISTRY_READ_FAILED",
                "خواندن اطلاعات Table_HeaderRegistry ناموفق بود: " + error.message
            );

            return {
                isValid: false,
                registryRecordCount: 0,
                validatedTableCount: 0,
                issues: issues,
                warnings: warnings
            };
        }

        const registryHeaders = registryHeaderRange.values[0] || [];
        const registryHeaderSet = new Set(registryHeaders);

        REQUIRED_REGISTRY_COLUMNS.forEach(function (requiredColumn) {
            if (!registryHeaderSet.has(requiredColumn)) {
                addIssue(
                    issues,
                    "REGISTRY_COLUMN_MISSING",
                    "ستون فنی " + requiredColumn + " در Table_HeaderRegistry وجود ندارد."
                );
            }
        });

        registryHeaders.forEach(function (header) {
            if (REQUIRED_REGISTRY_COLUMNS.indexOf(header) < 0) {
                addIssue(
                    issues,
                    "REGISTRY_UNEXPECTED_COLUMN",
                    "ستون تعریف‌نشده در Table_HeaderRegistry مشاهده شد: " + header
                );
            }
        });

        if (registryHeaders.length !== REQUIRED_REGISTRY_COLUMNS.length) {
            addIssue(
                issues,
                "REGISTRY_COLUMN_COUNT_MISMATCH",
                "تعداد ستون‌های Table_HeaderRegistry باید دقیقاً ۱۴ ستون باشد."
            );
        }

        const duplicateRegistryHeaders = [];
        const registryHeaderSeen = new Set();

        registryHeaders.forEach(function (header) {
            const key = normalizeHeaderForDuplicateCheck(header);

            if (registryHeaderSeen.has(key)) {
                duplicateRegistryHeaders.push(key);
            }

            registryHeaderSeen.add(key);
        });

        duplicateRegistryHeaders.forEach(function (header) {
            addIssue(
                issues,
                "REGISTRY_DUPLICATE_HEADER",
                "سرستون تکراری در Table_HeaderRegistry: " + header
            );
        });

        if (issues.length > 0) {
            return {
                isValid: false,
                registryRecordCount: registryBodyRange.values.length,
                validatedTableCount: 0,
                issues: issues,
                warnings: warnings
            };
        }

        const registryIndex = {};
        REQUIRED_REGISTRY_COLUMNS.forEach(function (columnName) {
            registryIndex[columnName] = registryHeaders.indexOf(columnName);
        });

        const registryRows = registryBodyRange.values || [];
        const schemaByTable = {};
        const registryKeys = new Set();

        registryRows.forEach(function (row, rowIndex) {
            const tableName = row[registryIndex.TableName];
            const columnName = row[registryIndex.ColumnName];
            const excelHeader = row[registryIndex.ExcelHeader];
            const displayOrder = row[registryIndex.DisplayOrder];

            if (isBlank(tableName) || isBlank(columnName) || isBlank(excelHeader)) {
                addIssue(
                    issues,
                    "REGISTRY_REQUIRED_VALUE_EMPTY",
                    "در ردیف " + (rowIndex + 1) +
                    " جدول مرجع، یکی از TableName، ColumnName یا ExcelHeader خالی است."
                );
                return;
            }

            const key = String(tableName) + "|" + String(columnName);

            if (registryKeys.has(key)) {
                addIssue(
                    issues,
                    "REGISTRY_DUPLICATE_KEY",
                    "کلید تکراری در فرهنگ داده: " + key,
                    String(tableName)
                );
            }

            registryKeys.add(key);

            if (!Number.isFinite(Number(displayOrder))) {
                addIssue(
                    issues,
                    "REGISTRY_INVALID_DISPLAY_ORDER",
                    "DisplayOrder برای " + key + " عدد معتبر نیست.",
                    String(tableName)
                );
            }

            if (!schemaByTable[tableName]) {
                schemaByTable[tableName] = [];
            }

            schemaByTable[tableName].push({
                columnName: String(columnName),
                excelHeader: String(excelHeader),
                displayOrder: Number(displayOrder)
            });
        });

        EXPECTED_CORE_TABLES.forEach(function (tableName) {
            if (!schemaByTable[tableName] || schemaByTable[tableName].length === 0) {
                addIssue(
                    issues,
                    "CORE_TABLE_NOT_REGISTERED",
                    "جدول اصلی " + tableName + " در HeaderRegistry تعریف نشده است.",
                    tableName
                );
            }
        });

        const registeredTableNames = Object.keys(schemaByTable);

        registeredTableNames.forEach(function (tableName) {
            const definitions = schemaByTable[tableName];
            const technicalNames = new Set();
            const excelHeaders = new Set();
            const displayOrders = new Set();

            definitions.forEach(function (definition) {
                if (technicalNames.has(definition.columnName)) {
                    addIssue(
                        issues,
                        "DUPLICATE_TECHNICAL_COLUMN",
                        "نام فنی ستون تکراری است: " + definition.columnName,
                        tableName
                    );
                }

                if (excelHeaders.has(definition.excelHeader)) {
                    addIssue(
                        issues,
                        "DUPLICATE_REGISTERED_EXCEL_HEADER",
                        "ExcelHeader تکراری در فرهنگ داده: " + definition.excelHeader,
                        tableName
                    );
                }

                if (displayOrders.has(definition.displayOrder)) {
                    addIssue(
                        issues,
                        "DUPLICATE_DISPLAY_ORDER",
                        "DisplayOrder تکراری در جدول " + tableName +
                        ": " + definition.displayOrder,
                        tableName
                    );
                }

                technicalNames.add(definition.columnName);
                excelHeaders.add(definition.excelHeader);
                displayOrders.add(definition.displayOrder);
            });
        });

        if (issues.length > 0) {
            return {
                isValid: false,
                registryRecordCount: registryRows.length,
                validatedTableCount: 0,
                issues: issues,
                warnings: warnings
            };
        }

        const tableHeaderRanges = {};

        registeredTableNames.forEach(function (tableName) {
            const table = workbook.tables.getItemOrNullObject(tableName);
            table.load("name");
            tables[tableName] = table;
        });

        await context.sync();

        registeredTableNames.forEach(function (tableName) {
            const table = tables[tableName];

            if (table.isNullObject) {
                addIssue(
                    issues,
                    "WORKBOOK_TABLE_NOT_FOUND",
                    "جدول " + tableName + " در Workbook پیدا نشد.",
                    tableName
                );
                return;
            }

            tableHeaderRanges[tableName] = readTableHeaders(table);
        });

        await context.sync();

        registeredTableNames.forEach(function (tableName) {
            if (!tableHeaderRanges[tableName]) {
                return;
            }

            const actualHeaders = tableHeaderRanges[tableName].values[0] || [];
            const expectedHeaders = schemaByTable[tableName].map(function (item) {
                return item.excelHeader;
            });

            const actualSeen = new Set();
            const duplicateActualHeaders = [];

            actualHeaders.forEach(function (header) {
                const key = normalizeHeaderForDuplicateCheck(header);

                if (actualSeen.has(key)) {
                    duplicateActualHeaders.push(key);
                }

                actualSeen.add(key);
            });

            duplicateActualHeaders.forEach(function (header) {
                addIssue(
                    issues,
                    "WORKBOOK_DUPLICATE_HEADER",
                    "سرستون واقعی تکراری در جدول " + tableName + ": " + header,
                    tableName
                );
            });

            const expectedSet = new Set(expectedHeaders);
            const actualSet = new Set(actualHeaders);

            expectedHeaders.forEach(function (header) {
                if (!actualSet.has(header)) {
                    addIssue(
                        issues,
                        "WORKBOOK_HEADER_MISSING",
                        "سرستون مورد انتظار در جدول " + tableName + " وجود ندارد: " + header,
                        tableName
                    );
                }
            });

            actualHeaders.forEach(function (header) {
                if (!expectedSet.has(header)) {
                    addIssue(
                        issues,
                        "WORKBOOK_HEADER_UNREGISTERED",
                        "سرستون بدون تعریف در HeaderRegistry در جدول " +
                        tableName + " مشاهده شد: " + header,
                        tableName
                    );
                }
            });

            if (actualHeaders.length !== expectedHeaders.length) {
                addIssue(
                    issues,
                    "WORKBOOK_COLUMN_COUNT_MISMATCH",
                    "تعداد ستون‌های جدول " + tableName +
                    " با تعداد فیلدهای ثبت‌شده در HeaderRegistry برابر نیست.",
                    tableName
                );
            }
        });

        return {
            isValid: issues.length === 0,
            registryRecordCount: registryRows.length,
            validatedTableCount: Object.keys(tableHeaderRanges).length,
            issues: issues,
            warnings: warnings
        };
    }

    return {
        validate: validate
    };

})();
