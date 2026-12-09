"use strict";

// خواندن فهرست‌های مرجع از شیت پنهان categories
const ReferenceDataAccessService = (function () {

    const SHEET_NAME = "categories";

    const REQUIRED_LIST_HEADERS = [
        "حوزه",
        "کارکنان",
        "واحد سنجش",
        "نوع اقدام",
        "روابط پیشنیازی",
        "واحد زمان",
        "نوع زمان"
    ];

    function createError(code, message) {
        const error = new Error(message);
        error.code = code;
        return error;
    }

    function readColumn(values, index) {
        const items = [];

        for (let rowIndex = 1; rowIndex < values.length; rowIndex += 1) {
            const value = values[rowIndex] ? values[rowIndex][index] : null;
            if (value === null || value === undefined || String(value).trim() === "") {
                continue;
            }

            items.push(String(value));
        }

        return items;
    }

    async function readLists(context) {
        const worksheet = context.workbook.worksheets.getItemOrNullObject(SHEET_NAME);
        worksheet.load("name");
        await context.sync();

        if (worksheet.isNullObject) {
            throw createError("REFERENCE_SHEET_NOT_FOUND", "شیت مرجع categories در Workbook پیدا نشد.");
        }

        const usedRange = worksheet.getUsedRange();
        usedRange.load("values");
        await context.sync();

        const values = usedRange.values || [];
        if (values.length === 0) {
            throw createError("REFERENCE_SHEET_EMPTY", "شیت categories فاقد اطلاعات مرجع است.");
        }

        const headers = values[0] || [];
        const indexes = {};

        REQUIRED_LIST_HEADERS.forEach(function (header) {
            const matches = [];
            headers.forEach(function (value, index) {
                if (value === header) matches.push(index);
            });

            if (matches.length !== 1) {
                throw createError(
                    matches.length === 0 ? "REFERENCE_HEADER_MISSING" : "REFERENCE_HEADER_DUPLICATE",
                    "سرستون مرجع «" + header + "» در شیت categories باید دقیقاً یک‌بار وجود داشته باشد."
                );
            }

            indexes[header] = matches[0];
        });

        return {
            ActionDomain: readColumn(values, indexes["حوزه"]),
            ResponsiblePerson: readColumn(values, indexes["کارکنان"]),
            MeasurementUnit: readColumn(values, indexes["واحد سنجش"]),
            ActionType: readColumn(values, indexes["نوع اقدام"]),
            DependencyType: readColumn(values, indexes["روابط پیشنیازی"]),
            LagUnit: readColumn(values, indexes["واحد زمان"]),
            LagTimeMode: readColumn(values, indexes["نوع زمان"])
        };
    }

    return Object.freeze({ readLists: readLists });

})();
