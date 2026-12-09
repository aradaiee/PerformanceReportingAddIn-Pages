"use strict";

// هسته عمومی اعتبارسنجی و نرمال‌سازی متن
const ValidationEngine = (function () {

    const MODES = Object.freeze({
        IN_PROGRESS: "InProgress",
        FINAL_REGISTRATION: "FinalRegistration"
    });

    const SEVERITIES = Object.freeze({
        ERROR: "Error",
        WARNING: "Warning"
    });

    const NO_ISSUE = "None";

    // ایجاد کلید مقایسه متنی بدون تغییر مقدار اصلی سلول
    function normalizeText(value) {

        if (value === null || value === undefined) {
            return "";
        }

        let normalized = String(value).normalize("NFC");

        normalized = normalized
            .replace(/ي/g, "ی")
            .replace(/ك/g, "ک")
            .replace(/\u200C/g, " ")
            .replace(/[\s\u00A0]+/g, " ")
            .trim();

        return normalized.normalize("NFC");
    }

    function createResult(mode) {

        if (mode !== MODES.IN_PROGRESS &&
            mode !== MODES.FINAL_REGISTRATION) {
            throw createError(
                "INVALID_VALIDATION_MODE",
                "حالت اعتبارسنجی معتبر نیست."
            );
        }

        return {
            validationMode: mode,
            validatedAt: null,
            errors: [],
            warnings: [],
            isValid: true,
            canFinalize: mode === MODES.FINAL_REGISTRATION ? true : null
        };
    }

    function createError(code, message) {
        const error = new Error(message);
        error.code = code;
        return error;
    }

    function resolveSeverity(rule, mode) {

        if (!rule || typeof rule !== "object") {
            throw createError(
                "INVALID_VALIDATION_RULE",
                "تعریف قاعده اعتبارسنجی معتبر نیست."
            );
        }

        let severity;

        if (mode === MODES.IN_PROGRESS) {
            severity = rule.inProgressSeverity;
        } else if (mode === MODES.FINAL_REGISTRATION) {
            severity = rule.finalSeverity;
        } else {
            throw createError(
                "INVALID_VALIDATION_MODE",
                "حالت اعتبارسنجی معتبر نیست."
            );
        }

        if (severity === NO_ISSUE || severity === null || severity === undefined || severity === "") {
            return null;
        }

        if (severity !== SEVERITIES.ERROR && severity !== SEVERITIES.WARNING) {
            throw createError(
                "INVALID_RULE_SEVERITY",
                "شدت تعریف‌شده برای قاعده معتبر نیست: " + severity
            );
        }

        return severity;
    }

    function addIssue(result, rule, details) {

        if (!result || !Array.isArray(result.errors) || !Array.isArray(result.warnings)) {
            throw createError(
                "INVALID_VALIDATION_RESULT",
                "ساختار نتیجه اعتبارسنجی معتبر نیست."
            );
        }

        const severity = resolveSeverity(rule, result.validationMode);

        if (!severity) {
            return false;
        }

        const issueDetails = details || {};
        const issue = {
            severity: severity,
            ruleCode: rule.ruleCode || "",
            tableName: issueDetails.tableName || rule.tableName || "",
            columnName: issueDetails.columnName || rule.columnName || "",
            excelHeader: issueDetails.excelHeader || "",
            recordId: issueDetails.recordId || null,
            recordCode: issueDetails.recordCode || null,
            message: issueDetails.message || rule.message || "خطای اعتبارسنجی.",
            validationStage: rule.validationStage || "",
            validationMode: result.validationMode
        };

        if (severity === SEVERITIES.ERROR) {
            result.errors.push(issue);
        } else {
            result.warnings.push(issue);
        }

        return true;
    }

    function finalizeResult(result) {

        if (!result || !Array.isArray(result.errors) || !Array.isArray(result.warnings)) {
            throw createError(
                "INVALID_VALIDATION_RESULT",
                "ساختار نتیجه اعتبارسنجی معتبر نیست."
            );
        }

        result.validatedAt = new Date().toISOString();
        result.isValid = result.errors.length === 0;
        result.canFinalize = result.validationMode === MODES.FINAL_REGISTRATION
            ? result.errors.length === 0
            : null;

        return result;
    }

    return Object.freeze({
        modes: MODES,
        severities: SEVERITIES,
        normalizeText: normalizeText,
        createResult: createResult,
        resolveSeverity: resolveSeverity,
        addIssue: addIssue,
        finalizeResult: finalizeResult
    });

})();
