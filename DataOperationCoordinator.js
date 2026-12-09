/*
 * Purpose: Coordinate official workbook mutations with mandatory ChangeLog persistence.
 * Responsibilities:
 * - Execute a data write through WorkbookDataAccessService.
 * - Re-read and verify the changed record.
 * - Build one ChangeLog entry per changed field.
 * - Require ChangeLogService append and verification before reporting full success.
 * Relationships:
 * - Called by business data services for official Create/Update/Delete/Restore operations.
 * - Depends on WorkbookDataAccessService and an injected ChangeLogService implementation.
 * - Does not provide an atomic transaction; pending states must be surfaced for recovery.
 */
"use strict";

const DataOperationCoordinator = (function () {

    /**
     * Creates a standardized coordination error.
     * @param {string} code - Stable error code.
     * @param {string} message - User-readable error message.
     * @returns {Error} Coordination error.
     */
    function createError(code, message) {
        const error = new Error(message);
        error.code = code;
        return error;
    }

    /**
     * Creates a GUID for ChangeLog row identity and operation correlation.
     * @returns {string} GUID string.
     */
    function createGuid() {
        if (typeof crypto !== "undefined" && typeof crypto.randomUUID === "function") {
            return crypto.randomUUID();
        }
        return "xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx".replace(/[xy]/g, function (character) {
            const random = Math.random() * 16 | 0;
            const value = character === "x" ? random : (random & 0x3 | 0x8);
            return value.toString(16);
        });
    }

    /**
     * Builds one ChangeLog row for a single changed field.
     * @param {Object} request - Original operation request and actor metadata.
     * @param {Object} change - Field-level old/new values.
     * @param {string} operationId - Correlation identifier for the parent operation.
     * @returns {Object} ChangeLog row using the existing 14-column contract.
     */
    function buildChangeEntry(request, change, operationId) {
        const actor = request.actor || {};
        const environment = request.environment || {};
        return {
            ChangeId: createGuid(),
            ChangeDateTime: new Date().toISOString(),
            Actor: actor.name || "اعلام‌نشده",
            ActorType: "Declared",
            EntityType: request.entityType,
            EntityId: String(request.entityId),
            Operation: request.operation,
            FieldName: change.fieldName,
            OldValue: change.oldValue === null || change.oldValue === undefined ? "" : String(change.oldValue),
            NewValue: change.newValue === null || change.newValue === undefined ? "" : String(change.newValue),
            Platform: environment.platform || "",
            BrowserInfo: environment.browserInfo || "",
            OfficeVersion: environment.officeVersion || "",
            Source: request.source || "PerformanceReportingAddIn"
        };
    }

    /**
     * Resolves the verification key for a write operation.
     * @param {Object} request - Original operation request.
     * @param {Object} writeResult - Result returned by WorkbookDataAccessService.
     * @returns {Object} Technical record key.
     */
    function resolveKey(request, writeResult) {
        if (request.key) return request.key;
        if (writeResult && writeResult.key) return writeResult.key;
        throw createError("OPERATION_KEY_REQUIRED", "کلید فنی رکورد برای تأیید عملیات مشخص نشده است.");
    }

    /**
     * Executes a write, verifies workbook values, then requires ChangeLog append and verification.
     * @param {Excel.RequestContext} context - Office.js request context.
     * @param {Object} request - Operation, entity, table, key, values, and actor metadata.
     * @param {Object} dependencies - Must contain changeLogService with appendEntries and verifyEntries.
     * @returns {Promise<Object>} Final operation status; success is true only after both verifications.
     */
    async function execute(context, request, dependencies) {
        const services = dependencies || {};
        const changeLogService = services.changeLogService;
        if (!changeLogService || typeof changeLogService.ensureSchema !== "function" ||
            typeof changeLogService.appendEntries !== "function" ||
            typeof changeLogService.verifyEntries !== "function") {
            throw createError("CHANGELOG_SERVICE_NOT_AVAILABLE", "سرویس ثبت و تأیید ChangeLog در دسترس نیست.");
        }
        if (!request || !request.tableName || !request.entityType || request.entityId === undefined) {
            throw createError("INVALID_OPERATION_REQUEST", "اطلاعات پایه عملیات برای هماهنگ‌سازی کامل نیست.");
        }

        const operationId = createGuid();
        let writeResult;
        let expectedValues;

        try {
            if (request.operation === "Create") {
                const createOptions = Object.assign(
                    {},
                    request.writeOptions || {},
                    { writeMode: "System", systemOperation: "Create" }
                );
                if (request.key) createOptions.key = request.key;
                writeResult = await WorkbookDataAccessService.createRecord(
                    context, request.tableName, request.record, createOptions
                );
                expectedValues = request.record;
            } else if (request.operation === "Update") {
                writeResult = await WorkbookDataAccessService.updateRecord(
                    context, request.tableName, request.key, request.changes, request.writeOptions || {}
                );
                expectedValues = request.changes;
            } else if (request.operation === "SetFieldValue" ||
                request.operation === "Delete" || request.operation === "Restore") {
                const fieldName = request.fieldName || "IsDeleted";
                const fieldValue = request.operation === "Delete" ? true :
                    request.operation === "Restore" ? false : request.value;
                const fieldWriteOptions = Object.assign({}, request.writeOptions || {});
                if (request.operation === "Delete") {
                    fieldWriteOptions.writeMode = "System";
                    fieldWriteOptions.systemOperation = "SoftDelete";
                } else if (request.operation === "Restore") {
                    fieldWriteOptions.writeMode = "System";
                    fieldWriteOptions.systemOperation = "Restore";
                }
                writeResult = await WorkbookDataAccessService.setFieldValue(
                    context, request.tableName, request.key, fieldName,
                    fieldValue, fieldWriteOptions
                );
                expectedValues = {};
                expectedValues[fieldName] = fieldValue;
            } else {
                throw createError("UNSUPPORTED_OPERATION", "نوع عملیات برای هماهنگ‌سازی پشتیبانی نمی‌شود.");
            }
        } catch (error) {
            return {
                success: false,
                operationId: operationId,
                status: "DataWriteFailed",
                dataWrite: { status: "Failed", errorCode: error.code || "WRITE_FAILED", message: error.message },
                changeLog: { status: "NotStarted", recordCount: 0 },
                errors: [{ code: error.code || "WRITE_FAILED", message: error.message }]
            };
        }

        let key;
        let verification;
        try {
            key = resolveKey(request, writeResult);
            verification = await WorkbookDataAccessService.verifyRecord(
                context, request.tableName, key, expectedValues
            );
        } catch (error) {
            return {
                success: false,
                operationId: operationId,
                status: "DataWriteNotConfirmed",
                dataWrite: { status: "Pending", errorCode: error.code || "WRITE_VERIFICATION_FAILED", message: error.message },
                changeLog: { status: "NotStarted", recordCount: 0 },
                errors: [{ code: error.code || "WRITE_VERIFICATION_FAILED", message: error.message }]
            };
        }
        if (!verification.verified) {
            return {
                success: false,
                operationId: operationId,
                status: "DataWriteNotConfirmed",
                dataWrite: { status: "Failed", verification: verification },
                changeLog: { status: "NotStarted", recordCount: 0 },
                errors: [{ code: "WRITE_NOT_CONFIRMED", message: "تغییر داده در Workbook تأیید نشد." }]
            };
        }

        try {
            await changeLogService.ensureSchema(context);
        } catch (error) {
            return {
                success: false,
                operationId: operationId,
                status: "DataApplied_LogPending",
                dataWrite: { status: "Verified" },
                changeLog: { status: "SchemaFailed", recordCount: 0 },
                errors: [{ code: error.code || "CHANGELOG_SCHEMA_FAILED", message: error.message }]
            };
        }

        const changes = writeResult.changes || [];
        if (changes.length === 0) {
            const isStateTransition = request.operation === "Delete" || request.operation === "Restore";
            const message = isStateTransition
                ? "عملیات حذف یا بازگردانی مقدار جدیدی در Workbook ایجاد نکرد؛ موفقیت عملیات تأیید نشد."
                : "هیچ مقدار جدیدی برای ثبت وجود نداشت.";
            return {
                success: !isStateTransition,
                operationId: operationId,
                status: isStateTransition ? "DataWriteNotChanged" : "NoChange",
                dataWrite: { status: isStateTransition ? "NotChanged" : "Verified" },
                changeLog: { status: "NotRequired", recordCount: 0 },
                warnings: isStateTransition ? [] : [message],
                errors: isStateTransition ? [{ code: "EXPECTED_STATE_TRANSITION_MISSING", message: message }] : []
            };
        }

        const entries = changes.map(function (change) {
            return buildChangeEntry(request, change, operationId);
        });
        const changeIds = entries.map(function (entry) { return entry.ChangeId; });

        try {
            await changeLogService.appendEntries(context, entries);
        } catch (error) {
            return {
                success: false,
                operationId: operationId,
                status: "DataApplied_LogPending",
                dataWrite: { status: "Verified" },
                changeLog: { status: "Failed", recordCount: 0, pendingChangeIds: changeIds },
                errors: [{ code: error.code || "CHANGELOG_APPEND_FAILED", message: error.message }]
            };
        }

        const logVerification = await changeLogService.verifyEntries(context, changeIds);
        if (!logVerification || logVerification.verified !== true) {
            return {
                success: false,
                operationId: operationId,
                status: "DataApplied_LogPending",
                dataWrite: { status: "Verified" },
                changeLog: {
                    status: "Failed",
                    recordCount: logVerification && logVerification.recordCount || 0,
                    pendingChangeIds: changeIds
                },
                errors: [{ code: "CHANGELOG_NOT_CONFIRMED", message: "ثبت کامل ChangeLog تأیید نشد." }]
            };
        }

        return {
            success: true,
            operationId: operationId,
            status: "Verified",
            dataWrite: { status: "Verified" },
            changeLog: { status: "Verified", recordCount: entries.length },
            warnings: [],
            errors: []
        };
    }

    return {
        execute: execute
    };

})();
