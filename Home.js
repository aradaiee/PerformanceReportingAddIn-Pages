"use strict";

const workbookNameElement =
    document.getElementById("workbook-name");

const worksheetNameElement =
    document.getElementById("worksheet-name");

const selectedRangeElement =
    document.getElementById("selected-range");

const statusElement =
    document.getElementById("status");

const schemaStatusElement =
    document.getElementById("schema-status");

const dataStatusElement =
    document.getElementById("data-status");

const validationStatusElement =
    document.getElementById("validation-status");

const validationModeSelect =
    document.getElementById("validation-mode");

const refreshButton =
    document.getElementById("refresh-button");

let officeReady = false;
let dialogReference = null;
let activeViewName = "dashboard";
let activeSubViewName = null;
const dialogMode = new URLSearchParams(window.location.search).get("mode");
const isDialogMode = dialogMode === "dialog";
const isConfirmDialogMode = dialogMode === "confirm";
const dialogToggleButton = document.getElementById("dialog-toggle-button");

if (isDialogMode) {
    document.body.classList.add("dialog-mode");
    dialogToggleButton.innerHTML = '<span aria-hidden="true">↩</span> بازگشت به Task Pane';
}

// آماده‌سازی افزونه پس از بارگذاری Office.js
Office.onReady(function (info) {

    if (isConfirmDialogMode) {
        initializeConfirmDialogRuntime();
        return;
    }

    if (isDialogMode) {
        initializeDialogRuntime();
        return;
    }

    if (info.host !== Office.HostType.Excel) {
        showStatus("این افزونه باید در Excel اجرا شود.", true);
        return;
    }

    officeReady = true;
    refreshButton.disabled = false;
    validationModeSelect.disabled = false;

    showStatus(
        "ارتباط با Excel برقرار شد. آماده دریافت اطلاعات هستیم.",
        false
    );

    refreshExcelInfo();
});

// دریافت اطلاعات محیط Excel و اعتبارسنجی ساختار Workbook
async function refreshExcelInfo() {

    if (isDialogMode) {
        sendDialogMessage({ messageType: "refreshWorkbook" });
        return;
    }

    if (!officeReady) {
        return;
    }

    refreshButton.disabled = true;
    validationModeSelect.disabled = true;

    showStatus("در حال دریافت اطلاعات و کنترل ساختار Workbook...", false);
    showSchemaStatus("در حال بررسی HeaderRegistry و جداول اصلی...");
    sendDialogSnapshot();

    try {

        await Excel.run(async function (context) {

            const workbook = context.workbook;

            const worksheet =
                workbook.worksheets.getActiveWorksheet();

            const selectedRange =
                workbook.getSelectedRange();

            workbook.load("name");
            worksheet.load("name");
            selectedRange.load("address");

            await context.sync();

            if (
                !Office.context.requirements.isSetSupported(
                    "ExcelApi",
                    "1.7"
                )
            ) {
                throw new Error(
                    "نسخه Excel از قابلیت‌های موردنیاز افزونه پشتیبانی نمی‌کند."
                );
            }

            workbookNameElement.textContent = workbook.name;
            worksheetNameElement.textContent = worksheet.name;
            selectedRangeElement.textContent = selectedRange.address;

            const schemaResult =
                await WorkbookSchemaService.validate(context);

            renderSchemaResult(schemaResult);

            if (schemaResult.isValid) {
                showDataStatus("در حال خواندن جدول اقدامات...");

                const actionData =
                    await WorkbookDataAccessService.readTable(
                        context,
                        "Table_action"
                    );

                const strategyData =
                    await WorkbookDataAccessService.readTable(
                        context,
                        "Table_strategies"
                    );

                const objectiveData =
                    await WorkbookDataAccessService.readTable(
                        context,
                        "Table_objectives"
                    );

                const dependencyData =
                    await WorkbookDataAccessService.readTable(
                        context,
                        "Table_ActionDependencies"
                    );

                const referenceLists =
                    await ReferenceDataAccessService.readLists(context);

                showDataStatus(
                    "خواندن اطلاعات جدول اقدامات با موفقیت انجام شد. تعداد رکوردهای غیرخالی: " +
                    actionData.rowCount +
                    " | تعداد فیلدهای نگاشت‌شده: " +
                    actionData.columns.length
                );

                const selectedMode = validationModeSelect.value === ValidationEngine.modes.FINAL_REGISTRATION
                    ? ValidationEngine.modes.FINAL_REGISTRATION
                    : ValidationEngine.modes.IN_PROGRESS;

                const validationResult =
                    ValidationEngine.createResult(selectedMode);

                const validationData = {
                    actions: actionData.records,
                    strategies: strategyData.records,
                    objectives: objectiveData.records,
                    dependencies: dependencyData.records
                };

                const definitions = {
                    Table_action: actionData.columns,
                    Table_strategies: strategyData.columns,
                    Table_objectives: objectiveData.columns,
                    Table_ActionDependencies: dependencyData.columns
                };

                ActiveRecordScope.validateStatuses(validationData, validationResult);

                IdentityValidator.validate({
                    actions: actionData.records,
                    strategies: strategyData.records,
                    objectives: objectiveData.records
                }, validationResult);

                RequiredFieldsValidator.validate(validationData, validationResult);
                DataTypeValidator.validate(validationData, definitions, validationResult);
                ReferenceValidator.validate(validationData, referenceLists, validationResult);
                DateValidator.validate(validationData, validationResult);
                CalculationValidator.validate(validationData, validationResult);
                RelationshipValidator.validate(validationData, definitions, validationResult);
                DependencyValidator.validate(validationData, validationResult);

                const columnDefinitions = []
                    .concat(actionData.columns.map(function (column) {
                        return { tableName: "Table_action", columnName: column.columnName, excelHeader: column.excelHeader };
                    }))
                    .concat(strategyData.columns.map(function (column) {
                        return { tableName: "Table_strategies", columnName: column.columnName, excelHeader: column.excelHeader };
                    }))
                    .concat(objectiveData.columns.map(function (column) {
                        return { tableName: "Table_objectives", columnName: column.columnName, excelHeader: column.excelHeader };
                    }))
                    .concat(dependencyData.columns.map(function (column) {
                        return { tableName: "Table_ActionDependencies", columnName: column.columnName, excelHeader: column.excelHeader };
                    }));

                validationResult.errors.concat(validationResult.warnings).forEach(function (issue) {
                    const definition = columnDefinitions.find(function (column) {
                        return column.tableName === issue.tableName &&
                            column.columnName === issue.columnName;
                    });
                    if (definition) {
                        issue.excelHeader = definition.excelHeader;
                    }
                });

                ValidationEngine.finalizeResult(validationResult);
                renderValidationResult(validationResult);
            } else {
                showDataStatus(
                    "به دلیل نامعتبر بودن ساختار Workbook، خواندن داده‌ها انجام نشد.",
                    true
                );
            }
        });

        // وضعیت اتصال در سربرگ به‌روزرسانی می‌شود؛ پیام پایان دریافت در صفحه اصلی نمایش داده نمی‌شود.
        showStatus("ارتباط با Excel برقرار شد", false);

    } catch (error) {

        showSchemaStatus("کنترل ساختار یا عملیات وابسته انجام نشد: " + error.message, true);
        showDataStatus("خواندن داده‌ها ناموفق بود: " + error.message, true);

        showStatus(
            "خطا در دریافت اطلاعات: " + error.message,
            true
        );

        console.error(error);

    } finally {

        refreshButton.disabled = false;
        validationModeSelect.disabled = false;
        sendDialogSnapshot();

    }
}

// نمایش نتیجه اعتبارسنجی داده‌ها و مقادیر مرجع
function renderValidationResult(result) {

    const errorCount = result.errors.length;
    const warningCount = result.warnings.length;
    const lines = [];

    lines.push("حالت اعتبارسنجی: " + result.validationMode);
    lines.push("خطاها: " + errorCount + " | هشدارها: " + warningCount);

    if (result.canFinalize === null || result.canFinalize === undefined) {
        lines.push("وضعیت ثبت نهایی: هنوز ارزیابی نشده است.");
    } else {
        lines.push("امکان ثبت نهایی: " + (result.canFinalize ? "بله" : "خیر"));
    }

    const allIssues = result.errors.concat(result.warnings);
    const summary = new Map();

    allIssues.forEach(function (issue) {
        const key = issue.severity + "|" + issue.ruleCode + "|" + issue.message;
        if (!summary.has(key)) {
            summary.set(key, {
                severity: issue.severity,
                ruleCode: issue.ruleCode,
                message: issue.message,
                count: 0
            });
        }
        summary.get(key).count += 1;
    });

    if (summary.size > 0) {
        lines.push("");
        lines.push("خلاصه بر اساس قاعده:");
        Array.from(summary.values()).forEach(function (item) {
            const label = item.severity === "Error" ? "خطا" : "هشدار";
            lines.push("- [" + label + "] " + item.ruleCode + " | " + item.count + " مورد | " + item.message);
        });
    }

    if (allIssues.length > 0) {
        lines.push("");
        lines.push("جزئیات موارد:");
    }

    allIssues.slice(0, 20).forEach(function (issue, index) {
        const label = issue.severity === "Error" ? "خطا" : "هشدار";
        const recordReference = issue.recordCode || issue.recordId || "شناسه نامشخص";
        lines.push((index + 1) + ". [" + label + "] " + issue.ruleCode +
            " | " + recordReference + " — " + issue.message);
    });

    if (allIssues.length > 20) {
        lines.push("نمایش جزئیات محدود به ۲۰ مورد نخست است.");
    }

    validationStatusElement.textContent = lines.join("\n");
    validationStatusElement.classList.toggle("error", errorCount > 0);
    validationStatusElement.classList.toggle("warning", errorCount === 0 && warningCount > 0);
}

// نمایش نتیجه اعتبارسنجی ساختار
function renderSchemaResult(result) {

    if (result.isValid) {
        showSchemaStatus(
            "ساختار معتبر است. " +
            result.registryRecordCount +
            " فیلد در HeaderRegistry و " +
            result.validatedTableCount +
            " جدول اصلی با موفقیت کنترل شدند.",
            false
        );

        return;
    }

    const issueLines = result.issues.map(function (issue, index) {
        return (index + 1) + ". " + issue.message;
    });

    showSchemaStatus(
        "خطای ساختاری شناسایی شد. عملیات وابسته نباید ادامه یابد.\n" +
        issueLines.join("\n"),
        true
    );
}

// نمایش وضعیت دسترسی به داده‌ها
function showDataStatus(message, isError) {

    dataStatusElement.textContent = message;

    dataStatusElement.classList.toggle(
        "error",
        Boolean(isError)
    );
}

// نمایش پیام وضعیت عمومی
function showStatus(message, isError) {

    statusElement.textContent = message;
    statusElement.classList.toggle("error", Boolean(isError));

    const connectionIndicator = document.getElementById("connection-indicator");
    const connectionLabel = document.getElementById("connection-label");
    const validationPageStatus = document.getElementById("validation-page-status");

    if (connectionIndicator && connectionLabel) {
        connectionIndicator.classList.toggle("error", Boolean(isError));
        connectionIndicator.classList.toggle("ready", !isError && /ارتباط با Excel برقرار شد|به پایان رسید/.test(message));
        connectionLabel.textContent = isError ? "خطا در اتصال یا دریافت اطلاعات" :
            (/ارتباط با Excel برقرار شد/.test(message) ? "متصل به Excel" : message);
    }

    if (validationPageStatus) {
        validationPageStatus.textContent = message;
        validationPageStatus.classList.toggle("error", Boolean(isError));
    }

    sendDialogSnapshot();
}

// نمایش نتیجه کنترل ساختار
function showSchemaStatus(message, isError) {

    schemaStatusElement.textContent = message;

    schemaStatusElement.classList.toggle(
        "error",
        Boolean(isError)
    );
}

// اتصال دکمه به عملیات دریافت اطلاعات
refreshButton.addEventListener(
    "click",
    refreshExcelInfo
);

// اجرای مجدد اعتبارسنجی پس از تغییر حالت
validationModeSelect.addEventListener(
    "change",
    function () {
        if (isDialogMode) {
            sendDialogMessage({
                messageType: "setValidationMode",
                validationMode: validationModeSelect.value
            });
            return;
        }
        refreshExcelInfo();
    }
);


// ارتباط بین پنجره اصلی افزونه و نمای گسترده Dialog
function initializeDialogRuntime() {
    refreshButton.disabled = true;
    validationModeSelect.disabled = true;

    Office.context.ui.addHandlerAsync(
        Office.EventType.DialogParentMessageReceived,
        handleDialogParentMessage,
        function (result) {
            if (result.status !== Office.AsyncResultStatus.Succeeded) {
                showStatus("برقراری ارتباط با پنجره اصلی افزونه ناموفق بود.", true);
                return;
            }
            sendDialogMessage({ messageType: "dialogReady" });
        }
    );

    dialogToggleButton.addEventListener("click", function () {
        sendDialogMessage({ messageType: "closeDialog" });
    });

    showStatus("نمای گسترده آماده است؛ در حال دریافت وضعیت از پنجره اصلی...", false);
}

function sendDialogMessage(message) {
    if (!isDialogMode) {
        return;
    }
    try {
        Office.context.ui.messageParent(JSON.stringify(message));
    } catch (error) {
        console.error("Dialog message failed:", error);
    }
}

function handleDialogParentMessage(event) {
    let message;
    try {
        message = JSON.parse(event.message);
    } catch (error) {
        return;
    }

    if (message.messageType !== "workbookSnapshot") {
        return;
    }

    setText("workbook-name", message.workbookName);
    setText("worksheet-name", message.worksheetName);
    setText("selected-range", message.selectedRange);
    setText("status", message.status);
    setText("schema-status", message.schemaStatus);
    setText("data-status", message.dataStatus);
    setText("validation-status", message.validationStatus);
    setText("validation-page-status", message.validationPageStatus || message.status);
    setText("connection-label", message.connectionLabel || "وضعیت دریافت شد");

    const connectionIndicator = document.getElementById("connection-indicator");
    if (connectionIndicator) {
        connectionIndicator.classList.toggle("ready", Boolean(message.connected));
        connectionIndicator.classList.toggle("error", Boolean(message.hasError));
    }

    if (message.validationMode) {
        validationModeSelect.value = message.validationMode;
    }
    refreshButton.disabled = Boolean(message.busy);
    validationModeSelect.disabled = Boolean(message.busy);
    const validationRefreshButton = document.getElementById("validation-refresh-button");
    if (validationRefreshButton) {
        validationRefreshButton.disabled = Boolean(message.busy);
    }

    if (message.workspaceState) {
        const state = message.workspaceState;
        const objectiveSearch = document.getElementById("objective-search");
        const objectiveFilter = document.getElementById("objective-status-filter");
        const strategySearch = document.getElementById("strategy-search");
        const strategyFilter = document.getElementById("strategy-status-filter");
        if (objectiveSearch) objectiveSearch.value = state.objectiveSearch || "";
        if (objectiveFilter) objectiveFilter.value = state.objectiveFilter || "active";
        if (strategySearch) strategySearch.value = state.strategySearch || "";
        if (strategyFilter) strategyFilter.value = state.strategyFilter || "active";
    }

    if (message.activeView && typeof window.applyNavigationState === "function") {
        window.applyNavigationState(message.activeView, message.activeSubView || null);
    }
}

function setText(elementId, value) {
    const element = document.getElementById(elementId);
    if (element && value !== undefined && value !== null) {
        element.textContent = value;
    }
}

function sendDialogSnapshot() {
    if (isDialogMode || !dialogReference) {
        return;
    }

    const connectionIndicator = document.getElementById("connection-indicator");
    const connectionLabel = document.getElementById("connection-label");
    const validationPageStatus = document.getElementById("validation-page-status");
    const validationRefreshButton = document.getElementById("validation-refresh-button");
    const hasError = Boolean(statusElement && statusElement.classList.contains("error"));

    const snapshot = {
        messageType: "workbookSnapshot",
        workbookName: workbookNameElement.textContent,
        worksheetName: worksheetNameElement.textContent,
        selectedRange: selectedRangeElement.textContent,
        status: statusElement.textContent,
        schemaStatus: schemaStatusElement.textContent,
        dataStatus: dataStatusElement.textContent,
        validationStatus: validationStatusElement.textContent,
        validationPageStatus: validationPageStatus ? validationPageStatus.textContent : "",
        connectionLabel: connectionLabel ? connectionLabel.textContent : "",
        connected: Boolean(connectionIndicator && connectionIndicator.classList.contains("ready")),
        hasError: hasError,
        busy: Boolean(refreshButton.disabled),
        validationMode: validationModeSelect.value,
        activeView: activeViewName,
        activeSubView: activeSubViewName,
        workspaceState: {
            objectiveSearch: (document.getElementById("objective-search") || {}).value || "",
            objectiveFilter: (document.getElementById("objective-status-filter") || {}).value || "active",
            strategySearch: (document.getElementById("strategy-search") || {}).value || "",
            strategyFilter: (document.getElementById("strategy-status-filter") || {}).value || "active"
        }
    };

    try {
        dialogReference.messageChild(JSON.stringify(snapshot));
    } catch (error) {
        console.warn("Unable to send workbook snapshot to dialog:", error);
    }
}

function handleDialogMessage(event) {
    let message;
    try {
        message = JSON.parse(event.message);
    } catch (error) {
        return;
    }

    if (!message || typeof message.messageType !== "string") {
        return;
    }

    if (message.messageType === "dialogReady") {
        sendDialogSnapshot();
    } else if (message.messageType === "refreshWorkbook") {
        refreshExcelInfo();
    } else if (message.messageType === "activeViewChanged") {
        if (typeof window.applyNavigationState === "function") {
            window.applyNavigationState(message.activeView || "dashboard", message.activeSubView || null);
        }
    } else if (message.messageType === "setValidationMode") {
        if (message.validationMode === ValidationEngine.modes.FINAL_REGISTRATION) {
            validationModeSelect.value = ValidationEngine.modes.FINAL_REGISTRATION;
        } else {
            validationModeSelect.value = ValidationEngine.modes.IN_PROGRESS;
        }
        refreshExcelInfo();
    } else if (message.messageType === "objectiveOperation") {
        if (typeof window.handleObjectiveOperationFromDialog === "function") {
            window.handleObjectiveOperationFromDialog(message);
        }
    } else if (message.messageType === "strategyOperation") {
        if (typeof window.handleStrategyOperationFromDialog === "function") {
            window.handleStrategyOperationFromDialog(message);
        }
    } else if (message.messageType === "closeDialog") {
        if (dialogReference) {
            dialogReference.close();
            dialogReference = null;
        }
    }
}

function openExpandedDialog() {
    if (isDialogMode || !officeReady || dialogReference) {
        return;
    }

    if (!Office.context.requirements.isSetSupported("DialogApi", "1.2")) {
        showStatus("نسخه Excel از قابلیت‌های Dialog API موردنیاز برای ارتباط دوطرفه پشتیبانی نمی‌کند.", true);
        return;
    }

    const dialogUrl = new URL(window.location.href);
    dialogUrl.searchParams.set("mode", "dialog");

    Office.context.ui.displayDialogAsync(
        dialogUrl.toString(),
        { height: 99, width: 99, displayInIframe: true },
        function (result) {
            if (result.status !== Office.AsyncResultStatus.Succeeded) {
                showStatus("بازکردن نمای گسترده ناموفق بود: " + result.error.message, true);
                return;
            }

            dialogReference = result.value;
            dialogReference.addEventHandler(
                Office.EventType.DialogMessageReceived,
                handleDialogMessage
            );
            dialogReference.addEventHandler(
                Office.EventType.DialogEventReceived,
                function () {
                    dialogReference = null;
                }
            );
            sendDialogSnapshot();
        }
    );
}



// نمایش تأیید با همان سازوکار نمای گسترده: Dialog API درون iframe و بدون پنجره مرورگر.
function createConfirmMarkup(message, title, confirmLabel, onFinish) {
    // نوار تأیید شناور در پایین محدوده قابل مشاهده برنامه
    const existingBar = document.querySelector(".app-confirm-floating-bar");
    if (existingBar) existingBar.remove();

    const bar = document.createElement("section");
    bar.className = "app-confirm-floating-bar";
    bar.setAttribute("role", "alertdialog");
    bar.setAttribute("aria-modal", "false");
    bar.setAttribute("aria-labelledby", "app-confirm-title");
    bar.setAttribute("aria-describedby", "app-confirm-message");

    const content = document.createElement("div");
    content.className = "app-confirm-content";

    const heading = document.createElement("h3");
    heading.id = "app-confirm-title";
    heading.textContent = title || "تأیید عملیات";

    const body = document.createElement("p");
    body.id = "app-confirm-message";
    body.textContent = message;

    const actions = document.createElement("div");
    actions.className = "app-confirm-actions";

    const cancelButton = document.createElement("button");
    cancelButton.type = "button";
    cancelButton.className = "button button-secondary";
    cancelButton.textContent = "انصراف";

    const confirmButton = document.createElement("button");
    confirmButton.type = "button";
    confirmButton.className = "button button-danger";
    confirmButton.textContent = confirmLabel || "تأیید";

    actions.appendChild(cancelButton);
    actions.appendChild(confirmButton);
    content.appendChild(heading);
    content.appendChild(body);
    bar.appendChild(content);
    bar.appendChild(actions);
    document.body.appendChild(bar);

    let settled = false;
    function finish(value) {
        if (settled) return;
        settled = true;
        document.removeEventListener("keydown", onKeyDown, true);
        bar.remove();
        onFinish(Boolean(value));
    }
    function onKeyDown(event) {
        if (event.key === "Escape") {
            event.preventDefault();
            finish(false);
        } else if (event.key === "Enter" && document.activeElement === confirmButton) {
            event.preventDefault();
            finish(true);
        }
    }

    cancelButton.addEventListener("click", function () { finish(false); });
    confirmButton.addEventListener("click", function () { finish(true); });
    document.addEventListener("keydown", onKeyDown, true);
    confirmButton.focus();
}

function initializeConfirmDialogRuntime() {
    document.body.classList.add("confirm-dialog-mode");
    const params = new URLSearchParams(window.location.search);
    const message = params.get("message") || "آیا از انجام این عملیات اطمینان دارید؟";
    const title = params.get("title") || "تأیید عملیات";
    const confirmLabel = params.get("confirmLabel") || "تأیید";

    Office.context.ui.addHandlerAsync(
        Office.EventType.DialogParentMessageReceived,
        function (event) {
            let parentMessage;
            try { parentMessage = JSON.parse(event.message); } catch (error) { return; }
            if (parentMessage.messageType === "confirmClose") {
                try { Office.context.ui.messageParent(JSON.stringify({ messageType: "confirmResult", confirmed: false })); } catch (error) { }
                return;
            }
        },
        function (result) {
            if (result.status !== Office.AsyncResultStatus.Succeeded) return;
            createConfirmMarkup(message, title, confirmLabel, function (confirmed) {
                try {
                    Office.context.ui.messageParent(JSON.stringify({ messageType: "confirmResult", confirmed: confirmed }));
                } catch (error) {
                    console.error("ارسال نتیجه تأیید ناموفق بود:", error);
                }
            });
        }
    );
}

function showAppConfirm(message, title, confirmLabel) {
    return new Promise(function (resolve) {
        // تأیید در نوار شناور ثابت انجام می‌شود؛ بدون Office Dialog API و بدون پوشاندن صفحه.
        createConfirmMarkup(message, title, confirmLabel, resolve);
    });
}

// UI-01: مدیریت اهداف استراتژیک
(function initializeObjectivesManagement() {
    const workspace = document.getElementById("objectives-workspace");
    if (!workspace) return;
    const tableBody = document.getElementById("objectives-table-body");
    const message = document.getElementById("objectives-message");
    const form = document.getElementById("objective-form");
    const titleInput = document.getElementById("objective-title");
    const shortInput = document.getElementById("objective-short-title");
    const codeInput = document.getElementById("objective-original-code");
    const formError = document.getElementById("objective-form-error");
    const saveButton = document.getElementById("objective-save-button");
    let objectives = [];
    let busy = false;

    function normalize(value) { return String(value || "").replace(/\s+/g, " ").trim(); }
    function escapeHtml(value) {
        return String(value === null || value === undefined ? "" : value).replace(/[&<>"']/g, function (c) {
            return ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", "\"": "&quot;", "'": "&#39;" })[c];
        });
    }
    function setMessage(text, kind) {
        message.textContent = text;
        message.className = "inline-message" + (kind ? " " + kind : "");
    }
    async function executeObjectiveOperation(operation, payload) {
        const result = await Excel.run(function (context) {
            if (operation === "read") return ObjectivesDataAccessService.read(context);
            if (operation === "create") return ObjectivesDataAccessService.create(context, payload);
            if (operation === "update") return ObjectivesDataAccessService.update(context, payload);
            if (operation === "delete") return ObjectivesDataAccessService.softDelete(context, payload.code);
            if (operation === "restore") return ObjectivesDataAccessService.restore(context, payload.code);
            throw new Error("عملیات اهداف شناخته‌شده نیست.");
        });

        // قالب‌بندی در Excel.run جداگانه انجام می‌شود؛ خطای آن نباید ثبت موفق را ناموفق جلوه دهد.
        if (operation === "create") {
            try {
                await Excel.run(function (context) {
                    return ObjectivesDataAccessService.clearLastRowFill(context);
                });
            } catch (formatError) {
                result.warning = "هدف ثبت شد، اما پاک‌سازی رنگ زمینه ردیف جدید انجام نشد.";
            }
        }
        return result;
    }

    function runObjectiveOperation(operation, payload) {
        if (isDialogMode) {
            return new Promise(function (resolve, reject) {
                const requestId = "obj-" + Date.now() + "-" + Math.random().toString(16).slice(2);
                const handler = function (event) {
                    let response;
                    try { response = JSON.parse(event.message); } catch (e) { return; }
                    if (response.messageType !== "objectiveOperationResult" || response.requestId !== requestId) return;
                    Office.context.ui.removeHandlerAsync(Office.EventType.DialogParentMessageReceived, { handler: handler });
                    if (response.success) resolve(response.result); else reject(new Error(response.error || "عملیات ناموفق بود."));
                };
                Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, handler, function (result) {
                    if (result.status !== Office.AsyncResultStatus.Succeeded) { reject(new Error("ارتباط با پنجره اصلی برقرار نشد.")); return; }
                    sendDialogMessage({ messageType: "objectiveOperation", requestId: requestId, operation: operation, payload: payload || {} });
                });
            });
        }
        return executeObjectiveOperation(operation, payload || {});
    }
    function render() {
        const filter = document.getElementById("objective-status-filter").value;
        const query = normalize(document.getElementById("objective-search").value).toLocaleLowerCase();
        const visible = objectives.filter(function (item) {
            if (filter === "active" && item.isDeleted) return false;
            if (filter === "deleted" && !item.isDeleted) return false;
            const haystack = (item.objectiveCode + " " + item.objectiveTitle + " " + item.objectiveShortTitle).toLocaleLowerCase();
            return !query || haystack.indexOf(query) >= 0;
        });
        if (!visible.length) {
            tableBody.innerHTML = '<tr><td colspan="6" class="table-empty">رکوردی مطابق فیلتر انتخاب‌شده وجود ندارد.</td></tr>';
            return;
        }
        tableBody.innerHTML = visible.map(function (item) {
            const status = item.isDeleted ? '<span class="record-status deleted">حذف‌شده</span>' : '<span class="record-status">فعال</span>';
            let actions = item.isDeleted
                ? '<button class="row-action" type="button" data-objective-restore="' + escapeHtml(item.objectiveCode) + '">بازگردانی</button>'
                : '<button class="row-action" type="button" data-objective-edit="' + escapeHtml(item.objectiveCode) + '">ویرایش</button>' +
                  '<button class="row-action danger" type="button" data-objective-delete="' + escapeHtml(item.objectiveCode) + '">حذف</button>';
            return '<tr><td>' + escapeHtml(item.rowNumber) + '</td><td dir="ltr">' + escapeHtml(item.objectiveCode) + '</td><td>' + escapeHtml(item.objectiveTitle) + '</td><td>' + escapeHtml(item.objectiveShortTitle) + '</td><td>' + status + '</td><td>' + actions + '</td></tr>';
        }).join("");
    }
    async function refresh() {
        if (busy) return;
        busy = true;
        document.getElementById("objectives-refresh-button").disabled = true;
        document.getElementById("objective-create-button").disabled = true;
        setMessage("در حال خواندن اطلاعات اهداف از Workbook...", "");
        try {
            const result = await runObjectiveOperation("read");
            objectives = Array.isArray(result) ? result : (result.objectives || []);
            render();
            setMessage("تعداد اهداف: " + objectives.length + " | فعال: " + objectives.filter(function (x) { return !x.isDeleted; }).length + " | حذف‌شده: " + objectives.filter(function (x) { return x.isDeleted; }).length, "success");
        } catch (error) { setMessage("خواندن اهداف ناموفق بود: " + error.message, "error"); }
        finally {
            busy = false;
            document.getElementById("objectives-refresh-button").disabled = false;
            document.getElementById("objective-create-button").disabled = false;
        }
    }
    function openForm(item, readOnly) {
        readOnly = Boolean(readOnly);
        form.reset(); formError.hidden = true; codeInput.value = item ? item.objectiveCode : "";
        document.getElementById("objective-form-heading").textContent = item ? "ویرایش هدف" : "ثبت هدف جدید";
        document.getElementById("objective-code-preview").textContent = item ? item.objectiveCode : "کد پس از ذخیره به‌صورت خودکار تولید می‌شود";
        titleInput.value = item ? item.objectiveTitle : "";
        shortInput.value = item ? item.objectiveShortTitle : "";
        saveButton.textContent = item ? "ذخیره تغییرات" : "ذخیره هدف";
        form.hidden = false;
        form.scrollIntoView({ behavior: "smooth", block: "nearest" });
        titleInput.focus();
    }
    function closeForm() { form.hidden = true; formError.hidden = true; }

    document.getElementById("open-objectives-button").addEventListener("click", function () {
        // نمایش دو فضای کاری به‌صورت انحصاری؛ هنگام ورود به مدیریت اهداف،
        // فهرست راهبردها بسته می‌شود تا دو فضای مدیریتی هم‌زمان نمایش داده نشوند.
        const strategiesWorkspace = document.getElementById("strategies-workspace");
        if (strategiesWorkspace) strategiesWorkspace.hidden = true;

        workspace.hidden = false;
        if (typeof window.setActiveSubView === "function") window.setActiveSubView("objectives");
        refresh();
        workspace.scrollIntoView({ behavior: "smooth", block: "start" });
    });

    /** فضای کاری اهداف را در این پنجره بازیابی و در صورت درخواست داده‌ها را بازخوانی می‌کند.
     * @param {boolean} shouldRefresh آیا داده‌های Workbook دوباره خوانده شوند؟
     */
    window.restoreObjectivesWorkspace = function (shouldRefresh) {
        const strategiesWorkspace = document.getElementById("strategies-workspace");
        if (strategiesWorkspace) strategiesWorkspace.hidden = true;
        workspace.hidden = false;
        if (shouldRefresh !== false) refresh();
    };
    document.getElementById("objectives-refresh-button").addEventListener("click", refresh);
    document.getElementById("objective-create-button").addEventListener("click", function () { openForm(null); });
    document.getElementById("objective-cancel-button").addEventListener("click", closeForm);
    document.getElementById("objective-search").addEventListener("input", render);
    document.getElementById("objective-status-filter").addEventListener("change", render);
    tableBody.addEventListener("click", async function (event) {
        const edit = event.target.closest("[data-objective-edit]");
        const del = event.target.closest("[data-objective-delete]");
        const restore = event.target.closest("[data-objective-restore]");
        if (edit) {
            const item = objectives.find(function (x) { return x.objectiveCode === edit.getAttribute("data-objective-edit"); });
            if (item) openForm(item);
        } else if (restore) {
            const code = restore.getAttribute("data-objective-restore");
            const confirmed = await showAppConfirm(
                "هدف " + code + " به فهرست اهداف فعال بازگردانده شود؟",
                "تأیید بازگردانی هدف",
                "بازگردانی"
            );
            if (!confirmed || busy) return;
            busy = true;
            try {
                setMessage("در حال بازگردانی هدف...", "");
                await runObjectiveOperation("restore", { code: code });
                busy = false;
                await refresh();
                setMessage("هدف " + code + " با موفقیت بازگردانی شد.", "success");
            } catch (error) {
                setMessage("بازگردانی هدف ناموفق بود: " + error.message, "error");
            } finally {
                busy = false;
            }
        } else if (del) {
            const code = del.getAttribute("data-objective-delete");
            const confirmed = await showAppConfirm(
                "هدف " + code + " به‌صورت منطقی حذف شود؟ این عملیات ردیف را از Workbook پاک نمی‌کند.",
                "تأیید حذف هدف"
            );
            if (!confirmed) return;
            if (busy) return;
            busy = true;
            try {
                setMessage("در حال حذف منطقی هدف...", "");
                await runObjectiveOperation("delete", { code: code });
                busy = false;
                closeForm();
                await refresh();
                setMessage("هدف " + code + " با موفقیت حذف منطقی شد.", "success");
            } catch (error) {
                setMessage("حذف هدف ناموفق بود: " + error.message, "error");
            } finally {
                busy = false;
            }
        }
    });
    form.addEventListener("submit", async function (event) {
        event.preventDefault(); if (busy) return;
        const title = normalize(titleInput.value); const shortTitle = normalize(shortInput.value);
        if (!title || !shortTitle) {
            formError.textContent = !title ? "عنوان کامل هدف الزامی است." : "عنوان کوتاه الزامی است.";
            formError.hidden = false; return;
        }
        busy = true; saveButton.disabled = true;
        try {
            const code = codeInput.value;
            const result = await runObjectiveOperation(code ? "update" : "create", { code: code, title: title, shortTitle: shortTitle });
            closeForm();
            // آزادسازی قفل پیش از refresh؛ در غیر این صورت refresh به علت busy بودن بی‌درنگ برمی‌گشت.
            busy = false;
            await refresh();
            const successText = code
                ? "تغییرات هدف " + code + " ذخیره و فهرست به‌روز شد."
                : "هدف " + result.objectiveCode + " ایجاد شد.";
            setMessage(successText + (result.warning ? " " + result.warning : ""), result.warning ? "warning" : "success");
        } catch (error) {
            formError.textContent = error.message; formError.hidden = false;
        } finally { busy = false; saveButton.disabled = false; }
    });

    // Expose the operation handler to the host Task Pane when this UI runs in Dialog.
    window.handleObjectiveOperationFromDialog = async function (message) {
        try {
            const result = await executeObjectiveOperation(message.operation, message.payload || {});
            dialogReference && dialogReference.messageChild(JSON.stringify({ messageType: "objectiveOperationResult", requestId: message.requestId, success: true, result: result }));
        } catch (error) {
            dialogReference && dialogReference.messageChild(JSON.stringify({ messageType: "objectiveOperationResult", requestId: message.requestId, success: false, error: error.message }));
        }
    };
})();

// UI-02: مدیریت راهبردها و ارتباط چندبه‌چند با اهداف استراتژیک
(function initializeStrategiesManagement() {
    const workspace = document.getElementById("strategies-workspace");
    if (!workspace) return;

    const tableBody = document.getElementById("strategies-table-body");
    const message = document.getElementById("strategies-message");
    const form = document.getElementById("strategy-form");
    const titleInput = document.getElementById("strategy-title");
    const shortInput = document.getElementById("strategy-short-title");
    const codeInput = document.getElementById("strategy-original-code");
    const formError = document.getElementById("strategy-form-error");
    const saveButton = document.getElementById("strategy-save-button");
    const objectivesList = document.getElementById("strategy-objectives-list");
    const objectiveSearch = document.getElementById("strategy-objective-search");
    const selectedCount = document.getElementById("strategy-selected-count");

    let strategies = [];
    let objectives = [];
    let selectedObjectiveCodes = new Set();
    let busy = false;

    function normalize(value) { return String(value || "").replace(/\s+/g, " ").trim(); }
    function escapeHtml(value) {
        return String(value === null || value === undefined ? "" : value).replace(/[&<>"']/g, function (c) {
            return ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", "\"": "&quot;", "'": "&#39;" })[c];
        });
    }
    function setMessage(text, kind) {
        message.textContent = text;
        message.className = "inline-message" + (kind ? " " + kind : "");
    }
    async function executeStrategyOperation(operation, payload) {
        return Excel.run(function (context) {
            if (operation === "read") return StrategyDataAccessService.read(context);
            if (operation === "create") return StrategyDataAccessService.create(context, payload);
            if (operation === "update") return StrategyDataAccessService.update(context, payload);
            if (operation === "delete") return StrategyDataAccessService.softDelete(context, payload.code);
            if (operation === "restore") return StrategyDataAccessService.restore(context, payload.code);
            throw new Error("عملیات راهبردها شناخته‌شده نیست.");
        });
    }
    function runStrategyOperation(operation, payload) {
        if (isDialogMode) {
            return new Promise(function (resolve, reject) {
                const requestId = "str-" + Date.now() + "-" + Math.random().toString(16).slice(2);
                const handler = function (event) {
                    let response;
                    try { response = JSON.parse(event.message); } catch (e) { return; }
                    if (response.messageType !== "strategyOperationResult" || response.requestId !== requestId) return;
                    Office.context.ui.removeHandlerAsync(Office.EventType.DialogParentMessageReceived, { handler: handler });
                    if (response.success) resolve(response.result); else reject(new Error(response.error || "عملیات ناموفق بود."));
                };
                Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, handler, function (result) {
                    if (result.status !== Office.AsyncResultStatus.Succeeded) { reject(new Error("ارتباط با پنجره اصلی برقرار نشد.")); return; }
                    sendDialogMessage({ messageType: "strategyOperation", requestId: requestId, operation: operation, payload: payload || {} });
                });
            });
        }
        return executeStrategyOperation(operation, payload || {});
    }
    function objectiveLabel(code) {
        const objective = objectives.find(function (item) { return item.objectiveCode === code; });
        if (!objective) return code;
        return objective.objectiveCode + " ـ " + (objective.objectiveShortTitle || objective.objectiveTitle);
    }
    function render() {
        const filter = document.getElementById("strategy-status-filter").value;
        const query = normalize(document.getElementById("strategy-search").value).toLocaleLowerCase();
        const visible = strategies.filter(function (item) {
            if (filter === "active" && item.isDeleted) return false;
            if (filter === "deleted" && !item.isDeleted) return false;
            const linkedText = item.relatedObjectiveCodes.map(objectiveLabel).join(" ");
            const haystack = (item.strategyCode + " " + item.strategyTitle + " " + item.strategyShortTitle + " " + linkedText).toLocaleLowerCase();
            return !query || haystack.indexOf(query) >= 0;
        });
        if (!visible.length) {
            tableBody.innerHTML = '<tr><td colspan="7" class="table-empty">رکوردی مطابق فیلتر انتخاب‌شده وجود ندارد.</td></tr>';
            return;
        }
        tableBody.innerHTML = visible.map(function (item) {
            const status = item.isDeleted ? '<span class="record-status deleted">حذف‌شده</span>' : '<span class="record-status">فعال</span>';
            const linked = item.relatedObjectiveCodes.map(function (code) { return '<span class="strategy-linked-code" dir="ltr">' + escapeHtml(code) + '</span>'; }).join(" ") || '<span class="muted-caption">بدون هدف مرتبط</span>';
            const actions = item.isDeleted
                ? '<button class="row-action" type="button" data-strategy-restore="' + escapeHtml(item.strategyCode) + '">بازگردانی</button>'
                : '<button class="row-action" type="button" data-strategy-edit="' + escapeHtml(item.strategyCode) + '">ویرایش</button>' +
                  '<button class="row-action danger" type="button" data-strategy-delete="' + escapeHtml(item.strategyCode) + '">حذف</button>';
            return '<tr><td>' + escapeHtml(item.rowNumber) + '</td><td dir="ltr">' + escapeHtml(item.strategyCode) + '</td><td>' + escapeHtml(item.strategyTitle) + '</td><td>' + escapeHtml(item.strategyShortTitle) + '</td><td>' + linked + '</td><td>' + status + '</td><td>' + actions + '</td></tr>';
        }).join("");
    }
    function updateSelectedCount() {
        selectedCount.textContent = selectedObjectiveCodes.size.toLocaleString("fa-IR") + " هدف فعال انتخاب‌شده";
    }
    function renderObjectiveChoices() {
        const query = normalize(objectiveSearch.value).toLocaleLowerCase();
        const linkedDeleted = objectives.filter(function (item) {
            return item.isDeleted && currentEditingRelatedCodes.indexOf(item.objectiveCode) >= 0;
        });
        const active = objectives.filter(function (item) { return !item.isDeleted; });
        const visibleActive = active.filter(function (item) {
            return !query || (item.objectiveCode + " " + item.objectiveTitle + " " + item.objectiveShortTitle).toLocaleLowerCase().indexOf(query) >= 0;
        });
        const visibleDeleted = linkedDeleted.filter(function (item) {
            return !query || (item.objectiveCode + " " + item.objectiveTitle + " " + item.objectiveShortTitle).toLocaleLowerCase().indexOf(query) >= 0;
        });
        let html = visibleActive.map(function (item) {
            const checked = selectedObjectiveCodes.has(item.objectiveCode) ? " checked" : "";
            return '<label class="strategy-objective-option"><input type="checkbox" data-strategy-objective="' + escapeHtml(item.objectiveCode) + '"' + checked + ' /><span><strong dir="ltr">' + escapeHtml(item.objectiveCode) + '</strong><span>' + escapeHtml(item.objectiveShortTitle || item.objectiveTitle) + '</span></span></label>';
        }).join("");
        if (visibleDeleted.length) {
            html += '<div class="strategy-preserved-heading">ارتباط‌های قبلی با اهداف حذف‌شده (فقط‌خواندنی)</div>';
            html += visibleDeleted.map(function (item) {
                return '<label class="strategy-objective-option preserved"><input type="checkbox" checked disabled /><span><strong dir="ltr">' + escapeHtml(item.objectiveCode) + '</strong><span>' + escapeHtml(item.objectiveShortTitle || item.objectiveTitle) + ' <em>حذف‌شده؛ ارتباط قبلی حفظ شده است</em></span></span></label>';
            }).join("");
        }
        if (!html) html = '<div class="table-empty">هدف فعالی برای نمایش وجود ندارد.</div>';
        objectivesList.innerHTML = html;
        updateSelectedCount();
    }
    let currentEditingRelatedCodes = [];
    async function refresh() {
        if (busy) return;
        busy = true;
        document.getElementById("strategies-refresh-button").disabled = true;
        document.getElementById("strategy-create-button").disabled = true;
        setMessage("در حال خواندن راهبردها و اهداف مرتبط از Workbook...", "");
        try {
            let timeoutHandle;
            const result = await Promise.race([
                runStrategyOperation("read"),
                new Promise(function (_, reject) {
                    timeoutHandle = setTimeout(function () {
                        const timeoutError = new Error("پاسخی از Excel دریافت نشد. اتصال Workbook یا اجرای عملیات Office.js را بررسی کنید.");
                        timeoutError.code = "STRATEGY_READ_TIMEOUT";
                        reject(timeoutError);
                    }, 20000);
                })
            ]).finally(function () { if (timeoutHandle) clearTimeout(timeoutHandle); });
            strategies = result.strategies || [];
            objectives = result.objectives || [];
            render();
            setMessage("تعداد راهبردها: " + strategies.length + " | فعال: " + strategies.filter(function (x) { return !x.isDeleted; }).length + " | حذف‌شده: " + strategies.filter(function (x) { return x.isDeleted; }).length + " | اهداف فعال: " + objectives.filter(function (x) { return !x.isDeleted; }).length, "success");
        } catch (error) {
            const errorCode = error && error.code ? " [" + error.code + "]" : "";
            setMessage("خواندن راهبردها ناموفق بود" + errorCode + ": " + (error && error.message ? error.message : String(error)), "error");
        } finally {
            busy = false;
            document.getElementById("strategies-refresh-button").disabled = false;
            document.getElementById("strategy-create-button").disabled = false;
        }
    }
    function openForm(item, readOnly) {
        readOnly = Boolean(readOnly);
        form.reset();
        formError.hidden = true;
        codeInput.value = item ? item.strategyCode : "";
        currentEditingRelatedCodes = item ? item.relatedObjectiveCodes.slice() : [];
        selectedObjectiveCodes = new Set(item ? item.relatedObjectiveCodes.filter(function (code) {
            const objective = objectives.find(function (x) { return x.objectiveCode === code; });
            return objective && !objective.isDeleted;
        }) : []);
        document.getElementById("strategy-form-heading").textContent = readOnly ? "مشاهده راهبرد" : (item ? "ویرایش راهبرد" : "ثبت راهبرد جدید");
        document.getElementById("strategy-code-preview").textContent = item ? item.strategyCode : "کد پس از ذخیره به‌صورت خودکار تولید می‌شود";
        titleInput.value = item ? item.strategyTitle : "";
        shortInput.value = item ? item.strategyShortTitle : "";
        objectiveSearch.value = "";
        saveButton.textContent = item ? "ذخیره تغییرات" : "ذخیره راهبرد";
        titleInput.readOnly = readOnly;
        shortInput.readOnly = readOnly;
        renderObjectiveChoices();
        objectivesList.querySelectorAll("input[data-strategy-objective]").forEach(function (input) { input.disabled = readOnly; });
        saveButton.hidden = readOnly;
        document.getElementById("strategy-cancel-button").textContent = readOnly ? "بستن" : "انصراف";
        form.hidden = false;
        form.scrollIntoView({ behavior: "smooth", block: "nearest" });
        titleInput.focus();
    }
    function closeForm() { form.hidden = true; formError.hidden = true; }

    function openStrategiesWorkspace() {
        // نمایش دو فضای کاری به‌صورت انحصاری؛ هنگام ورود به مدیریت راهبردها،
        // فضای کاری اهداف بسته می‌شود تا دو فرم مدیریتی هم‌زمان نمایش داده نشوند.
        const objectivesWorkspace = document.getElementById("objectives-workspace");
        if (objectivesWorkspace) objectivesWorkspace.hidden = true;

        workspace.hidden = false;
        if (typeof window.setActiveSubView === "function") window.setActiveSubView("strategies");
        refresh();
        workspace.scrollIntoView({ behavior: "smooth", block: "start" });
    }
    document.getElementById("open-strategies-button").addEventListener("click", openStrategiesWorkspace);

    /** فضای کاری راهبردها را در این پنجره بازیابی و در صورت درخواست داده‌ها را بازخوانی می‌کند.
     * @param {boolean} shouldRefresh آیا داده‌های Workbook دوباره خوانده شوند؟
     */
    window.restoreStrategiesWorkspace = function (shouldRefresh) {
        const objectivesWorkspace = document.getElementById("objectives-workspace");
        if (objectivesWorkspace) objectivesWorkspace.hidden = true;
        workspace.hidden = false;
        if (shouldRefresh !== false) refresh();
    };
    //document.getElementById("open-strategies-shortcut-button").addEventListener("click", openStrategiesWorkspace);
    document.getElementById("strategies-refresh-button").addEventListener("click", refresh);
    document.getElementById("strategy-create-button").addEventListener("click", function () { openForm(null); });
    document.getElementById("strategy-cancel-button").addEventListener("click", closeForm);
    document.getElementById("strategy-search").addEventListener("input", render);
    document.getElementById("strategy-status-filter").addEventListener("change", render);
    objectiveSearch.addEventListener("input", renderObjectiveChoices);
    objectivesList.addEventListener("change", function (event) {
        const checkbox = event.target.closest("[data-strategy-objective]");
        if (!checkbox) return;
        const code = checkbox.getAttribute("data-strategy-objective");
        if (checkbox.checked) selectedObjectiveCodes.add(code); else selectedObjectiveCodes.delete(code);
        updateSelectedCount();
    });
    tableBody.addEventListener("click", async function (event) {
        const view = event.target.closest("[data-strategy-view]");
        const edit = event.target.closest("[data-strategy-edit]");
        const del = event.target.closest("[data-strategy-delete]");
        const restore = event.target.closest("[data-strategy-restore]");
        if (view) {
            const item = strategies.find(function (x) { return x.strategyCode === view.getAttribute("data-strategy-view"); });
            if (item) openForm(item, true);
        } else if (edit) {
            const item = strategies.find(function (x) { return x.strategyCode === edit.getAttribute("data-strategy-edit"); });
            if (item) openForm(item, false);
        } else if (restore) {
            const code = restore.getAttribute("data-strategy-restore");
            const confirmed = await showAppConfirm("راهبرد " + code + " به فهرست راهبردهای فعال بازگردانده شود؟", "تأیید بازگردانی راهبرد", "بازگردانی");
            if (!confirmed || busy) return;
            busy = true;
            try {
                setMessage("در حال بازگردانی راهبرد...", "");
                await runStrategyOperation("restore", { code: code });
                busy = false;
                await refresh();
                setMessage("راهبرد " + code + " با موفقیت بازگردانی شد.", "success");
            } catch (error) {
                setMessage("بازگردانی راهبرد ناموفق بود: " + error.message, "error");
            } finally { busy = false; }
        } else if (del) {
            const code = del.getAttribute("data-strategy-delete");
            const confirmed = await showAppConfirm("راهبرد " + code + " به‌صورت منطقی حذف شود؟ ردیف از Workbook پاک نمی‌شود و ارتباط‌های ثبت‌شده با اقدامات نیز حذف نخواهند شد.", "تأیید حذف راهبرد");
            if (!confirmed || busy) return;
            busy = true;
            try {
                setMessage("در حال حذف منطقی راهبرد...", "");
                await runStrategyOperation("delete", { code: code });
                busy = false;
                await refresh();
                setMessage("راهبرد " + code + " با موفقیت حذف منطقی شد.", "success");
            } catch (error) {
                setMessage("حذف راهبرد ناموفق بود: " + error.message, "error");
            } finally { busy = false; }
        }
    });
    form.addEventListener("submit", async function (event) {
        event.preventDefault();
        if (busy) return;
        const title = normalize(titleInput.value);
        const shortTitle = normalize(shortInput.value);
        const objectiveCodes = Array.from(selectedObjectiveCodes);
        if (!title || !shortTitle || objectiveCodes.length === 0) {
            formError.textContent = !title ? "عنوان راهبرد الزامی است." : (!shortTitle ? "عنوان کوتاه الزامی است." : "انتخاب حداقل یک هدف فعال الزامی است.");
            formError.hidden = false;
            return;
        }
        busy = true;
        saveButton.disabled = true;
        try {
            const code = codeInput.value;
            const result = await runStrategyOperation(code ? "update" : "create", { code: code, title: title, shortTitle: shortTitle, objectiveCodes: objectiveCodes });
            closeForm();
            busy = false;
            await refresh();
            const successText = code ? "تغییرات راهبرد " + code + " ذخیره و فهرست به‌روز شد." : "راهبرد " + result.strategyCode + " ایجاد شد.";
            const warning = result.preservedDeletedObjectiveCodes && result.preservedDeletedObjectiveCodes.length
                ? " ارتباط‌های قبلی با اهداف حذف‌شده حفظ شد."
                : "";
            setMessage(successText + warning, "success");
        } catch (error) {
            formError.textContent = error.message;
            formError.hidden = false;
        } finally {
            busy = false;
            saveButton.disabled = false;
        }
    });

    window.handleStrategyOperationFromDialog = async function (message) {
        try {
            const result = await executeStrategyOperation(message.operation, message.payload || {});
            dialogReference && dialogReference.messageChild(JSON.stringify({ messageType: "strategyOperationResult", requestId: message.requestId, success: true, result: result }));
        } catch (error) {
            dialogReference && dialogReference.messageChild(JSON.stringify({ messageType: "strategyOperationResult", requestId: message.requestId, success: false, error: error.message }));
        }
    };
})();

// ناوبری پوسته اصلی، نوار مسیر، و همگام‌سازی وضعیت بین Task Pane و Dialog.
(function initializeApplicationNavigation() {
    const navButtons = Array.from(document.querySelectorAll(".nav-item[data-view]"));
    const panels = Array.from(document.querySelectorAll(".view-panel[data-panel]"));
    const featureButtons = Array.from(document.querySelectorAll("[data-go]"));
    const backToDashboardButtons = Array.from(document.querySelectorAll("[data-back-to-dashboard]"));
    const validationRefreshButton = document.getElementById("validation-refresh-button");
    const validationPageStatus = document.getElementById("validation-page-status");
    const contextNavbar = document.getElementById("context-navbar");
    const contextViewTitle = document.getElementById("context-view-title");
    const contextBackButton = document.getElementById("context-navbar-back");
    const contextBackLabel = document.getElementById("context-navbar-back-label");
    const contextHomeButton = document.getElementById("context-navbar-home");

    const viewTitles = {
        dashboard: "نمای کلی",
        "admin-dashboard": "داشبورد مدیریتی",
        management: "مدیریت استراتژیک",
        performance: "ثبت عملکرد",
        reports: "گزارش‌ها",
        validation: "اعتبارسنجی",
        about: "درباره سامانه"
    };

    /** وضعیت بخش اصلی و فضای کاری داخلی را اعمال و در صورت نیاز همگام می‌کند.
     * @param {string} viewName شناسه بخش اصلی.
     * @param {string|null} subViewName شناسه فضای کاری داخلی.
     * @param {boolean} notifyPeer آیا وضعیت برای پنجره مقابل ارسال شود؟
     */
    function showView(viewName, subViewName, notifyPeer) {
        const validView = viewTitles[viewName] ? viewName : "dashboard";
        activeViewName = validView;
        if (subViewName !== undefined) activeSubViewName = subViewName;
        if (activeViewName !== "management") activeSubViewName = null;

        panels.forEach(function (panel) {
            const active = panel.getAttribute("data-panel") === activeViewName;
            panel.hidden = !active;
            panel.classList.toggle("active", active);
        });
        navButtons.forEach(function (button) {
            const active = button.getAttribute("data-view") === activeViewName;
            button.classList.toggle("active", active);
            if (active) button.setAttribute("aria-current", "page");
            else button.removeAttribute("aria-current");
        });

        syncWorkspaceVisibility(false);
        updateContextNavbar();

        if (activeViewName === "validation" && validationStatusElement && validationPageStatus) {
            validationPageStatus.textContent = validationStatusElement.textContent || "نتیجه اعتبارسنجی هنوز در دسترس نیست.";
            validationPageStatus.classList.toggle("error", validationStatusElement.classList.contains("error"));
        }

        if (notifyPeer !== false) {
            const message = { messageType: "activeViewChanged", activeView: activeViewName, activeSubView: activeSubViewName };
            if (isDialogMode) sendDialogMessage(message);
            else sendDialogSnapshot();
        }
    }

    /** نمایش انحصاری فضای کاری متناظر با وضعیت ناوبری را تضمین می‌کند.
     * @param {boolean} restoreData آیا داده فضای کاری در این پنجره بازخوانی شود؟
     */
    function syncWorkspaceVisibility(restoreData) {
        const showObjectives = activeViewName === "management" && activeSubViewName === "objectives";
        const showStrategies = activeViewName === "management" && activeSubViewName === "strategies";
        const objectivesWorkspace = document.getElementById("objectives-workspace");
        const strategiesWorkspace = document.getElementById("strategies-workspace");
        if (objectivesWorkspace) objectivesWorkspace.hidden = !showObjectives;
        if (strategiesWorkspace) strategiesWorkspace.hidden = !showStrategies;
        if (restoreData && isDialogMode) {
            if (showObjectives && typeof window.restoreObjectivesWorkspace === "function") window.restoreObjectivesWorkspace(true);
            if (showStrategies && typeof window.restoreStrategiesWorkspace === "function") window.restoreStrategiesWorkspace(true);
        }
    }

    /** عنوان و کنترل‌های ناوبری را بر اساس مسیر فعال تنظیم می‌کند. */
    function updateContextNavbar() {
        let title = viewTitles[activeViewName] || viewTitles.dashboard;
        const isNestedManagement = activeViewName === "management" && Boolean(activeSubViewName);
        if (activeSubViewName === "objectives") title = "مدیریت اهداف";
        if (activeSubViewName === "strategies") title = "مدیریت راهبردها";
        if (contextViewTitle) contextViewTitle.textContent = title;
        if (contextBackLabel) contextBackLabel.textContent = "بازگشت به مدیریت استراتژیک";
        if (contextBackButton) contextBackButton.hidden = !isNestedManagement;
        if (contextHomeButton) contextHomeButton.hidden = activeViewName === "dashboard";
    }

    /** وضعیت دریافتی از پنجره مقابل را بدون پیام رفت‌وبرگشتی اعمال می‌کند.
     * @param {string} viewName شناسه بخش اصلی.
     * @param {string|null} subViewName شناسه فضای کاری داخلی.
     */
    function applyNavigationState(viewName, subViewName) {
        const nextView = viewTitles[viewName] ? viewName : "dashboard";
        const nextSubView = nextView === "management" ? (subViewName || null) : null;
        const changed = nextView !== activeViewName || nextSubView !== activeSubViewName;
        showView(nextView, nextSubView, false);
        syncWorkspaceVisibility(changed);
    }

    /** وضعیت فضای کاری داخلی را تغییر می‌دهد.
     * @param {string|null} subViewName شناسه فضای کاری یا null برای بخش مادر.
     */
    function setActiveSubView(subViewName) {
        const next = subViewName || null;
        const changed = next !== activeSubViewName;
        activeSubViewName = next;
        syncWorkspaceVisibility(false);
        updateContextNavbar();
        if (isDialogMode) sendDialogMessage({ messageType: "activeViewChanged", activeView: activeViewName, activeSubView: activeSubViewName });
        else sendDialogSnapshot();
        return changed;
    }

    /** به بخش مادر یا صفحه اصلی بازمی‌گردد.
     * @param {boolean} toHome بازگشت مستقیم به صفحه اصلی.
     */
    function navigateBack(toHome) {
        if (!toHome && activeViewName === "management" && activeSubViewName) {
            setActiveSubView(null);
            return;
        }
        showView("dashboard", null, true);
    }

    window.applyNavigationState = applyNavigationState;
    window.setActiveSubView = setActiveSubView;

    navButtons.forEach(function (button) {
        button.addEventListener("click", function () { showView(button.getAttribute("data-view"), null, true); });
    });
    featureButtons.forEach(function (button) {
        button.addEventListener("click", function () { showView(button.getAttribute("data-go"), null, true); });
    });
    backToDashboardButtons.forEach(function (button) {
        button.addEventListener("click", function () { navigateBack(true); });
    });
    if (contextBackButton) contextBackButton.addEventListener("click", function () { navigateBack(false); });
    if (contextHomeButton) contextHomeButton.addEventListener("click", function () { navigateBack(true); });
    if (validationRefreshButton) validationRefreshButton.addEventListener("click", function () { refreshExcelInfo(); });

    if (refreshButton && validationRefreshButton) {
        const observer = new MutationObserver(function () { validationRefreshButton.disabled = refreshButton.disabled; });
        observer.observe(refreshButton, { attributes: true, attributeFilter: ["disabled"] });
    }
    if (dialogToggleButton) {
        dialogToggleButton.addEventListener("click", function () {
            if (!isDialogMode) openExpandedDialog();
        });
    }

    /** اسکرول سند یا ظرف اسکرول را تشخیص می‌دهد تا نوار در نمای گسترده فشرده شود. */
    function updateNavbarScrollState(event) {
        if (!contextNavbar || !isDialogMode) return;
        const target = event && event.target;
        const targetScroll = target && typeof target.scrollTop === "number" ? target.scrollTop : 0;
        const scrollTop = Math.max(window.scrollY || 0, document.documentElement.scrollTop || 0, document.body.scrollTop || 0, targetScroll);
        contextNavbar.classList.toggle("is-scrolled", scrollTop > 12);
    }
    window.addEventListener("scroll", updateNavbarScrollState, { passive: true });
    document.addEventListener("scroll", updateNavbarScrollState, { passive: true, capture: true });
    updateNavbarScrollState();

    // پنجره اصلی با نمای کلی آغاز می‌شود؛ پنجره Dialog فقط از snapshot وضعیت می‌گیرد.
    if (!isDialogMode) showView(activeViewName, activeSubViewName, false);
})();
