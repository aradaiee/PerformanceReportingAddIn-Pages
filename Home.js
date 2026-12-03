
"use strict";

const workbookNameElement =
    document.getElementById("workbook-name");

const worksheetNameElement =
    document.getElementById("worksheet-name");

const selectedRangeElement =
    document.getElementById("selected-range");

const statusElement =
    document.getElementById("status");

const refreshButton =
    document.getElementById("refresh-button");

let officeReady = false;

// آماده‌سازی افزونه پس از بارگذاری Office.js
Office.onReady(function (info) {

    if (info.host !== Office.HostType.Excel) {
        showStatus("این افزونه باید در Excel اجرا شود.", true);
        return;
    }

    officeReady = true;

    refreshButton.disabled = false;

    showStatus(
        "ارتباط با Excel برقرار شد. آماده دریافت اطلاعات هستیم.",
        false
    );

    refreshExcelInfo();
});

// دریافت اطلاعات از Workbook
async function refreshExcelInfo() {

    if (!officeReady) {
        return;
    }

    refreshButton.disabled = true;

    showStatus("در حال دریافت اطلاعات...", false);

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
                    "نسخه Excel از قابلیت خواندن نام فایل پشتیبانی نمی‌کند."
                );
            }

            workbookNameElement.textContent =
                workbook.name;

            worksheetNameElement.textContent =
                worksheet.name;

            selectedRangeElement.textContent =
                selectedRange.address;

        });

        showStatus(
            "اطلاعات با موفقیت از Excel دریافت شد.",
            false
        );

    } catch (error) {

        showStatus(
            "خطا در دریافت اطلاعات: " + error.message,
            true
        );

        console.error(error);

    } finally {

        refreshButton.disabled = false;

    }
}

// نمایش پیام وضعیت
function showStatus(message, isError) {

    statusElement.textContent = message;

    statusElement.classList.toggle(
        "error",
        isError
    );
}

// اتصال دکمه به عملیات دریافت اطلاعات
refreshButton.addEventListener(
    "click",
    refreshExcelInfo
);
