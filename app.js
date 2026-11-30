
"use strict";

const PAGE_SIZE = 10;
const $ = id => document.getElementById(id);

let workbook = null;
let rows = [];
let filteredRows = [];
let currentPage = 1;
let loadVersion = 0;

document.addEventListener("DOMContentLoaded", () => {

    $("fileInput").addEventListener("change", () => {
        resetData(false);

        $("status").textContent =
            $("fileInput").files.length
                ? "파일을 선택했습니다. 암호를 입력해주세요."
                : "선택된 파일이 없습니다.";
    });

    $("loadButton").addEventListener("click", loadExcel);

    $("passwordInput").addEventListener("keydown", event => {
        if (event.key === "Enter") {
            loadExcel();
        }
    });

    $("togglePassword").addEventListener("click", () => {

        const input = $("passwordInput");
        const visible = input.type === "text";

        input.type = visible ? "password" : "text";

        $("togglePassword").textContent =
            visible ? "암호 보기" : "암호 숨기기";
    });

    $("resetButton").addEventListener("click", () => {
        resetData(true);
    });

    $("monthSelect").addEventListener("change", readSheet);

    $("searchInput").addEventListener("input", applySearch);

    $("prevButton").addEventListener("click", () => {

        if (currentPage > 1) {
            currentPage--;
            renderTable();
        }
    });

    $("nextButton").addEventListener("click", () => {

        const totalPages = Math.max(
            1,
            Math.ceil(filteredRows.length / PAGE_SIZE)
        );

        if (currentPage < totalPages) {
            currentPage++;
            renderTable();
        }
    });
});

async function loadExcel() {

    if ($("loadButton").disabled) return;

    const file = $("fileInput").files[0];
    const password = $("passwordInput").value;

    if (!file) {
        $("status").textContent =
            "엑셀 파일을 먼저 선택해주세요.";
        return;
    }

    if (!/\.xlsx$/i.test(file.name)) {
        $("status").textContent =
            ".xlsx 형식의 파일을 선택해주세요.";
        return;
    }

    resetData(false);

    const version = loadVersion;

    $("loadButton").disabled = true;

    $("status").textContent =
        "엑셀 파일을 읽는 중입니다. 잠시 기다려주세요.";

    try {

        if (typeof XlsxPopulate === "undefined") {
            throw new Error("엑셀 라이브러리 연결 오류");
        }

        const buffer = await file.arrayBuffer();

        const loadedWorkbook =
            await XlsxPopulate.fromDataAsync(buffer, {
                password: password
            });

        if (version !== loadVersion) return;

        workbook = loadedWorkbook;

        const sheets = workbook.sheets();

        $("monthSelect").replaceChildren(
            new Option("월 선택", "")
        );

        sheets.forEach(sheet => {

            const name = sheet.name();

            $("monthSelect").appendChild(
                new Option(name, name)
            );
        });

        $("monthSelect").disabled = false;
        $("searchInput").disabled = false;

        $("status").textContent =
            `파일 읽기 완료 (${sheets.length}개 시트)`;

        if (sheets.length > 0) {
            $("monthSelect").value = sheets[0].name();
            readSheet();
        }

    } catch (error) {

        if (version !== loadVersion) return;

        workbook = null;

        $("status").textContent =
            "파일을 읽지 못했습니다. 암호, 파일 형식 또는 라이브러리 연결을 확인해주세요.";

    } finally {

        if (version === loadVersion) {

            $("passwordInput").value = "";
            $("passwordInput").type = "password";

            $("togglePassword").textContent = "암호 보기";

            $("loadButton").disabled = false;
        }
    }
}

function normalizeText(value) {

    return String(value ?? "")
        .normalize("NFKC")
        .trim()
        .toLowerCase()
        .replace(/\s+/gu, "");
}

function readSheet() {

    rows = [];
    filteredRows = [];
    currentPage = 1;

    $("searchInput").value = "";

    if (!workbook || !$("monthSelect").value) {
        renderTable();
        return;
    }

    try {

        const sheet = workbook.sheet(
            $("monthSelect").value
        );

        const usedRange = sheet.usedRange();

        if (!usedRange) {
            renderTable();
            return;
        }

        const lastRow = usedRange.endCell().rowNumber();

        for (let row = 1; row <= lastRow; row++) {

            const name = sheet.cell(`C${row}`).value();
            const quantity = sheet.cell(`D${row}`).value();

            if (name === null || name === undefined) {
                continue;
            }

            const displayName = String(name).trim();

            if (!displayName) continue;

            const number = Number(
                String(quantity ?? "")
                    .replace(/,/g, "")
                    .trim()
            );

            if (
                quantity === undefined ||
                quantity === null ||
                String(quantity).trim() === "" ||
                !Number.isFinite(number)
            ) {
                continue;
            }

            rows.push({
                name: displayName,
                quantity: number
            });
        }

        applySearch();

    } catch (error) {

        $("status").textContent =
            "선택한 시트를 읽는 중 오류가 발생했습니다.";

        renderTable();
    }
}

function applySearch() {

    const keyword = normalizeText(
        $("searchInput").value
    );

    filteredRows = rows.filter(row =>
        normalizeText(row.name).includes(keyword)
    );

    currentPage = 1;

    renderTable();
}

function renderTable() {

    const body = $("resultBody");

    body.replaceChildren();

    const totalPages = Math.max(
        1,
        Math.ceil(filteredRows.length / PAGE_SIZE)
    );

    currentPage = Math.min(
        Math.max(currentPage, 1),
        totalPages
    );

    const start = (currentPage - 1) * PAGE_SIZE;

    const visibleRows = filteredRows.slice(
        start,
        start + PAGE_SIZE
    );

    $("totalProducts").textContent =
        rows.length.toLocaleString();

    $("totalQuantity").textContent =
        filteredRows.length.toLocaleString();

    if (visibleRows.length === 0) {

        const tr = document.createElement("tr");
        const td = document.createElement("td");

        td.colSpan = 3;
        td.className = "empty";
        td.textContent = "조회할 데이터가 없습니다.";

        tr.appendChild(td);
        body.appendChild(tr);

    } else {

        visibleRows.forEach((item, index) => {

            const tr = document.createElement("tr");

            const numberCell =
                document.createElement("td");

            const nameCell =
                document.createElement("td");

            const quantityCell =
                document.createElement("td");

            numberCell.textContent =
                start + index + 1;

            nameCell.textContent =
                item.name;

            quantityCell.textContent =
                item.quantity.toLocaleString();

            tr.append(
                numberCell,
                nameCell,
                quantityCell
            );

            body.appendChild(tr);
        });
    }

    $("pageInfo").textContent =
        `${currentPage} / ${totalPages}`;

    $("prevButton").disabled =
        currentPage <= 1;

    $("nextButton").disabled =
        currentPage >= totalPages;
}

function resetData(clearFile = true) {

    loadVersion++;

    workbook = null;
    rows = [];
    filteredRows = [];
    currentPage = 1;

    if (clearFile) {
        $("fileInput").value = "";
    }

    $("passwordInput").value = "";
    $("passwordInput").type = "password";

    $("togglePassword").textContent =
        "암호 보기";

    $("searchInput").value = "";
    $("searchInput").disabled = true;

    $("monthSelect").replaceChildren(
        new Option("월 선택", "")
    );

    $("monthSelect").disabled = true;
    $("loadButton").disabled = false;

    $("status").textContent =
        "선택된 파일이 없습니다.";

    renderTable();

    $("totalProducts").textContent = "-";
    $("totalQuantity").textContent = "-";
}
