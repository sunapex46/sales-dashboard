
"use strict";

// =====================================
// 기본 설정
// =====================================

const PAGE_SIZE = 10;

const PRODUCT_COLUMN = "C";
const QUANTITY_COLUMN = "D";

const $ = id => document.getElementById(id);

let workbook = null;
let rows = [];
let filteredRows = [];
let currentPage = 1;
let loadVersion = 0;


// =====================================
// 이벤트 연결
// =====================================

document.addEventListener("DOMContentLoaded", () => {

    $("fileInput").addEventListener("change", () => {

        resetData(false);

        if ($("fileInput").files.length) {
            setStatus(
                "파일을 선택했습니다. 암호를 입력해주세요."
            );
        }
    });

    $("loadButton").addEventListener(
        "click", loadExcel
    );

    $("passwordInput").addEventListener(
        "keydown", event => {

            if (event.key === "Enter") {
                loadExcel();
            }
        }
    );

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

    $("monthSelect").addEventListener(
        "change", readSheet
    );

    $("searchInput").addEventListener(
        "input", applySearch
    );

    $("prevButton").addEventListener("click", () => {

        if (currentPage > 1) {
            currentPage--;
            renderTable();
        }
    });

    $("nextButton").addEventListener("click", () => {

        if (currentPage < getTotalPages()) {
            currentPage++;
            renderTable();
        }
    });
});


// =====================================
// 상태 메시지
// =====================================

function setStatus(message, type = "") {

    const status = $("status");

    status.textContent = message;
    status.className = "";

    if (type === "success") {
        status.classList.add("status-success");
    }

    if (type === "error") {
        status.classList.add("status-error");
    }
}


// =====================================
// 암호화 엑셀 읽기
// =====================================

async function loadExcel() {

    if ($("loadButton").disabled) return;

    const file = $("fileInput").files[0];
    const password = $("passwordInput").value;

    if (!file) {

        setStatus(
            "엑셀 파일을 먼저 선택해주세요.",
            "error"
        );

        return;
    }

    if (!/\.xlsx$/i.test(file.name)) {

        setStatus(
            ".xlsx 형식의 파일을 선택해주세요.",
            "error"
        );

        return;
    }

    resetData(false);

    const version = loadVersion;

    $("loadButton").disabled = true;

    setStatus(
        "엑셀 파일을 읽는 중입니다. 잠시 기다려주세요."
    );

    try {

        if (typeof XlsxPopulate === "undefined") {

            throw new Error(
                "XlsxPopulate 라이브러리 연결 오류"
            );
        }

        const buffer = await file.arrayBuffer();

        const loadedWorkbook =
            await XlsxPopulate.fromDataAsync(
                buffer,
                { password: password }
            );

        if (version !== loadVersion) return;

        workbook = loadedWorkbook;

        populateSheets();

        setStatus(
            `파일 읽기 완료 (${workbook.sheets().length}개 시트)`,
            "success"
        );

        if ($("monthSelect").value) {
            readSheet();
        }

    } catch (error) {

        if (version !== loadVersion) return;

        workbook = null;

        setStatus(
            "파일을 읽지 못했습니다. 암호 또는 파일 형식을 확인해주세요.",
            "error"
        );

    } finally {

        if (version === loadVersion) {

            $("passwordInput").value = "";
            $("passwordInput").type = "password";

            $("togglePassword").textContent =
                "암호 보기";

            $("loadButton").disabled = false;
        }
    }
}


// =====================================
// 월별 시트 자동 인식
// =====================================

function populateSheets() {

    const sheets = workbook.sheets();

    const select = $("monthSelect");

    select.replaceChildren(
        new Option("월 선택", "")
    );

    sheets.forEach(sheet => {

        const name = sheet.name();

        select.appendChild(
            new Option(name, name)
        );
    });

    select.disabled = sheets.length === 0;

    $("searchInput").disabled =
        sheets.length === 0;

    if (sheets.length > 0) {

        select.value = sheets[0].name();
    }
}


// =====================================
// 상품명 정규화
// =====================================

function normalizeText(value) {

    return String(value ?? "")
        .normalize("NFKC")
        .trim()
        .toLowerCase()
        .replace(/[\s\u200B-\u200D\uFEFF]+/gu, "");
}


// =====================================
// 수량 데이터 변환
// =====================================

function parseQuantity(value) {

    if (value === null || value === undefined) {
        return null;
    }

    if (typeof value === "number") {

        return Number.isSafeInteger(value)
            ? value
            : null;
    }

    if (typeof value !== "string") {
        return null;
    }

    const cleaned = value
        .normalize("NFKC")
        .trim()
        .replace(/,/g, "")
        .replace(/\s+/g, "")
        .replace(/개$/, "");

    if (!/^-?\d+$/.test(cleaned)) {
        return null;
    }

    const number = Number(cleaned);

    return Number.isSafeInteger(number)
        ? number
        : null;
}


// =====================================
// 월별 데이터 읽기 및 집계
// =====================================

function readSheet() {

    rows = [];
    filteredRows = [];
    currentPage = 1;

    $("searchInput").value = "";

    const sheetName = $("monthSelect").value;

    if (!workbook || !sheetName) {

        $("rankingTitle").textContent =
            "03. 월별 판매량 순위";

        renderTable();

        return;
    }

    $("rankingTitle").textContent =
        `03. ${sheetName} 판매량 순위`;

    try {

        const sheet = workbook.sheet(sheetName);
        const usedRange = sheet.usedRange();

        if (!usedRange) {

            renderTable();
            return;
        }

        const lastRow =
            usedRange.endCell().rowNumber();

        const grouped = new Map();

        for (let row = 1; row <= lastRow; row++) {

            const rawName = sheet.cell(
                `${PRODUCT_COLUMN}${row}`
            ).value();

            const rawQuantity = sheet.cell(
                `${QUANTITY_COLUMN}${row}`
            ).value();

            if (typeof rawName !== "string") {
                continue;
            }

            const displayName = rawName.trim();

            if (!displayName) continue;

            const key = normalizeText(displayName);

            // 제목 및 합계 행 제외

            const excludedNames = [
                "상품명",
                "품목명",
                "주문목록",
                "합계",
                "소계",
                "총계",
                "총합계",
                "일계",
                "월계"
            ];

            if (excludedNames.includes(key)) {
                continue;
            }

            const quantity =
                parseQuantity(rawQuantity);

            if (quantity === null || quantity === 0) {
                continue;
            }

            // 동일한 이름의 수량 합산

            if (grouped.has(key)) {

                grouped.get(key).quantity += quantity;

            } else {

                grouped.set(key, {
                    name: displayName,
                    quantity: quantity
                });
            }
        }

        // 수량 내림차순 정렬
        // 수량이 같으면 상품명 순서로 정렬

        rows = Array.from(grouped.values())
            .sort((a, b) => {

                return (
                    b.quantity - a.quantity ||
                    a.name.localeCompare(b.name, "ko")
                );
            })
            .map((item, index) => ({
                ...item,
                rank: index + 1
            }));

        setStatus(
            `${sheetName} 데이터 분석 완료`,
            "success"
        );

        applySearch();

    } catch (error) {

        rows = [];
        filteredRows = [];

        setStatus(
            "선택한 시트를 읽는 중 오류가 발생했습니다.",
            "error"
        );

        renderTable();
    }
}


// =====================================
// 상품명 검색
// =====================================

function applySearch() {

    const keyword = normalizeText(
        $("searchInput").value
    );

    filteredRows = rows.filter(item =>

        normalizeText(item.name).includes(keyword)
    );

    currentPage = 1;

    renderTable();
}


// =====================================
// 전체 페이지 수 계산
// =====================================

function getTotalPages() {

    return Math.max(
        1,
        Math.ceil(filteredRows.length / PAGE_SIZE)
    );
}


// =====================================
// 요약 정보 표시
// =====================================

function renderSummary() {

    const totalQuantity = rows.reduce(
        (sum, item) => sum + item.quantity,
        0
    );

    $("totalProducts").textContent =
        `${rows.length.toLocaleString()}종`;

    $("totalQuantity").textContent =
        `${totalQuantity.toLocaleString()}개`;
}


// =====================================
// 순위 테이블 표시
// =====================================

function renderTable() {

    const body = $("resultBody");

    body.replaceChildren();

    const totalPages = getTotalPages();

    currentPage = Math.min(
        Math.max(currentPage, 1),
        totalPages
    );

    const start =
        (currentPage - 1) * PAGE_SIZE;

    const visibleRows = filteredRows.slice(
        start,
        start + PAGE_SIZE
    );

    renderSummary();

    if (visibleRows.length === 0) {

        const tr = document.createElement("tr");
        const td = document.createElement("td");

        td.colSpan = 3;
        td.className = "empty";

        td.textContent =
            "표시할 데이터가 없습니다.";

        tr.appendChild(td);
        body.appendChild(tr);

    } else {

        visibleRows.forEach(item => {

            const tr = document.createElement("tr");

            const rankCell =
                document.createElement("td");

            const nameCell =
                document.createElement("td");

            const quantityCell =
                document.createElement("td");

            rankCell.textContent = item.rank;
            rankCell.className = "rank";

            if (item.rank === 1) {
                rankCell.classList.add("rank-first");
            }

            if (item.rank === 2) {
                rankCell.classList.add("rank-second");
            }

            if (item.rank === 3) {
                rankCell.classList.add("rank-third");
            }

            nameCell.textContent = item.name;

            quantityCell.textContent =
                `${item.quantity.toLocaleString()}개`;

            quantityCell.className = "quantity";

            tr.append(
                rankCell,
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

    if (filteredRows.length > 0) {

        const end = Math.min(
            start + PAGE_SIZE,
            filteredRows.length
        );

        $("resultCount").textContent =
            `전체 ${filteredRows.length}개 중 ${start + 1}~${end}개 표시`;

    } else {

        $("resultCount").textContent =
            "검색 결과 0개";
    }
}


// =====================================
// 전체 데이터 초기화
// =====================================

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

    $("rankingTitle").textContent =
        "03. 월별 판매량 순위";

    setStatus("선택된 파일이 없습니다.");

    renderTable();

    $("totalProducts").textContent = "-";
    $("totalQuantity").textContent = "-";
    $("resultCount").textContent = "";
}
