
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
let currentPage = 1;
let loadVersion = 0;


// =====================================
// 집계에서 제외할 항목
// =====================================

const EXCLUDED_NAMES = new Set([
    "배달비",
    "배송비",
    "택배비",
    "퀵비",
    "상품명",
    "품목명",
    "주문목록",
    "합계",
    "소계",
    "총계",
    "총합계",
    "일계",
    "월계"
]);


// =====================================
// 이벤트 연결
// =====================================

document.addEventListener("DOMContentLoaded", () => {

    $("fileInput").addEventListener("change", () => {

        resetData(false);

        if ($("fileInput").files.length > 0) {

            setStatus(
                "파일을 선택했습니다. 암호를 입력해주세요."
            );
        }
    });

    $("loadButton").addEventListener(
        "click",
        loadExcel
    );

    $("passwordInput").addEventListener(
        "keydown",
        event => {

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
        "change",
        readSheet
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
// 암호화된 엑셀 불러오기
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
            ".xlsx 파일만 사용할 수 있습니다.",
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
                "복호화 라이브러리가 연결되지 않았습니다."
            );
        }

        const buffer = await file.arrayBuffer();

        const loadedWorkbook =
            await XlsxPopulate.fromDataAsync(
                buffer,
                {
                    password: password
                }
            );

        if (version !== loadVersion) return;

        workbook = loadedWorkbook;

        const count = populateSheets();

        if (count === 0) {

            setStatus(
                "월별 시트를 찾지 못했습니다.",
                "error"
            );

        } else {

            setStatus(
                `파일 읽기 완료 (${count}개 시트). 분석할 월을 선택하세요.`,
                "success"
            );
        }

    } catch (error) {

        if (version !== loadVersion) return;

        workbook = null;

        setStatus(
            "파일을 읽지 못했습니다. 암호와 파일 형식, 라이브러리 연결을 확인해주세요.",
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
// 월별 시트 인식
// =====================================

function populateSheets() {

    const select = $("monthSelect");

    select.replaceChildren(
        new Option("월 선택", "")
    );

    const sheets = workbook.sheets()
        .map(sheet => {

            const name = sheet.name();

            const match = name.trim().match(
                /^(0?[1-9]|1[0-2])\s*월$/
            );

            return {
                name: name,
                month: match ? Number(match[1]) : null
            };
        })
        .filter(sheet => sheet.month !== null)
        .sort((a, b) => a.month - b.month);

    sheets.forEach(sheet => {

        select.appendChild(
            new Option(
                `${sheet.month}월`,
                sheet.name
            )
        );
    });

    select.disabled = sheets.length === 0;

    select.value = "";

    return sheets.length;
}


// =====================================
// 상품명 정규화
// =====================================

function normalizeName(value) {

    return String(value ?? "")
        .normalize("NFKC")
        .trim()
        .toLowerCase()
        .replace(
            /[\s\u200B-\u200D\uFEFF]+/gu,
            ""
        );
}


// =====================================
// 수량 변환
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
// 월별 데이터 집계
// =====================================

function readSheet() {

    rows = [];

    currentPage = 1;

    const sheetName = $("monthSelect").value;

    if (!workbook || !sheetName) {

        $("rankingTitle").textContent =
            "판매량 순위";

        renderTable(
            "분석할 월을 선택해주세요."
        );

        return;
    }

    $("rankingTitle").textContent =
        `${sheetName} 판매량 순위`;

    try {

        const sheet = workbook.sheet(sheetName);

        const usedRange = sheet.usedRange();

        if (!usedRange) {

            renderTable(
                "해당 월의 데이터가 없습니다."
            );

            return;
        }

        const lastRow =
            usedRange.endCell().rowNumber();

        const grouped = new Map();

        let invalidQuantityCount = 0;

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

            const key = normalizeName(displayName);

            if (!key) continue;

            if (EXCLUDED_NAMES.has(key)) {

                continue;
            }

            const quantity =
                parseQuantity(rawQuantity);

            if (quantity === null) {

                invalidQuantityCount++;

                continue;
            }

            if (quantity === 0) continue;

            if (grouped.has(key)) {

                grouped.get(key).quantity += quantity;

            } else {

                grouped.set(key, {
                    name: displayName,
                    quantity: quantity
                });
            }
        }

        rows = Array.from(grouped.values())

            .filter(item => item.quantity !== 0)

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

        if (rows.length === 0) {

            setStatus(
                "집계 가능한 데이터가 없습니다. C열과 D열의 형식을 확인해주세요.",
                "error"
            );

            renderTable(
                "집계 가능한 상품 데이터가 없습니다."
            );

            return;
        }

        let message =
            `${sheetName} 분석 완료 (${rows.length}종)`;

        if (invalidQuantityCount > 0) {

            message +=
                ` · 수량 미인식 ${invalidQuantityCount}행 제외`;
        }

        setStatus(message, "success");

        renderTable();

    } catch (error) {

        rows = [];

        setStatus(
            "시트 데이터를 읽는 중 오류가 발생했습니다.",
            "error"
        );

        renderTable(
            "데이터를 읽을 수 없습니다."
        );
    }
}


// =====================================
// 페이지 수 계산
// =====================================

function getTotalPages() {

    return Math.max(
        1,
        Math.ceil(rows.length / PAGE_SIZE)
    );
}


// =====================================
// 순위 표시
// =====================================

function renderTable(
    emptyMessage = "표시할 데이터가 없습니다."
) {

    const body = $("resultBody");

    body.replaceChildren();

    const totalPages = getTotalPages();

    currentPage = Math.min(
        Math.max(currentPage, 1),
        totalPages
    );

    const start =
        (currentPage - 1) * PAGE_SIZE;

    const visibleRows = rows.slice(
        start,
        start + PAGE_SIZE
    );

    if (visibleRows.length === 0) {

        const tr = document.createElement("tr");

        const td = document.createElement("td");

        td.colSpan = 3;

        td.className = "empty";

        td.textContent = emptyMessage;

        tr.appendChild(td);

        body.appendChild(tr);

    } else {

        visibleRows.forEach(item => {

            const tr =
                document.createElement("tr");

            const rankCell =
                document.createElement("td");

            const nameCell =
                document.createElement("td");

            const quantityCell =
                document.createElement("td");

            rankCell.textContent =
                `${item.rank}위`;

            rankCell.className = "rank";

            if (item.rank === 1) {

                rankCell.classList.add(
                    "rank-first"
                );
            }

            if (item.rank === 2) {

                rankCell.classList.add(
                    "rank-second"
                );
            }

            if (item.rank === 3) {

                rankCell.classList.add(
                    "rank-third"
                );
            }

            nameCell.textContent = item.name;

            quantityCell.textContent =
                `${item.quantity.toLocaleString()}개`;

            quantityCell.className =
                "quantity";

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

    if (rows.length > 0) {

        const end = Math.min(
            start + PAGE_SIZE,
            rows.length
        );

        $("resultCount").textContent =
            `전체 ${rows.length}종 · ${start + 1}~${end}위`;

    } else {

        $("resultCount").textContent = "";
    }
}


// =====================================
// 초기화
// =====================================

function resetData(clearFile = true) {

    loadVersion++;

    workbook = null;

    rows = [];

    currentPage = 1;

    if (clearFile) {

        $("fileInput").value = "";
    }

    $("passwordInput").value = "";

    $("passwordInput").type = "password";

    $("togglePassword").textContent =
        "암호 보기";

    $("monthSelect").replaceChildren(
        new Option("월 선택", "")
    );

    $("monthSelect").disabled = true;

    $("loadButton").disabled = false;

    $("rankingTitle").textContent =
        "판매량 순위";

    setStatus(
        "엑셀 파일을 선택해주세요."
    );

    renderTable(
        "엑셀 파일을 불러온 후 월을 선택하세요."
    );
}
