
"use strict";

let workbook = null;

document.addEventListener("DOMContentLoaded", () => {
    const fileInput = document.getElementById("fileInput");
    const monthSelect = document.getElementById("monthSelect");
    const status = document.getElementById("status");
    const resetButton = document.getElementById("resetButton");

    fileInput.addEventListener("change", async () => {
        resetData(false);

        const file = fileInput.files[0];
        if (!file) return;

        try {
            status.textContent = "파일 읽는 중...";

            if (typeof XLSX === "undefined") {
                throw new Error("엑셀 라이브러리가 없습니다.");
            }

            const buffer = await file.arrayBuffer();

            workbook = XLSX.read(buffer, {
                type: "array"
            });

            workbook.SheetNames.forEach(name => {
                const option = document.createElement("option");
                option.value = name;
                option.textContent = name;
                monthSelect.appendChild(option);
            });

            status.textContent =
                `파일 읽기 완료 (${workbook.SheetNames.length}개 시트)`;

        } catch (error) {
            resetData(false);
            status.textContent = "오류: " + error.message;
        }
    });

    resetButton.addEventListener("click", () => {
        resetData(true);
    });
});

function resetData(clearFile = true) {
    workbook = null;

    if (clearFile) {
        document.getElementById("fileInput").value = "";
    }

    document.getElementById("monthSelect").replaceChildren(
        new Option("월 선택", "")
    );

    document.getElementById("searchInput").value = "";
    document.getElementById("totalProducts").textContent = "-";
    document.getElementById("totalQuantity").textContent = "-";
    document.getElementById("pageInfo").textContent = "1 / 1";
    document.getElementById("prevButton").disabled = true;
    document.getElementById("nextButton").disabled = true;
    document.getElementById("status").textContent =
        "선택된 파일이 없습니다.";

    document.getElementById("resultBody").innerHTML =
        '<tr><td colspan="3">분석된 데이터가 없습니다.</td></tr>';
}
