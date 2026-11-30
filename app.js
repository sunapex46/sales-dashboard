
"use strict";

let selectedFile = null;

document.addEventListener("DOMContentLoaded", () => {
    const fileInput = document.getElementById("fileInput");
    const status = document.getElementById("status");

    if (!fileInput || !status) return;

    fileInput.addEventListener("change", () => {
        selectedFile = fileInput.files[0] || null;

        if (!selectedFile) {
            status.textContent = "파일을 선택해주세요.";
            return;
        }

        if (!/\.(xlsx|xls)$/i.test(selectedFile.name)) {
            selectedFile = null;
            fileInput.value = "";
            status.textContent = "엑셀 파일만 선택할 수 있습니다.";
            return;
        }

        status.textContent = "파일 선택 완료";
    });
});

function resetData() {
    selectedFile = null;

    const fileInput = document.getElementById("fileInput");
    const status = document.getElementById("status");

    if (fileInput) fileInput.value = "";
    if (status) status.textContent = "초기화되었습니다.";
}
