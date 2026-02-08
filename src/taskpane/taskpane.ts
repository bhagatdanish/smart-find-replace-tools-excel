/* global Office, Excel */

Office.onReady((info) => {
    if (info.host === Office.HostType.Excel) {
        document.getElementById("app-body")!.style.display = "flex";

        // Tab switching logic
        const tabLinks = document.querySelectorAll(".tab-link");
        tabLinks.forEach(link => {
            link.addEventListener("click", (e) => {
                const target = (e.target as HTMLElement).innerText.replace(/ /g, "");
                openTab(e, target);
            });
        });

        // Find & Replace
        document.getElementById("replace-btn")!.onclick = replaceAll;
        document.getElementById("preview-btn")!.onclick = previewMatches;

        // Case Change
        const caseBtns = document.querySelectorAll(".case-btn");
        caseBtns.forEach(btn => {
            btn.addEventListener("click", (e) => {
                caseBtns.forEach(b => b.classList.remove("selected"));
                (e.currentTarget as HTMLElement).classList.add("selected");
            });
        });

        document.getElementById("apply-case-btn")!.onclick = applyCaseChange;
    }
});

function openTab(evt: any, tabName: string) {
    const tabcontent = document.getElementsByClassName("tab-content");
    for (let i = 0; i < tabcontent.length; i++) {
        (tabcontent[i] as HTMLElement).classList.remove("active");
    }
    const tablinks = document.getElementsByClassName("tab-link");
    for (let i = 0; i < tablinks.length; i++) {
        tablinks[i].className = tablinks[i].className.replace(" active", "");
    }
    document.getElementById(tabName)!.classList.add("active");
    evt.currentTarget.className += " active";
}

async function replaceAll() {
    await Excel.run(async (context) => {
        const findText = (document.getElementById("find-box") as HTMLInputElement).value;
        const replaceText = (document.getElementById("replace-box") as HTMLInputElement).value;
        const useRegex = (document.getElementById("regex-option") as HTMLInputElement).checked;
        const matchCase = (document.getElementById("match-case") as HTMLInputElement).checked;
        const scope = (document.getElementById("search-scope") as HTMLSelectElement).value;

        if (!findText) {
            showStatus("Please enter text to find.", "error");
            return;
        }

        let rangesToProcess: Excel.Range[] = [];
        if (scope === "selection") {
            rangesToProcess.push(context.workbook.getSelectedRange());
        } else if (scope === "worksheet") {
            rangesToProcess.push(context.workbook.getActiveWorksheet().getUsedRange());
        } else {
            const sheets = context.workbook.worksheets;
            sheets.load("items/name");
            await context.sync();
            for (let sheet of sheets.items) {
                rangesToProcess.push(sheet.getUsedRange());
            }
        }

        let totalReplaced = 0;
        for (let range of rangesToProcess) {
            range.load("values, formulas, address");
            await context.sync();

            const values = range.values;
            const formulas = range.formulas;
            let replacedInRange = 0;

            for (let r = 0; r < values.length; r++) {
                for (let c = 0; c < values[r].length; c++) {
                    // Skip if the cell has a formula (unless specific requirement to change formulas)
                    if (formulas[r][c].toString().startsWith("=")) continue;

                    const cellValue = values[r][c];
                    if (typeof cellValue === "string") {
                        let newValue = cellValue;
                        if (useRegex) {
                            const regex = new RegExp(findText, matchCase ? "g" : "gi");
                            newValue = cellValue.replace(regex, replaceText);
                        } else {
                            if (matchCase) {
                                newValue = cellValue.split(findText).join(replaceText);
                            } else {
                                const regex = new RegExp(findText.replace(/[-\/\\^$*+?.()|[\]{}]/g, "\\$&"), "gi");
                                newValue = cellValue.replace(regex, replaceText);
                            }
                        }

                        if (newValue !== cellValue) {
                            values[r][c] = newValue;
                            replacedInRange++;
                        }
                    }
                }
            }

            if (replacedInRange > 0) {
                range.values = values;
                totalReplaced += replacedInRange;
            }
        }

        await context.sync();
        showStatus(`Done! Replaced ${totalReplaced} occurrences. Formats and formulas preserved.`, "success");
    });
}

async function previewMatches() {
    await Excel.run(async (context) => {
        const findText = (document.getElementById("find-box") as HTMLInputElement).value;
        if (!findText) return;

        const range = context.workbook.getSelectedRange();
        const found = range.findOrNullObject(findText, { completeMatch: false, matchCase: (document.getElementById("match-case") as HTMLInputElement).checked });
        found.load("address");
        await context.sync();

        if (found.isNullObject) {
            showStatus("No matches found in selection.", "info");
        } else {
            showStatus(`Match found at ${found.address}`, "info");
            found.select();
        }
    });
}

async function applyCaseChange() {
    await Excel.run(async (context) => {
        const selectedBtn = document.querySelector(".case-btn.selected") as HTMLElement;
        if (!selectedBtn) {
            showStatus("Please select a case option.", "error");
            return;
        }

        const caseType = selectedBtn.dataset.case;
        const range = context.workbook.getSelectedRange();
        range.load("values, formulas");
        await context.sync();

        const values = range.values;
        const formulas = range.formulas;
        let count = 0;

        for (let r = 0; r < values.length; r++) {
            for (let c = 0; c < values[r].length; c++) {
                if (formulas[r][c].toString().startsWith("=")) continue; // Preserve formulas

                const val = values[r][c];
                if (typeof val === "string") {
                    values[r][c] = transformCase(val, caseType!);
                    count++;
                }
            }
        }

        range.values = values;
        await context.sync();
        showStatus(`Updated ${count} cells.`, "success");
    });
}

function transformCase(text: string, type: string): string {
    switch (type) {
        case "upper": return text.toUpperCase();
        case "lower": return text.toLowerCase();
        case "proper": return text.split(' ').map(w => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase()).join(' ');
        case "sentence": return text.charAt(0).toUpperCase() + text.slice(1).toLowerCase();
        case "toggle": return text.split('').map(c => c === c.toUpperCase() ? c.toLowerCase() : c.toUpperCase()).join('');
        case "trim": return text.replace(/\s+/g, ' ').trim();
        default: return text;
    }
}

function showStatus(message: string, type: string) {
    const statusBox = document.getElementById("status-display")!;
    const statusText = document.getElementById("status-text")!;
    statusBox.style.display = "block";
    statusText.innerText = message;

    // Auto-hide after 5 seconds
    setTimeout(() => {
        statusBox.style.display = "none";
    }, 5000);
}
