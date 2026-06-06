const sectionButtons = document.querySelectorAll('[data-section]');
const sections = document.querySelectorAll('.page');
const navButtons = document.querySelectorAll('.nav-link');
const backButtons = document.querySelectorAll('.back-button');

const bayPlanState = {
    workbook: null,
    fileName: '',
    generatedWorkbook: null,
    generatedName: '',
    origFile: null,
};

let currentData = null;
let currentSummaryData = null;

const inputBays = document.getElementById('inputBays');
const inputRows = document.getElementById('inputRows');
const inputUnderDeck = document.getElementById('inputUnderDeck');
const inputOnDeck = document.getElementById('inputOnDeck');
const rowValidation = document.getElementById('rowValidation');
const generateBayBtn = document.getElementById('generateBayBtn');
const bayOutput = document.getElementById('bayOutput');
const saveBayButton = document.getElementById('saveBayButton');
const loginForm = document.getElementById('loginForm');
const signupForm = document.getElementById('signupForm');

function showSection(sectionId, hideNav = false) {
    sections.forEach((section) => {
        section.classList.toggle('active', section.id === sectionId);
    });

    document.body.classList.toggle('subpage', hideNav);
    navButtons.forEach((button) => {
        button.classList.toggle('active', button.dataset.section === sectionId);
    });

    updateBackButtonLabels(sectionId);
}

function getBackButtonLabel(sectionId) {
    if (['bayplan-page', 'teus-page', 'loading-instructions-page'].includes(sectionId)) {
        return 'Back to Loading';
    }
    if (['tdr-page', 'xml-page', 'discharging-instructions-page'].includes(sectionId)) {
        return 'Back to Discharging';
    }
    if (sectionId === 'loading-page' || sectionId === 'discharging-page') {
        return 'Back to Home';
    }
    return 'Back to Previous Page';
}

function updateBackButtonLabels(sectionId) {
    const label = getBackButtonLabel(sectionId);
    backButtons.forEach((button) => {
        button.textContent = label;
    });
}

sectionButtons.forEach((button) => {
    button.addEventListener('click', () => {
        const target = button.dataset.section;
        const hideNav = ['bayplan-page','teus-page','loading-instructions-page','tdr-page','xml-page','discharging-instructions-page'].includes(target);
        showSection(target, hideNav);
    });
});

backButtons.forEach((button) => {
    button.addEventListener('click', () => {
        const current = document.querySelector('.page.active');
        if (current.id === 'vesselbay-page' || current.id.startsWith('bayplan') || current.id === 'loading-instructions-page' || current.id === 'teus-page') {
            showSection('loading-page', false);
        } else if (current.id.startsWith('tdr') || current.id.startsWith('xml') || current.id === 'discharging-instructions-page') {
            showSection('discharging-page', false);
        } else {
            showSection('home-page', false);
        }
    });
});

// --- Bay Plan ---
const podContainer = document.getElementById('podContainer');
const addPodBtn = document.getElementById('addPodBtn');
const bayplanFileInput = document.getElementById('bayplanFile');
const downloadBayPlan = document.getElementById('downloadBayPlan');
const bayplanStatus = document.getElementById('bayplanStatus');

function createPodRow(value = 'CMB') {
    const row = document.createElement('div');
    row.className = 'pod-row';
    row.innerHTML = `
        <select class="pod-select">
            <option value="CMB">LKCMB</option>
            <option value="LCH">THLCH</option>
            <option value="PKG">MYPKG</option>
            <option value="TUT">INTUT</option>
            <option value="NSA">INNSA</option>
            <option value="SIN">SGSIN</option>
            <option value="MLE">MVMLE</option>
            <option value="KHI">PKKHI</option>
            <option value="CGP">BDCGP</option>
        </select>
        <button type="button" class="small-button remove-pod">×</button>
    `;
    row.querySelector('.pod-select').value = value;
    row.querySelector('.remove-pod').addEventListener('click', () => {
        if (podContainer.children.length > 1) row.remove();
    });
    return row;
}

addPodBtn.addEventListener('click', () => {
    const row = createPodRow();
    podContainer.appendChild(row);
});

bayplanFileInput.addEventListener('change', (event) => {
    const file = event.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = function(e) {
        const data = new Uint8Array(e.target.result);
        bayPlanState.workbook = XLSX.read(data, { type: 'array' });
        bayPlanState.fileName = file.name;
        bayPlanState.rawRows = XLSX.utils.sheet_to_json(bayPlanState.workbook.Sheets[bayPlanState.workbook.SheetNames[0]], { header: 1, defval: '' });
        // Preserve the original file as-is for download
        bayPlanState.origFile = file;
        bayPlanState.generatedName = file.name;
        bayPlanState.generatedWorkbook = bayPlanState.workbook; // keep for compatibility
        downloadBayPlan.disabled = false;
        downloadBayPlan.classList.remove('disabled');
        bayplanStatus.textContent = `Loaded ${file.name}. Click Download to get the same file back.`;
    };
    reader.readAsArrayBuffer(file);
});
// No Generate button: upload enables Download which returns the original file unchanged.

downloadBayPlan.addEventListener('click', () => {
    if (!bayPlanState.origFile && !bayPlanState.generatedWorkbook) {
        bayplanStatus.textContent = 'Upload a file first before downloading.';
        return;
    }

    // If we have the original uploaded file, download it as-is to preserve bytes.
    if (bayPlanState.origFile) {
        const url = URL.createObjectURL(bayPlanState.origFile);
        const a = document.createElement('a');
        a.href = url;
        a.download = bayPlanState.generatedName || bayPlanState.origFile.name;
        document.body.appendChild(a);
        a.click();
        a.remove();
        URL.revokeObjectURL(url);
        bayplanStatus.textContent = `Downloaded ${a.download}`;
        return;
    }

    // Fallback: write workbook via xlsx if original file blob not available
    const extensionMatch = bayPlanState.generatedName.match(/(\.[^.]+)$/);
    const extension = extensionMatch ? extensionMatch[1].toLowerCase() : '.xlsx';
    if (extension === '.xls') {
        XLSX.writeFile(bayPlanState.generatedWorkbook, bayPlanState.generatedName, { bookType: 'biff8' });
    } else {
        XLSX.writeFile(bayPlanState.generatedWorkbook, bayPlanState.generatedName);
    }
});

// --- TEUS Summary ---
const excelFile = document.getElementById('excelFile');
const copyButton = document.getElementById('copyButton');
const copyStructuredButton = document.getElementById('copyStructuredButton');
const exportExcelButton = document.getElementById('exportExcelButton');
const saveImageButton = document.getElementById('saveImageButton');

excelFile.addEventListener('change', handleFile, false);
copyButton.addEventListener('click', copyOutput, false);
copyStructuredButton.addEventListener('click', copyStructuredOutput, false);
exportExcelButton.addEventListener('click', exportToExcel, false);
saveImageButton.addEventListener('click', saveAsImage, false);

function containerSizeToTeus(size) {
    const firstDigit = String(size || '').trim()[0];
    if (firstDigit === '4') return 2;
    if (firstDigit === '2') return 1;
    return 0;
}

function updateLabel(type) {
    const selectElement = document.getElementById(`status${type.charAt(0).toUpperCase() + type.slice(1)}`);
    const labelElement = document.getElementById(`label${type.charAt(0).toUpperCase() + type.slice(1)}`);
    if (labelElement && selectElement) {
        const status = selectElement.value;
        labelElement.textContent = (status === 'ETA' || status === 'ETB' || status === 'ETD') ? `${status} CMB` : status;
    }
}

function reGenerateSummary() {
    if (!currentData) return;
    const summaryType = document.getElementById('summaryType').value;
    const getOutputLabel = (statusId) => {
        const status = document.getElementById(statusId).value;
        return (status === 'ETA' || status === 'ETB' || status === 'ETD') ? `${status} CMB` : status;
    };
    const eta = { label: getOutputLabel('statusEta'), time: document.getElementById('etaInput').value.trim() };
    const etb = { label: getOutputLabel('statusEtb'), time: document.getElementById('etbInput').value.trim() };
    const etd = { label: getOutputLabel('statusEtd'), time: document.getElementById('etdInput').value.trim() };
    const outputMessage = generateSummary(currentData.fileName, currentData.jsonData, eta, etb, etd, summaryType);
    document.getElementById('output').innerHTML = outputMessage;
}

function copyOutput() {
    const outputElement = document.getElementById('output');
    const tempDiv = document.createElement('div');
    tempDiv.innerHTML = outputElement.innerHTML.replace(/<[^>]+>/g, '');
    document.body.appendChild(tempDiv);
    navigator.clipboard.writeText(tempDiv.textContent).then(() => {
        copyButton.textContent = '✅ Copied!';
        setTimeout(() => { copyButton.textContent = '📋 Copy Summary'; }, 2000);
    }).catch(() => {
        alert('Failed to copy. Please copy manually.');
    }).finally(() => { document.body.removeChild(tempDiv); });
}

function copyStructuredOutput() {
    if (!currentSummaryData) return;
    let structuredText = '';
    structuredText += `${currentSummaryData.vesselInfo.MV}\n`;
    structuredText += `${currentSummaryData.vesselInfo.V}\n`;
    structuredText += `${currentSummaryData.vesselInfo.ID}\n\n`;
    structuredText += `${currentSummaryData.eta.label}\t${currentSummaryData.eta.time} hrs\n`;
    structuredText += `${currentSummaryData.etb.label}\t${currentSummaryData.etb.time} hrs\n`;
    structuredText += `${currentSummaryData.etd.label}\t${currentSummaryData.etd.time} hrs\n\n`;
    if (currentSummaryData.summaryType === 'FULL_BREAKDOWN') {
        structuredText += 'LINE\t20s\t40s\tCNT\tTEUs\tCMB\n';
    } else {
        structuredText += 'LINE\tTEUs\tCMB\n';
    }
    currentSummaryData.lineArray.forEach((item) => {
        const { code, totals } = item;
        if (currentSummaryData.summaryType === 'FULL_BREAKDOWN') {
            structuredText += `${code}\t${totals.cnts20}\t${totals.cnts40}\t${totals.totalCnts}\t${totals.totalTeus}\t${totals.exportTeus > 0 ? totals.exportTeus : ''}\n`;
        } else {
            structuredText += `${code}\t${totals.totalTeus}\t${totals.exportTeus > 0 ? totals.exportTeus : ''}\n`;
        }
    });
    structuredText += '\n';
    if (currentSummaryData.summaryType === 'FULL_BREAKDOWN') {
        structuredText += `TOTAL\t\t\t${currentSummaryData.grandTotalCnts}\t${currentSummaryData.grandTotalTeus}`;
    } else {
        structuredText += `TOTAL TEUS\t${currentSummaryData.grandTotalTeus}`;
    }
    navigator.clipboard.writeText(structuredText).then(() => {
        copyStructuredButton.textContent = '✅ Copied!';
        setTimeout(() => { copyStructuredButton.textContent = '📊 Copy for Excel'; }, 2000);
    }).catch(() => {
        alert('Failed to copy. Please copy manually.');
    });
}

function exportToExcel() {
    if (!currentSummaryData) return;
    const vesselName = currentSummaryData.vesselInfo.MV.replace('MV.', '').trim() || 'Vessel';
    const vesselVoyage = currentSummaryData.vesselInfo.V.replace('V.', '').trim() || 'Voyage';
    const fileName = `${vesselName}_${vesselVoyage}.xlsx`;
    const workbook = XLSX.utils.book_new();
    const exportData = [];
    exportData.push(['VESSEL INFORMATION']);
    exportData.push(['Vessel Name', currentSummaryData.vesselInfo.MV]);
    exportData.push(['Voyage', currentSummaryData.vesselInfo.V]);
    exportData.push(['Reference', currentSummaryData.vesselInfo.ID]);
    exportData.push([]);
    exportData.push([currentSummaryData.eta.label, currentSummaryData.eta.time]);
    exportData.push([currentSummaryData.etb.label, currentSummaryData.etb.time]);
    exportData.push([currentSummaryData.etd.label, currentSummaryData.etd.time]);
    exportData.push([]);
    exportData.push(['CARGO SUMMARY']);
    if (currentSummaryData.summaryType === 'FULL_BREAKDOWN') {
        exportData.push(['Line', '20s', '40s', 'CNT', 'TEUs', 'CMB']);
    } else {
        exportData.push(['Line', 'TEUs', 'CMB']);
    }
    currentSummaryData.lineArray.forEach((item) => {
        const totals = item.totals;
        if (currentSummaryData.summaryType === 'FULL_BREAKDOWN') {
            exportData.push([item.code, totals.cnts20, totals.cnts40, totals.totalCnts, totals.totalTeus, totals.exportTeus || '']);
        } else {
            exportData.push([item.code, totals.totalTeus, totals.exportTeus || '']);
        }
    });
    exportData.push([]);
    if (currentSummaryData.summaryType === 'FULL_BREAKDOWN') {
        exportData.push(['TOTAL', '', '', currentSummaryData.grandTotalCnts, currentSummaryData.grandTotalTeus, '']);
    } else {
        exportData.push(['TOTAL TEUS', currentSummaryData.grandTotalTeus, '']);
    }
    const worksheet = XLSX.utils.aoa_to_sheet(exportData);
    worksheet['!cols'] = [{ wch: 18 }, { wch: 10 }, { wch: 10 }, { wch: 10 }, { wch: 10 }, { wch: 10 }];
    XLSX.utils.book_append_sheet(workbook, worksheet, 'TEUS Summary');
    XLSX.writeFile(workbook, fileName);
}

function saveAsImage() {
    const outputElement = document.getElementById('output');
    const buttonsDiv = document.querySelector('.output-buttons');
    const originalDisplay = buttonsDiv.style.display;
    buttonsDiv.style.display = 'none';
    html2canvas(outputElement, { scale: 2, useCORS: true }).then((canvas) => {
        buttonsDiv.style.display = originalDisplay;
        const link = document.createElement('a');
        link.download = 'Teus_Summary.png';
        link.href = canvas.toDataURL('image/png');
        link.click();
    }).catch(() => {
        buttonsDiv.style.display = originalDisplay;
        alert('Failed to generate image.');
    });
}

function handleFile(e) {
    const files = e.target.files;
    if (!files.length) return;
    const file = files[0];
    const reader = new FileReader();
    copyButton.style.display = 'inline-flex';
    copyStructuredButton.style.display = 'inline-flex';
    exportExcelButton.style.display = 'inline-flex';
    saveImageButton.style.display = 'inline-flex';
    reader.onload = function(event) {
        const data = new Uint8Array(event.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];
        const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' });
        currentData = { fileName: file.name, jsonData };
        reGenerateSummary();
    };
    reader.readAsArrayBuffer(file);
}

function generateSummary(fileName, data, eta, etb, etd, summaryType) {
    const lineTeusMap = {};
    let grandTotalTeus = 0;
    let grandTotalCnts = 0;
    for (let i = 5; i < data.length; i++) {
        const row = data[i];
        if (!row || row.length < 4) continue;
        const lineCode = String(row[3] || '').trim().toUpperCase();
        const size = String(row[1] || '').trim();
        const ltsStatus = String(row[2] || '').trim().toUpperCase();
        const teus = containerSizeToTeus(size);
        const firstDigit = size[0] || '';
        if (!lineCode || teus === 0) continue;
        if (!lineTeusMap[lineCode]) {
            lineTeusMap[lineCode] = { totalTeus: 0, totalCnts: 0, exportTeus: 0, cnts20: 0, cnts40: 0 };
        }
        lineTeusMap[lineCode].totalTeus += teus;
        lineTeusMap[lineCode].totalCnts += 1;
        grandTotalTeus += teus;
        grandTotalCnts += 1;
        if (firstDigit === '2') lineTeusMap[lineCode].cnts20 += 1;
        if (firstDigit === '4') lineTeusMap[lineCode].cnts40 += 1;
        if (ltsStatus.includes('EXPORT') || ltsStatus.includes('ECPORT')) {
            lineTeusMap[lineCode].exportTeus += teus;
        }
    }
    let lineDataArray = [];
    for (const [code, totals] of Object.entries(lineTeusMap)) {
        let lineStr = '';
        if (summaryType === 'TEUS_ONLY') {
            lineStr = `${code} - ${totals.totalTeus}`;
            if (totals.exportTeus > 0) {
                lineStr += ` <span class="highlight-line">(CMB : ${totals.exportTeus})</span>`;
            }
        } else {
            const cnts20Str = String(totals.cnts20).padStart(3, ' ');
            const cnts40Str = String(totals.cnts40).padStart(3, ' ');
            const totalCntsStr = String(totals.totalCnts).padStart(3, ' ');
            const totalTeusStr = String(totals.totalTeus).padStart(4, ' ');
            lineStr = `${code.padEnd(6, ' ')} - ${cnts20Str} | ${cnts40Str} | ${totalCntsStr} | ${totalTeusStr}`;
            if (totals.exportTeus > 0) {
                lineStr += ` <span class="highlight-line">(CMB : ${totals.exportTeus} Teus)</span>`;
            }
        }
        lineDataArray.push({ code, str: lineStr, totals });
    }
    lineDataArray.sort((a, b) => a.code.localeCompare(b.code));
    const lineSummaries = lineDataArray.map((item) => item.str);
    currentSummaryData = { lineArray: lineDataArray, grandTotalTeus, grandTotalCnts };
    const vesselInfo = {
        MV: data[0] && data[0][2] ? `MV. ${String(data[0][2]).trim()}` : 'MV. Unknown',
        V: data[1] && data[1][2] ? `V. ${String(data[1][2]).trim()}` : 'V. Unknown',
        ID: data[2] && data[2][2] ? String(data[2][2]).trim() : 'ID Unknown',
    };
    let output = `${vesselInfo.MV}\n${vesselInfo.V}\n${vesselInfo.ID}\n\n`;
    output += `${eta.label} - ${eta.time} hrs\n`;
    output += `${etb.label} - ${etb.time} hrs\n`;
    output += `${etd.label} - ${etd.time} hrs\n\n`;
    if (summaryType === 'FULL_BREAKDOWN') {
        output += '--- Line Container & TEUs Summary ---\n';
        output += 'LINE   - 20s | 40s | CNT | TEUS\n';
        output += '------------------------------------\n';
    }
    output += lineSummaries.join('\n');
    output += '\n\n';
    if (summaryType === 'FULL_BREAKDOWN') {
        output += `GRAND TOTAL = <span class="highlight-total">${grandTotalCnts} Cnts / ${grandTotalTeus} Teus</span>`;
    } else {
        output += `TOTAL = <span class="highlight-total">${grandTotalTeus} Teus</span>`;
    }
    currentSummaryData.vesselInfo = vesselInfo;
    currentSummaryData.eta = eta;
    currentSummaryData.etb = etb;
    currentSummaryData.etd = etd;
    currentSummaryData.summaryType = summaryType;
    return output;
}

document.addEventListener('DOMContentLoaded', () => {
    updateLabel('eta');
    updateLabel('etb');
    updateLabel('etd');
    const currentSection = document.querySelector('.page.active');
    if (currentSection) {
        updateBackButtonLabels(currentSection.id);
    }
    if (generateBayBtn) {
        generateBayBtn.addEventListener('click', generateBayStructures);
    }
    if (saveBayButton) {
        saveBayButton.style.display = 'none';
    }
    if (inputRows) {
        inputRows.addEventListener('input', () => {
            const value = parseInt(inputRows.value || '0', 10);
            if (!value || value % 2 !== 0) {
                rowValidation.textContent = '';
                return;
            }
            rowValidation.textContent = 'Number of Rows must be an odd number to support a center row (00).';
        });
    }
    if (loginForm) {
        loginForm.addEventListener('submit', (e) => {
            e.preventDefault();
            alert('Login submitted.');
        });
    }
    if (signupForm) {
        signupForm.addEventListener('submit', (e) => {
            e.preventDefault();
            alert('Sign up submitted.');
        });
    }
});

function padNumber(value) {
    return String(value).padStart(2, '0');
}

function buildBayLabel(index) {
    const bayIndex = index + 1;
    const position = 1 + (bayIndex - 1) * 2;
    if (bayIndex % 2 === 1) {
        return `Bay ${bayIndex} (${padNumber(position)}/${padNumber(position + 1)})`;
    }
    return `Bay ${bayIndex} (${padNumber(position)})`;
}

function validateRowCount(rows) {
    if (rows <= 0) {
        return 'Row count must be greater than zero.';
    }
    if (rows % 2 === 0) {
        return 'Number of Rows must be odd. Container row numbering requires a center row (00).';
    }
    return '';
}

function buildRowLabels(columns) {
    if (columns <= 0) return [];
    const labels = [];
    const center = Math.floor(columns / 2);
    for (let i = 0; i < columns; i += 1) {
        if (i === center) {
            labels.push('00');
        } else if (i > center) {
            labels.push(padNumber(4 * (i - center) - 2));
        } else {
            labels.push(padNumber(4 * (center - i)));
        }
    }
    return labels;
}

function buildTierLabels(count, start, step = 2, reverse = false) {
    const tiers = [];
    for (let i = 0; i < count; i += 1) {
        tiers.push(padNumber(start + i * step));
    }
    return reverse ? tiers.reverse() : tiers;
}

function createBayCard(index, columns, underDeck, onDeck) {
    const card = document.createElement('div');
    card.className = 'bay-card glass-panel';
    card.innerHTML = `
        <div class="bay-title">${buildBayLabel(index)}</div>
    `;
    const bayStructure = document.createElement('div');
    bayStructure.className = 'bay-structure';

    const structureContent = document.createElement('div');
    structureContent.className = 'bay-structure-content';

    const bayCells = document.createElement('div');
    bayCells.className = 'bay-cells';

    const totalColumns = columns + 1;
    const gridTemplateColumns = `repeat(${totalColumns}, minmax(0, 1fr))`;

    function createCell(text, className = 'bay-cell') {
        const cell = document.createElement('div');
        cell.className = className;
        cell.textContent = text;
        return cell;
    }

    function createSlotCell() {
        const cell = document.createElement('div');
        cell.className = 'bay-cell bay-slot';
        cell.addEventListener('click', () => {
            cell.classList.toggle('selected');
        });
        return cell;
    }

    function createRow(cells) {
        const row = document.createElement('div');
        row.className = 'bay-row';
        row.style.gridTemplateColumns = gridTemplateColumns;
        cells.forEach((cell) => row.appendChild(cell));
        return row;
    }

    const rowNumbers = buildRowLabels(columns);
    const headerCells = [createCell('', 'bay-cell bay-header-cell')];
    rowNumbers.forEach((value) => headerCells.push(createCell(value, 'bay-cell row-number')));
    bayCells.appendChild(createRow(headerCells));

    const onDeckLabels = buildTierLabels(onDeck, 80, 2, true);
    onDeckLabels.forEach((value) => {
        const cells = [createCell(value, 'bay-cell tier-label')];
        for (let i = 0; i < columns; i += 1) {
            cells.push(createSlotCell());
        }
        bayCells.appendChild(createRow(cells));
    });

    if (onDeck > 0 && underDeck > 0) {
        const separator = document.createElement('div');
        separator.className = 'deck-separator';
        separator.style.gridColumn = `1 / -1`;
        bayCells.appendChild(separator);
    }

    const underDeckLabels = buildTierLabels(underDeck, 2, 2, true);
    underDeckLabels.forEach((value) => {
        const cells = [createCell(value, 'bay-cell tier-label')];
        for (let i = 0; i < columns; i += 1) {
            cells.push(createSlotCell());
        }
        bayCells.appendChild(createRow(cells));
    });

    structureContent.appendChild(bayCells);
    bayStructure.appendChild(structureContent);
    card.appendChild(bayStructure);
    return card;
}

function generateBayStructures() {
    const bays = Math.max(1, parseInt(inputBays?.value || '1', 10));
    const rows = Math.max(1, parseInt(inputRows?.value || '1', 10));
    const underDeck = Math.max(0, parseInt(inputUnderDeck?.value || '0', 10));
    const onDeck = Math.max(0, parseInt(inputOnDeck?.value || '0', 10));
    if (!bayOutput) return;

    const rowError = validateRowCount(rows);
    if (rowError) {
        if (rowValidation) rowValidation.textContent = rowError;
        bayOutput.innerHTML = '';
        if (saveBayButton) saveBayButton.style.display = 'none';
        return;
    }
    if (rowValidation) rowValidation.textContent = '';

    bayOutput.innerHTML = '';
    for (let i = 0; i < bays; i += 1) {
        const card = createBayCard(i, rows, underDeck, onDeck);
        bayOutput.appendChild(card);
    }
    if (bays === 0) {
        bayOutput.textContent = 'Enter valid bay and tier values and click Generate.';
        if (saveBayButton) saveBayButton.style.display = 'none';
        return;
    }
    if (saveBayButton) saveBayButton.style.display = 'inline-flex';
}


// --- Instruction & templates ---
function downloadInstruction(tool) {
    const instructions = {
        bayplan: 'Bay Plan Instructions:\n1. Select POL and add one or more PODs.\n2. Choose ETB and ETC.\n3. Upload your Excel file.\n4. Click Generate and then Download to save the output file.',
        teus: 'TEUS Summary Instructions:\n1. Choose summary type.\n2. Enter ETA, ETB and ETD values.\n3. Upload your cargo manifest Excel file.\n4. Copy, export or save the report as needed.',
        tdr: 'TDR Generator Instructions:\n1. Upload an Excel file with container details.\n2. Click Convert.\n3. Review the preview and download the .txt file.',
        xml: 'XML Generator Instructions:\n1. Upload an Excel file.\n2. Click Generate XML.\n3. Copy the XML output or review error notes before using it.',
    };
    const title = `${tool.toUpperCase()} Instructions`;
    const content = instructions[tool] || 'Instruction content not available.';
    const doc = new jspdf.jsPDF({ unit: 'pt', format: 'a4' });
    const lines = doc.splitTextToSize(content, 520);
    doc.setFontSize(12);
    doc.text(title, 40, 60);
    doc.text(lines, 40, 90);
    doc.save(`${tool}-instructions.pdf`);
}

function downloadTemplate(tool) {
    const workbook = XLSX.utils.book_new();
    let worksheet;
    if (tool === 'bayplan') {
        worksheet = XLSX.utils.aoa_to_sheet([
            ['Bay Plan Template'],
            ['POL', ''],
            ['POD', ''],
            ['ETB', ''],
            ['ETC', ''],
            [],
            ['Container No', 'Size', 'Line', 'Status', 'Weight', 'Remarks'],
        ]);
    } else if (tool === 'teus') {
        worksheet = XLSX.utils.aoa_to_sheet([
            ['TEUS Summary Template'],
            ['MV', ''],
            ['V', ''],
            ['ID', ''],
            [],
            ['Size', 'LTS Status', 'Line Code', 'Other Data'],
        ]);
    } else if (tool === 'tdr') {
        worksheet = XLSX.utils.aoa_to_sheet([
            ['TDR Template'],
            ['Voyage', 'Container No', 'Status', 'Code01', 'Code02', 'Size', 'Status Code', 'DG', 'UN', 'TEMP', 'Weight', 'POL', 'POD', 'SLPA REF', 'SLOT NO', 'T/I'],
            [],
        ]);
    } else {
        worksheet = XLSX.utils.aoa_to_sheet([
            ['XML Template'],
            ['Container No', 'Type', 'Packages', 'Weight', 'Description', 'CBM'],
            [],
        ]);
    }
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Template');
    XLSX.writeFile(workbook, `${tool}-template.xlsx`);
}

// --- TDR Generator ---
const tdrFile = document.getElementById('tdrFile');
const tdrConvert = document.getElementById('tdrConvert');
const tdrDownload = document.getElementById('tdrDownload');
const tdrStatus = document.getElementById('tdrStatus');
const previewText = document.getElementById('previewText');
let tdrConvertedText = '';

function setStatus(msg) {
    tdrStatus.textContent = msg;
}

function padRight(s, width) {
    s = s == null ? '' : String(s);
    if (s.length >= width) return s.slice(0, width);
    return s + ' '.repeat(width - s.length);
}

function convertRows(rows) {
    const out = [];
    for (let r = 0; r < rows.length; r++) {
        const row = rows[r] || [];
        const voyage = (row[1] || '').toString().trim();
        if (!voyage || /^voyage/i.test(voyage)) continue;
        const cntNo = (row[2] || '').toString().trim();
        const status = (row[3] || '').toString().trim();
        const code01 = (row[4] || '').toString().trim();
        const code02 = (row[5] || '').toString().trim();
        const size = (row[6] || '').toString().trim();
        const statusCodeRaw = (row[7] || '').toString().trim();
        const dg = (row[8] || '').toString().trim();
        const un = (row[9] || '').toString().trim();
        const temp = (row[10] || '').toString().trim();
        const weight = (row[11] || '').toString().trim();
        const pol = (row[12] || '').toString().trim();
        const pod = (row[13] || '').toString().trim();
        const slpaRef = (row[14] || '').toString().trim();
        const slotNumber = (row[15] || '').toString().trim();
        const ti = (row[16] || '').toString().trim();
        const voyageField = padRight(voyage, 12);
        const cntClean = cntNo.replace(/-/g, ' ');
        const cntField = padRight(cntClean, 19);
        const statusField = padRight(status, 4);
        const code01Field = padRight(code01, 3);
        const code02Field = padRight(code02, 3);
        const sizeField = padRight(size, 5);
        const scRaw = statusCodeRaw.replace(/\s+/g, '').toUpperCase();
        const statusCodeField = scRaw.length >= 2 ? `${scRaw[0]} ${scRaw[1]}` : padRight(scRaw, 3);
        const dgField = padRight(dg, 4);
        const unField = padRight(un, 4);
        const tempField = padRight(temp, 7);
        const weightDigits = weight.replace(/[^0-9]/g, '');
        const weightField = weightDigits ? weightDigits.padStart(6, '0') : ' '.repeat(6);
        const polField = padRight(pol, 5);
        const podField = padRight(pod, 5);
        const slpaField = padRight(slpaRef, 12);
        const slotField = padRight(slotNumber, 7);
        const tiField = padRight(ti, 1);
        out.push(voyageField + cntField + statusField + code01Field + code02Field + sizeField + statusCodeField + dgField + unField + tempField + weightField + polField + podField + slpaField + slotField + tiField);
    }
    return out.join('\n');
}

function handleTdrFileUpload() {
    const file = tdrFile.files[0];
    if (!file) {
        setStatus('Please select a file first.');
        return;
    }
    setStatus(`Reading file: ${file.name}`);
    const reader = new FileReader();
    reader.onload = function (e) {
        try {
            setStatus('Parsing workbook...');
            const data = e.target.result;
            const wb = XLSX.read(data, { type: 'array' });
            const first = wb.SheetNames[0];
            const sheet = wb.Sheets[first];
            const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
            setStatus('Converting rows...');
            const text = convertRows(rows);
            previewText.value = text;
            tdrConvertedText = text;
            tdrDownload.disabled = text.trim().length === 0;
            tdrDownload.classList.toggle('disabled', text.trim().length === 0);
            setStatus('Conversion finished. Preview updated.');
        } catch (err) {
            setStatus('Error: ' + (err && err.message ? err.message : String(err)));
        }
    };
    reader.onerror = function () {
        setStatus('File read error');
    };
    reader.readAsArrayBuffer(file);
}

function downloadTdrTextFile() {
    if (!tdrConvertedText.trim()) {
        setStatus('No content to download');
        return;
    }
    const blob = new Blob([tdrConvertedText], { type: 'text/plain' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'tdr-output.txt';
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    setStatus('File downloaded');
}

tdrConvert.addEventListener('click', handleTdrFileUpload);
tdrDownload.addEventListener('click', downloadTdrTextFile);

// --- XML Generator ---
const xmlFile = document.getElementById('xmlFile');
const xmlGenerate = document.getElementById('xmlGenerate');
const xmlCopy = document.getElementById('xmlCopy');
const xmlOutput = document.getElementById('xmlOutput');
const xmlMessage = document.getElementById('xmlMessage');
const xmlErrors = document.getElementById('xmlErrors');
const xmlNotes = document.getElementById('xmlNotes');

function cleanDescription(text) {
    if (!text) return '';
    if (text.includes('&') || text.includes('@')) {
        specialCharDetected = true;
    }
    return text.replace(/&/g, 'AND').replace(/@/g, 'AT').trim();
}

let specialCharDetected = false;
let duplicateDetected = false;
let zeroPackageDetected = false;

function generateXML() {
    specialCharDetected = false;
    duplicateDetected = false;
    zeroPackageDetected = false;
    const file = xmlFile.files[0];
    xmlErrors.innerHTML = '';
    xmlNotes.innerHTML = '';
    xmlMessage.innerText = '';
    if (!file) {
        alert('Please upload Excel file');
        return;
    }
    const reader = new FileReader();
    reader.onload = function (e) {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        const json = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
        let xmlOutputText = '';
        let totalPackages = 0;
        let totalWeight = 0;
        let totalCBM = 0;
        let containerCount = 0;
        const descriptionMap = {};
        const errors = [];
        const containerSet = new Set();
        for (let i = 2; i < json.length; i++) {
            if (!json[i] || !json[i][1]) continue;
            const rowNumber = i + 1;
            const ctn = (json[i][1] || '').toString().trim();
            const typeRaw = (json[i][2] || '').toString().trim();
            const packages = parseInt(json[i][3]) || 0;
            const weight = parseFloat(json[i][4]) || 0;
            const descRaw = (json[i][5] || '').toString();
            const cbm = parseFloat(json[i][6]) || 0;
            if (containerSet.has(ctn)) {
                duplicateDetected = true;
                errors.push(`Row ${rowNumber} - Duplicate Container: ${ctn}`);
                continue;
            }
            containerSet.add(ctn);
            if (packages === 0) {
                zeroPackageDetected = true;
                errors.push(`Row ${rowNumber} - ZERO Packages: ${ctn}`);
            }
            const desc = cleanDescription(descRaw);
            let type = '';
            if (['20','20FT','20GP'].includes(typeRaw)) {
                type = '20GP';
            } else if (['40','40FT','45G0'].includes(typeRaw)) {
                type = '45G0';
            } else {
                errors.push(`Row ${rowNumber} - Invalid Container Type: ${typeRaw}`);
                continue;
            }
            containerCount++;
            totalPackages += packages;
            totalWeight += weight;
            totalCBM += cbm;
            xmlOutputText += `<ctn_segment>\n<Ctn_reference>${ctn}</Ctn_reference>\n<Number_of_packages>${packages}</Number_of_packages>\n<Type_of_container>${type}</Type_of_container>\n<Empty_Full>01</Empty_Full>\n<Marks1/>\n</ctn_segment>\n`;
            if (!descriptionMap[desc]) descriptionMap[desc] = [];
            descriptionMap[desc].push(ctn);
        }
        if (errors.some((e) => e.includes('Invalid Container Type') || e.includes('Duplicate'))) {
            let errorHTML = '<div class="status-box error-box"><b>Critical Errors Found:</b><br>';
            errors.forEach((err) => {
                if (err.includes('Invalid') || err.includes('Duplicate')) errorHTML += `${err}<br>`;
            });
            errorHTML += '</div>';
            xmlErrors.innerHTML = errorHTML;
            xmlOutput.value = '';
            return;
        }
        let goodsDescription = 'TS CARGO TO MALE VIA CMB\n';
        Object.keys(descriptionMap).forEach((desc) => {
            goodsDescription += `${desc} - ${descriptionMap[desc].join(', ')}\n`;
        });
        const formattedCBM = totalCBM > 0 ? totalCBM.toFixed(2) : '00.00';
        xmlOutputText += `<Goods_segment>\n<Number_of_packages>${totalPackages}</Number_of_packages>\n<Package_type_code>PK</Package_type_code>\n<Gross_mass>${totalWeight.toFixed(2)}</Gross_mass>\n<Shipping_marks></Shipping_marks>\n<Goods_description>${goodsDescription}</Goods_description>\n<Volume_in_cubic_meters>${formattedCBM}</Volume_in_cubic_meters>\n<Num_of_ctn_for_this_bol>${String(containerCount).padStart(2,'0')}</Num_of_ctn_for_this_bol>\n<Information/>\n</Goods_segment>`;
        xmlOutput.value = xmlOutputText;
        let notes = '';
        if (specialCharDetected) notes += '• & replaced with AND and @ replaced with AT.<br>';
        if (zeroPackageDetected) notes += '• Some containers have ZERO packages. Please verify.<br>';
        if (notes) xmlNotes.innerHTML = `<div class="status-box note-box"><b>Notes:</b><br>${notes}</div>`;
        xmlMessage.innerText = 'XML Generated Successfully';
    };
    reader.readAsArrayBuffer(file);
}

function copyXML() {
    if (!xmlOutput.value) {
        alert('No XML to copy');
        return;
    }
    navigator.clipboard.writeText(xmlOutput.value);
    xmlMessage.innerText = 'XML Copied to Clipboard';
}

xmlGenerate.addEventListener('click', generateXML);
xmlCopy.addEventListener('click', copyXML);

// Initialize default section
showSection('home-page', false);
