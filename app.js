const FILE_PATH = 'data.xlsx';
const POLL_INTERVAL = 3000; // 3 seconds for better reactivity
let lastEtag = null;
let lastModified = null;

const statusBadge = document.getElementById('status-badge');
const statusText = document.getElementById('status-text');
const container = document.getElementById('excel-data-container');
const formulaInput = document.querySelector('.formula-input input');
const cellAddressDisplay = document.querySelector('.cell-address');

function setStatus(type, message) {
    statusBadge.className = 'status-indicator ' + type;
    statusText.innerText = message;
}

async function fetchExcel() {
    try {
        const response = await fetch(FILE_PATH + '?t=' + new Date().getTime(), {
            method: 'GET',
            headers: { 'Cache-Control': 'no-cache' }
        });

        if (!response.ok) throw new Error('File not found');

        const currentEtag = response.headers.get('ETag');
        const currentModified = response.headers.get('Last-Modified');

        if (currentModified === lastModified && currentEtag === lastEtag && lastModified !== null) {
            setStatus('success', 'Ready');
            return;
        }

        lastEtag = currentEtag;
        lastModified = currentModified;

        setStatus('loading', 'Updating...');

        const data = await response.arrayBuffer();
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];

        const html = XLSX.utils.sheet_to_html(worksheet);
        renderTable(html);
        setStatus('success', 'Refreshed at ' + new Date().toLocaleTimeString());

    } catch (error) {
        console.error(error);
        setStatus('error', 'Sync Error');
    }
}

function renderTable(html) {
    container.innerHTML = html;
    const table = container.querySelector('table');
    if (table) {
        // Simple cell selection simulation
        table.addEventListener('click', (e) => {
            const cell = e.target.closest('td, th');
            if (cell) {
                // Clear previous selection
                table.querySelectorAll('.selected-cell').forEach(c => c.classList.remove('selected-cell'));
                cell.classList.add('selected-cell');

                formulaInput.value = cell.innerText;
                cellAddressDisplay.innerText = cell.getAttribute('id') || 'Cell';
            }
        });

        // Add Excel-like styling to first row
        const firstRow = table.querySelector('tr');
        if (firstRow) {
            firstRow.classList.add('excel-header-row');
        }
    }
}

// Start
fetchExcel();
setInterval(fetchExcel, POLL_INTERVAL);
