let globalData1 = [];
let globalData2 = [];

function formatDate(date) {
    const d = new Date(date);
    if (isNaN(d)) return date;
    return `${String(d.getDate()).padStart(2,'0')}/${String(d.getMonth()+1).padStart(2,'0')}/${d.getFullYear()}`;
}

function readFile(fileNumber) {
    const fileInput = document.getElementById(`fileInput${fileNumber}`);
    if (!fileInput.files.length) return alert("Please select a file");

    const file = fileInput.files[0];
    const reader = new FileReader();

    reader.onload = e => {
        const data = e.target.result;
        const workbook = XLSX.read(
            file.name.endsWith(".csv") ? new Uint8Array(data) : data,
            { type: file.name.endsWith(".csv") ? "array" : "binary" }
        );

        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        let json = XLSX.utils.sheet_to_json(sheet, { defval:"", raw:false });

        const dateCols = Object.keys(json[0] || {}).filter(c =>
            c.toLowerCase().includes("date") || c.toLowerCase().includes("rsd")
        );

        json = json.map(r => {
            dateCols.forEach(c => r[c] && (r[c] = formatDate(r[c])));
            return r;
        });

        if (fileNumber === 1) {
            globalData1 = json;
            renderTable(json,1);
            renderSmallTable(json,1);
        } else {
            globalData2 = json;
            renderTable(json,2);
            renderSmallTable(json,2);
            highlightMissingRows();
            updateAnalysisColumn();
        }
    };

    file.name.endsWith(".csv")
        ? reader.readAsArrayBuffer(file)
        : reader.readAsBinaryString(file);
}

function renderTable(data,n){
    const t = document.querySelector(`#dataTable${n}`);
    t.tHead.innerHTML = "";
    t.tBodies[0].innerHTML = "";

    const hr = t.tHead.insertRow();
    Object.keys(data[0]).forEach(k => hr.insertCell().outerHTML = `<th>${k}</th>`);
    if (n === 2) hr.insertCell().outerHTML = "<th>Analysis</th>";

    data.forEach(r => {
        const tr = t.tBodies[0].insertRow();
        Object.values(r).forEach(v => tr.insertCell().innerText = v);
    });
}

function renderSmallTable(data,n){
    document.getElementById(`smallTableContainer${n}`).style.display = "block";
    const t = document.getElementById(`smallTable${n}`);
    t.tHead.innerHTML = "";
    t.tBodies[0].innerHTML = "";

    const cols = ["Référence","Quantité","RSD"];
    const hr = t.tHead.insertRow();
    cols.forEach(c => hr.insertCell().outerHTML = `<th>${c}</th>`);

    data.forEach(r => {
        const tr = t.tBodies[0].insertRow();
        cols.forEach(c => {
            const k = Object.keys(r).find(x => x.toLowerCase().includes(c.toLowerCase()));
            tr.insertCell().innerText = k ? r[k] : "";
        });
    });
}

function highlightMissingRows(){
    const r1 = [...document.querySelectorAll("#smallTable1 tbody tr")];
    document.querySelectorAll("#smallTable2 tbody tr").forEach(r2 => {
        const match = r1.some(r1 =>
            r1.cells[0].innerText === r2.cells[0].innerText &&
            r1.cells[1].innerText === r2.cells[1].innerText &&
            r1.cells[2].innerText === r2.cells[2].innerText
        );
        if (!match) r2.classList.add("highlight");
    });
}

function updateAnalysisColumn(){
    const smallTable1Rows = [...document.querySelectorAll("#smallTable1 tbody tr")];
    const smallTable2Rows = [...document.querySelectorAll("#smallTable2 tbody tr")];

    const countSmallTable1 = {};
    smallTable1Rows.forEach(r => {
        const ref = r.cells[0].innerText;
        countSmallTable1[ref] = (countSmallTable1[ref] || 0) + 1;
    });

    const countTable2 = {};
    smallTable2Rows.forEach(r => {
        const ref = r.cells[0].innerText;
        countTable2[ref] = (countTable2[ref] || 0) + 1;
    });

    document.querySelectorAll("#dataTable2 tbody tr").forEach((row, i) => {
        const isAnomalie = smallTable2Rows[i].classList.contains("highlight");

        if (!isAnomalie) {
            row.insertCell().innerText = "yes";
            return;
        }

        const ref2 = smallTable2Rows[i].cells[0].innerText;
        const qty2 = smallTable2Rows[i].cells[1].innerText;
        const rsd2 = smallTable2Rows[i].cells[2].innerText;

        if ((countTable2[ref2] || 0) <= (countSmallTable1[ref2] || 0)) {
            row.insertCell().innerText = "anomalie";
            return;
        }

        const sameRefRows = smallTable1Rows.filter(r1 => r1.cells[0].innerText === ref2);

        const shouldCheckWithClient = sameRefRows.some(r1 => {
            const qty1 = r1.cells[1].innerText;
            const rsd1 = r1.cells[2].innerText;

            return (qty1 === qty2 && rsd1 !== rsd2) || (rsd1 === rsd2 && qty1 !== qty2);
        });

        row.insertCell().innerText = shouldCheckWithClient
            ? "Client likely updated the RSD or the quantity"
            : "anomalie";
    });
}

function downloadTable2AsExcel(){
    XLSX.writeFile(
        XLSX.utils.table_to_book(dataTable2),
        "Table2_Final.xlsx"
    );
}
