document.addEventListener('DOMContentLoaded', function() {
    // --- STATE MANAGEMENT VARIABLES ---
    let creatorName = "N/A";
    let loadedFile = null;

    // --- INITIALIZATION: CHECK LOGIN STATUS ---
    checkLoginStatus();

    // --- EVENT LISTENERS FOR BUTTONS ---
    document.getElementById('loginBtn').addEventListener('click', handleLogin);
    document.getElementById('logoutBtn').addEventListener('click', handleLogout);
    
    document.getElementById('createRosterBtn').addEventListener('click', openRosterInNewTab);
    
    document.getElementById('unifiedGenerateBtn').addEventListener('click', () => {
        const rosterDate = document.getElementById('rosterDate').value;
        const flstData = document.getElementById('flstData').value.trim();
        const session = document.getElementById('shiftSelector').value;

        let errorMessages = [];
        if (!rosterDate) errorMessages.push("Please select a date.");
        if (!session) errorMessages.push("Please select a session.");
        if (flstData === '' && document.getElementById('rosterBodyDom').innerHTML === "") errorMessages.push("Please copy and paste Flight Data.");
        
        // Note: Check if data is already generated if no file is present
        if (document.getElementById('rosterBodyDom').innerHTML === "" && !loadedFile) {
             errorMessages.push("Please upload the Duty Plan (XLSX file) or ensure data is generated.");
        }

        if (errorMessages.length > 0 && document.getElementById('rosterBodyDom').innerHTML === "") {
            alert("Issues:\n- " + errorMessages.join('\n- '));
            return; 
        }
        
        // Only process if inputs changed or grids are empty
        if(flstData) processData();
        if(loadedFile) processExcel();
        
        saveGeneratedContent(); // Explicit save after generation
    });

    // --- EVENT LISTENERS FOR AUTO-SAVING ---
    // Save Input Fields automatically
    const inputsToSave = ['rosterDate', 'shiftSelector', 'flstData'];
    inputsToSave.forEach(id => {
        document.getElementById(id).addEventListener('input', (e) => {
            localStorage.setItem(id, e.target.value);
        });
    });

    // Save Table/Grid Changes (Using Event Delegation)
    const rosterGeneratorEl = document.getElementById('dutyRosterGenerator');
    const dutyPlanGeneratorEl = document.getElementById('dutyPlanGenerator');

    // Monitor changes in the generated tables and grids to save state
    [rosterGeneratorEl, dutyPlanGeneratorEl].forEach(container => {
        container.addEventListener('input', () => saveGeneratedContent());
        container.addEventListener('click', (e) => {
            if (e.target.classList.contains('btn-add') || e.target.classList.contains('btn-delete')) {
                setTimeout(saveGeneratedContent, 100);
            }
        });
    });
    
    // Roster Table Logic (Add/Remove/Format)
    rosterGeneratorEl.addEventListener('click', (e) => {
        if (e.target.classList.contains('btn-add')) addManualRow(e.target);
        if (e.target.classList.contains('btn-delete')) {
            e.target.closest('tr').remove();
            saveGeneratedContent();
        }
    });
    
    rosterGeneratorEl.addEventListener('input', (e) => {
        if (e.target.dataset.type === 'time-format') autoFormatTime(e.target);
    });

    rosterGeneratorEl.addEventListener('blur', (e) => {
        const target = e.target;
        if(target.dataset.type === 'time-format') {
            const tbody = target.closest('tbody');
            if(tbody) sortTableByTime(tbody);
            saveGeneratedContent();
        }
        if(target.dataset.type === 'flight-number-input') {
            updateTrimMan(target);
            saveGeneratedContent();
        }
    }, true);

    document.getElementById('fileInput').addEventListener('change', handleFileSelect);

    // --- CORE FUNCTIONS ---

    function handleLogin() {
        const nameInput = document.getElementById('creatorName').value.trim();
        if (!nameInput) {
            alert("Please enter your name.");
            return;
        }
        creatorName = nameInput;
        localStorage.setItem('isLoggedIn', 'true');
        localStorage.setItem('creatorName', creatorName);
        
        showPage('creationPage');
    }

    function handleLogout() {
        if(confirm("Are you sure? This will delete all saved data.")) {
            localStorage.clear();
            location.reload(); 
        }
    }

    function checkLoginStatus() {
        const isLoggedIn = localStorage.getItem('isLoggedIn');
        if (isLoggedIn === 'true') {
            // Restore Data
            creatorName = localStorage.getItem('creatorName') || "N/A";
            
            document.getElementById('rosterDate').value = localStorage.getItem('rosterDate') || "";
            document.getElementById('shiftSelector').value = localStorage.getItem('shiftSelector') || "";
            document.getElementById('flstData').value = localStorage.getItem('flstData') || "";

            // Restore Generated Grids (HTML)
            const savedDomBody = localStorage.getItem('rosterBodyDom');
            const savedIntBody = localStorage.getItem('rosterBodyInt');
            const savedDomGrid = localStorage.getItem('domGrid');
            const savedIntGrid = localStorage.getItem('intGrid');

            if (savedDomBody) document.getElementById('rosterBodyDom').innerHTML = savedDomBody;
            if (savedIntBody) document.getElementById('rosterBodyInt').innerHTML = savedIntBody;
            if (savedDomGrid) document.getElementById('domGrid').innerHTML = savedDomGrid;
            if (savedIntGrid) document.getElementById('intGrid').innerHTML = savedIntGrid;

            // Re-attach input values to the DOM elements
            restoreInputValues('rosterBodyDom');
            restoreInputValues('rosterBodyInt');
            restoreInputValues('domGrid');
            restoreInputValues('intGrid');

            showPage('creationPage');
        } else {
            showPage('welcomePage');
        }
    }

    function showPage(pageId) {
        document.querySelectorAll('.page').forEach(p => p.style.display = 'none');
        document.getElementById(pageId).style.display = 'block';
    }

    // Capture current input values into HTML attributes before saving to LocalStorage
    function saveGeneratedContent() {
        bakeInputValues('rosterBodyDom');
        bakeInputValues('rosterBodyInt');
        bakeInputValues('domGrid');
        bakeInputValues('intGrid');

        localStorage.setItem('rosterBodyDom', document.getElementById('rosterBodyDom').innerHTML);
        localStorage.setItem('rosterBodyInt', document.getElementById('rosterBodyInt').innerHTML);
        localStorage.setItem('domGrid', document.getElementById('domGrid').innerHTML);
        localStorage.setItem('intGrid', document.getElementById('intGrid').innerHTML);
    }

    // Helper: Puts the JavaScript .value into the HTML value="" attribute
    function bakeInputValues(containerId) {
        const container = document.getElementById(containerId);
        if(!container) return;
        const inputs = container.querySelectorAll('input');
        inputs.forEach(input => {
            input.setAttribute('value', input.value);
        });
    }

    // Helper: Puts the HTML value="" attribute back into the JavaScript .value property
    function restoreInputValues(containerId) {
        const container = document.getElementById(containerId);
        if(!container) return;
        const inputs = container.querySelectorAll('input');
        inputs.forEach(input => {
            if (input.hasAttribute('value')) {
                input.value = input.getAttribute('value');
            }
        });
    }

    // --- EXISTING LOGIC ---

    function handleFileSelect(e) {
        loadedFile = e.target.files[0];
        document.getElementById('uploadStatus').textContent = loadedFile ? `'${loadedFile.name}' selected.` : '';
    }

    function addManualRow(btn) {
        const newRow = document.createElement('tr');
        newRow.innerHTML = `<td><button class="btn-add">+</button></td>
            <td><input type="text" placeholder="BAY"></td>
            <td><input type="text" placeholder="PL" style="width: 50px; text-align: center;"></td>
            <td><div class="prefixed-input"><span>BS-</span><input type="text" placeholder="000" data-type="flight-number-input"></div></td>
            <td><input type="text" placeholder="SEC"></td>
            <td><input type="text" placeholder="XXX"></td>
            <td><input type="text" placeholder="HH:MM" data-type="time-format"></td>
            <td class="trim-man-cell"><input type="text" placeholder="TRIM MAN" style="text-align: center;"></td>
            <td><input type="text" placeholder="GOLF 7" style="text-align: center;"></td>
            <td><button class="btn-delete">X</button></td>`;
        btn.closest('tr').after(newRow);
        saveGeneratedContent();
    }

    function updateTrimMan(input) {
        const flightNumberStr = input.value.replace(/[^0-9]/g, '');
        const flightNumberInt = parseInt(flightNumberStr, 10);
        const row = input.closest('tr');
        const cell = row.querySelector('.trim-man-cell');
        
        if (!cell || !flightNumberStr) {
            row.style.backgroundColor = ''; 
            return;
        }
        
        const isEven = !isNaN(flightNumberInt) && flightNumberInt % 2 === 0;
        row.style.backgroundColor = isEven ? '#D3D3D3' : ''; 
        
        if (isEven) { 
            cell.innerHTML = 'N/A'; cell.style.cssText = 'text-align:center;color:#888;';
        } else if (!cell.querySelector('input')) { 
            cell.innerHTML = '<input type="text" placeholder="TRIM MAN" style="text-align: center;">'; cell.style.cssText = ''; 
        }
    }

    function autoFormatTime(input) {
        let val = input.value.replace(/[^0-9]/g, '').slice(0, 4);
        if (val.length > 2) val = `${val.slice(0, 2)}:${val.slice(2)}`;
        input.value = val;
    }
    
    function sortTableByTime(tbody) {
        const rows = Array.from(tbody.rows);
        rows.sort((a, b) => {
            const timeA = a.querySelector('[data-type="time-format"]')?.value.replace(':', '') || '9999';
            const timeB = b.querySelector('[data-type="time-format"]')?.value.replace(':', '') || '9999';
            return parseInt(timeA) - parseInt(timeB);
        }).forEach(row => tbody.appendChild(row));
    }

    function processData() {
        const internationalDurations = { 'DXB':{h:5,m:0},'AUH':{h:5,m:0},'SHJ':{h:5,m:30},'DOH':{h:5,m:0},'MCT':{h:5,m:0},'RUH':{h:6,m:0},'JED':{h:6,m:0},'SIN':{h:4,m:45},'CAN':{h:6,m:0},'MAA':{h:2,m:50},'KUL':{h:5,m:0},'MLE':{h:4,m:15},'BKK':{h:4,m:20},'CCU':{h:1,m:30} };
        const domesticOrigins = ['CGP', 'RJH', 'SPD', 'CXB', 'JSR', 'ZYL'];
        
        function calculateArrivalTime(departureTime, addHours, addMinutes) {
            const timeParts = departureTime.split(':');
            if (timeParts.length !== 2) return departureTime; 
            const hours = parseInt(timeParts[0], 10), minutes = parseInt(timeParts[1], 10);
            if (isNaN(hours) || isNaN(minutes)) return departureTime;
            const departureDate = new Date();
            departureDate.setHours(hours, minutes, 0, 0);
            departureDate.setHours(departureDate.getHours() + addHours);
            departureDate.setMinutes(departureDate.getMinutes() + addMinutes);
            const newHours = String(departureDate.getHours()).padStart(2, '0');
            const newMinutes = String(departureDate.getMinutes()).padStart(2, '0');
            return `${newHours}:${newMinutes}`;
        }

        const rawData = document.getElementById('flstData').value.toUpperCase();
        const shift = document.getElementById('shiftSelector').value;
        const rosterBodyDom = document.getElementById('rosterBodyDom');
        const rosterBodyInt = document.getElementById('rosterBodyInt');
        
        rosterBodyDom.innerHTML = '';
        rosterBodyInt.innerHTML = '';
        let flights = [];

        rawData.trim().split('\n').forEach(line => {
            const parts = line.trim().split(/\s+/);
            if (parts.length > 10 && parts[1] === 'BS') {
                const fltNumRaw = parts[2], flightNumber = parseInt(fltNumRaw, 10), dest = parts[4];
                const origin = (dest === 'DAC') ? parts[3] : dest;
                let time = parts[6];
                
                const isEven = !isNaN(flightNumber) && flightNumber % 2 === 0;
                if (isEven) {
                    if (internationalDurations[origin]) {
                        const duration = internationalDurations[origin];
                        time = calculateArrivalTime(time, duration.h, duration.m);
                    } else if (domesticOrigins.includes(origin)) {
                        time = calculateArrivalTime(time, 0, 50);
                    }
                }
                
                let sec = (dest === 'DAC') ? origin : dest;
                const timeNum = parseInt(time.replace(':', ''), 10);
                const show = (shift === 'MORNING' && timeNum <= 1430) || (shift === 'EVENING' && timeNum >= 1400);
                let pl = parts[13] || '';

                if (show) flights.push({ parts, fltNumRaw, time, timeNum, sec, pl });
            }
        });

        flights.sort((a, b) => a.timeNum - b.timeNum).forEach(f => {
            const flightNumberInt = parseInt(f.fltNumRaw, 10);
            const isEven = !isNaN(flightNumberInt) && flightNumberInt % 2 === 0;
            const acReg = f.parts[10].startsWith('S2-') ? f.parts[10].substring(3) : f.parts[10];
            const isDomestic = domesticOrigins.includes(f.sec) || domesticOrigins.includes(f.parts[3]);
            const targetBody = isDomestic ? rosterBodyDom : rosterBodyInt;
            
            const newRow = targetBody.insertRow();
            if (isEven) newRow.style.backgroundColor = '#D3D3D3'; 
            
            newRow.innerHTML = `<td><button class="btn-add">+</button></td>
                <td><input type="text" placeholder="BAY"></td>
                <td><input type="text" value="${f.pl}" style="width: 50px; text-align: center;"></td>
                <td><div class="prefixed-input"><span>BS-</span><input type="text" value="${f.fltNumRaw}" data-type="flight-number-input"></div></td>
                <td><input type="text" value="${f.sec}"></td>
                <td><input type="text" value="${acReg}"></td>
                <td><input type="text" value="${f.time}" data-type="time-format"></td>
                ${isEven ? '<td class="trim-man-cell" style="text-align:center;color:#888;">N/A</td>' : '<td class="trim-man-cell"><input type="text" placeholder="TRIM MAN" style="text-align: center;"></td>'}
                <td><input type="text" placeholder="GOLF 7" style="text-align: center;"></td>
                <td><button class="btn-delete">X</button></td>`;
        });

        saveGeneratedContent(); 
    }

    async function processExcel() {
        const statusEl = document.getElementById('uploadStatus');
        if (!loadedFile) return;
        statusEl.textContent = 'Processing...';
        try {
            const data = await loadedFile.arrayBuffer();
            const workbook = XLSX.read(data, { type: "array" });
            const worksheet = workbook.Sheets[workbook.SheetNames[0]];

            const getCellValue = (cellAddress) => {
                const cell = worksheet[cellAddress];
                return cell ? cell.v : undefined;
            };

            const getRangeValues = (startCell, endCell) => {
                const range = XLSX.utils.decode_range(`${startCell}:${endCell}`);
                const values = [];
                for (let R = range.s.r; R <= range.e.r; ++R) {
                    for (let C = range.s.c; C <= range.e.c; ++C) {
                        const cellAddress = XLSX.utils.encode_cell({ c: C, r: R });
                        const cellValue = getCellValue(cellAddress);
                        if (cellValue) values.push(cellValue);
                    }
                }
                return values;
            };

            // MODIFICATION: ADDED SPECIAL INSTRUCTION (COLUMN L)
            const domesticAssignments = [
                { title: 'INCHARGE', staff: [getCellValue('C22')].filter(Boolean) },
                { title: 'COUNTER', staff: [getCellValue('D21'), ...getRangeValues('D22', 'D27')].filter(Boolean) },
                { title: 'GATE', staff: [getCellValue('E21'), ...getRangeValues('E22', 'E27')].filter(Boolean) },
                { title: 'LOAD CONTROL', staff: getRangeValues('F22', 'F27') },
                { title: 'RAMP', staff: [getCellValue('G21'), ...getRangeValues('G22', 'G27')].filter(Boolean) },
                { title: 'ARRIVAL', staff: getRangeValues('H22', 'H27') },
                { title: 'DOC CHECK AND FLIGHT CLOSE', staff: getRangeValues('I22', 'I27') },
                { title: 'CHECKLIST', staff: getRangeValues('J22', 'J27') },
                { title: 'VIP', staff: getRangeValues('K22', 'K27') },
                { title: 'SPECIAL INSTRUCTION', staff: getRangeValues('L22', 'L27') }
            ].filter(pos => pos.staff && pos.staff.length > 0);

            const internationalAssignments = [
                { title: 'INCHARGE', staff: [getCellValue('C5')].filter(Boolean) },
                { title: 'COUNTER', staff: [getCellValue('D4'), ...getRangeValues('D5', 'D16')].filter(Boolean) },
                { title: 'GATE', staff: [getCellValue('E4'), ...getRangeValues('E5', 'E16')].filter(Boolean) },
                { title: 'LOAD CONTROL', staff: getRangeValues('F5', 'F16') },
                { title: 'RAMP', staff: [getCellValue('G4'), ...getRangeValues('G5', 'G16')].filter(Boolean) },
                { title: 'ARRIVAL', staff: getRangeValues('H5', 'H16') },
                { title: 'DOC CHECK AND FLIGHT CLOSE', staff: getRangeValues('I5', 'I16') },
                { title: 'CHECKLIST', staff: getRangeValues('J5', 'J16') },
                { title: 'ULD', staff: getRangeValues('K5', 'K16') },
                { title: 'TRANSIT DESK', staff: getRangeValues('L5', 'L16') },
                { title: 'EZFW', staff: getRangeValues('M5', 'M16') },
                { title: 'AUTO MOTION', staff: getRangeValues('N5', 'N16') }
            ].filter(pos => pos.staff && pos.staff.length > 0);

            populateGrids({ domestic: domesticAssignments, international: internationalAssignments });
            statusEl.textContent = `Generated from '${loadedFile.name}'.`;
            
            saveGeneratedContent();

        } catch (err) { 
            console.error("Error processing Excel file:", err);
            statusEl.textContent = 'Error parsing file.'; 
        }
    }

    function populateGrids({ domestic, international }) {
        const domGrid = document.getElementById('domGrid');
        const intGrid = document.getElementById('intGrid');
        domGrid.innerHTML = ''; intGrid.innerHTML = '';
        domestic.forEach(pos => domGrid.appendChild(createPositionCard(pos)));
        international.forEach(pos => intGrid.appendChild(createPositionCard(pos)));
    }

    function createPositionCard({ title, staff }) {
        const isManager = title.toUpperCase().includes('INCHARGE');
        if (isManager) title = 'DUTY MANAGER';
        const card = document.createElement('div'); 
        card.className = 'position-card ' + (isManager ? 'position-card-manager' : '');
        card.innerHTML = `<div class="pos-title">${title}</div><div class="names"></div>`;
        const namesContainer = card.querySelector('.names');
        const staffToDisplay = isManager ? staff.slice(0, 1) : staff;
        
        const upperCaseTitle = title.toUpperCase();
        const isSupervisorPosition = ['COUNTER', 'GATE', 'RAMP'].some(p => upperCaseTitle.includes(p));

        staffToDisplay.forEach((s, index) => {
            const isSupervisor = isSupervisorPosition && index === 0;
            const style = isSupervisor ? ' style="font-weight: bold;"' : '';
            const supervisorText = isSupervisor ? ' (SUP)' : '';
            const nameValue = `${s}${supervisorText}`;
            // Added placeholder=${title} to satisfy "watermark" request
            namesContainer.innerHTML += `<div class="name-item"><input type="text" value="${nameValue}" placeholder="${title}" ${style}></div>`;
        });
        return card;
    }

    function openRosterInNewTab() {
        saveGeneratedContent(); 
        const rosterHTML = generateResultContent();
        const newTab = window.open('', '_blank');

        newTab.document.open();
        newTab.document.write(`
            <!DOCTYPE html>
            <html lang="en">
            <head>
                <meta charset="UTF-8">
                <title>Duty Roster</title>
                <style>
                    @media print { body { -webkit-print-color-adjust: exact; color-adjust: exact; } }
                    body { font-family: Arial, sans-serif; margin: 0; padding: 0; background-color: #fff; color: #000; }
                    #resultContainer { max-width: 100%; padding: 10px; box-sizing: border-box; }
                    .pdf-header { text-align: center; margin-bottom: 10px; }
                    .pdf-header h1 { font-size: 16px; font-weight: bold; margin: 0; }
                    .pdf-header p { font-size: 11px; margin: 2px 0; }
                    .pdf-header h3 { font-size: 14px; font-weight: bold; margin: 4px 0 0 0; }
                    .final-roster-grid { display: grid; grid-template-columns: 5fr 2.5fr 2.5fr; gap: 10px; align-items: flex-start; }
                    .flight-duty-column h4, .result-section-title { font-size: 10px; font-weight: bold; text-align: center; padding: 3px; margin: 0 0 5px 0; border: 1px solid #000; background-color: #E8E8E8; text-transform: uppercase; }
                    #internationalFlightsResult { margin-top: 10px; }
                    .roster-table { width: 100%; border-collapse: collapse; font-size: 9px; }
                    .roster-table thead th { background-color: #E8E8E8; font-weight: bold; padding: 2px 3px; border: 1px solid #000; }
                    .roster-table th, .roster-table td { border: 1px solid #000; padding: 2px 3px; text-align: center; font-weight: bold; }
                    .roster-table tr[data-even-flight="true"] { background-color: #D3D3D3 !important; }
                    .assignments-column .pdf-card { border: 1px solid #000; padding: 4px; margin-bottom: 5px; }
                    .assignments-column .pdf-pos-title { font-size: 9px; font-weight: bold; border-bottom: 1px solid #000; padding-bottom: 2px; margin-bottom: 3px; text-align: center; text-transform: uppercase; background-color: #E8E8E8; }
                    .assignments-column .pdf-name { line-height: 1.3; font-size: 9px; font-weight: bold; }
                    .assignments-column .pdf-card-manager { background-color: #E8E8E8; }
                    .assignments-column .pdf-card-manager .pdf-pos-title { background-color: transparent; border-bottom: none; font-size: 10px; }
                    .assignments-column .pdf-card-manager .pdf-name { font-size: 10px; text-align: center; }
                </style>
            </head>
            <body>
                <div id="resultContainer">${rosterHTML}</div>
            </body>
            </html>
        `);
        newTab.document.close();
    }

    function generateResultContent() {
        saveGeneratedContent(); 
        const tempContainer = document.createElement('div');
        const date = document.getElementById('rosterDate').value;
        const sessionTitle = document.getElementById('shiftSelector').value + " DUTY ROSTER";
        
        tempContainer.innerHTML = `
            <div class="pdf-header">
                <h1>US BANGLA AIRLINES</h1>
                <h3>CSD DUTY ROSTER</h3>
                <p>Date: ${date}</p>
                <h3>${sessionTitle}</h3>
            </div>
            <div class="final-roster-grid">
                <div class="flight-duty-column" id="dutyRosterResult"></div>
                <div class="assignments-column" id="domesticAssignmentsResult"></div>
                <div class="assignments-column" id="internationalAssignmentsResult"></div>
            </div>`;

        const dutyRosterResultContainer = tempContainer.querySelector('#dutyRosterResult');

        const processTableForOutput = (tableNode) => {
            if (!tableNode) return;
            const clonedTable = tableNode.cloneNode(true);
            clonedTable.querySelectorAll('th:first-child, td:first-child, th:last-child, td:last-child').forEach(el => el.style.display = 'none');
            clonedTable.querySelectorAll('tbody tr').forEach(row => {
                if (row.style.backgroundColor) {
                    row.setAttribute('data-even-flight', 'true');
                }
                row.querySelectorAll('td').forEach(cell => {
                    let finalValue = '';
                    const prefixedInput = cell.querySelector('.prefixed-input');
                    const simpleInput = cell.querySelector('input');
                    if (prefixedInput) finalValue = prefixedInput.querySelector('span').textContent + prefixedInput.querySelector('input').value;
                    else if (simpleInput) finalValue = simpleInput.value;
                    else finalValue = cell.textContent;
                    cell.innerHTML = finalValue.toUpperCase();
                });
            });
            return clonedTable;
        };

        const domRosterTable = processTableForOutput(document.querySelector('#dom-roster-preview .roster-table'));
        dutyRosterResultContainer.innerHTML += '<h4>DOMESTIC FLIGHTS</h4>';
        dutyRosterResultContainer.appendChild(domRosterTable);
        
        const intRosterTable = processTableForOutput(document.querySelector('#int-roster-preview .roster-table'));
        const intFlightsResultDiv = document.createElement('div');
        intFlightsResultDiv.id = 'internationalFlightsResult';
        intFlightsResultDiv.innerHTML = '<h4>INTERNATIONAL FLIGHTS</h4>';
        intFlightsResultDiv.appendChild(intRosterTable);
        dutyRosterResultContainer.appendChild(intFlightsResultDiv);

        const domesticContainer = tempContainer.querySelector('#domesticAssignmentsResult');
        domesticContainer.innerHTML = `<div class="result-section-title">DOMESTIC ASSIGNMENT</div>`;
        transferData('domGrid', domesticContainer);
        
        const internationalContainer = tempContainer.querySelector('#internationalAssignmentsResult');
        internationalContainer.innerHTML = `<div class="result-section-title">INTERNATIONAL ASSIGNMENT</div>`;
        transferData('intGrid', internationalContainer);

        return tempContainer.innerHTML;
    }

    function transferData(gridId, targetContainer) {
        Array.from(document.getElementById(gridId).children).forEach(cardNode => {
            const titleText = cardNode.querySelector('.pos-title')?.textContent;
            if (!titleText) return;

            const pdfCard = document.createElement('div');
            pdfCard.className = 'pdf-card';
            if (titleText.toUpperCase() === 'DUTY MANAGER') pdfCard.classList.add('pdf-card-manager');
            pdfCard.innerHTML = `<div class="pdf-pos-title">${titleText}</div>`;
            
            let hasNames = false;
            const nameInputs = cardNode.querySelectorAll('.name-item input');
            const upperCaseTitle = titleText.toUpperCase();
            const isSupervisorPosition = ['COUNTER', 'GATE', 'RAMP'].some(p => upperCaseTitle.includes(p));

            nameInputs.forEach((input, index) => {
                if (input.value) {
                    hasNames = true;
                    const isSupervisor = isSupervisorPosition && index === 0;
                    const nameValue = input.value.toUpperCase();
                    const nameHTML = isSupervisor ? `<b>${nameValue}</b>` : nameValue;
                    pdfCard.innerHTML += `<div class="pdf-name">${nameHTML}</div>`;
                }
            });

            if (hasNames) targetContainer.appendChild(pdfCard);
        });
    }
});
