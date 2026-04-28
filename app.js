const SHEET_URL = "https://docs.google.com/spreadsheets/d/1zrpwI_ayVm_QOFx3xQxe_-TN0g9L2D_4/export?format=csv";

// State
let allShifts = []; // Array of { employee, month, day, shift }
let employees = new Set();
let currentYear = 2026;
let selectedEmployee = "";
let currentDisplayMonth = 0; // 0-11

const monthNames = [
    "ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", 
    "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"
];

// DOM Elements
const selectEl = document.getElementById('employee-select');
const calendarView = document.getElementById('calendar-view');
const loadingState = document.getElementById('loading-state');
const errorState = document.getElementById('error-state');
const daysGrid = document.getElementById('calendar-days');
const monthDisplay = document.getElementById('current-month-display');
const prevBtn = document.getElementById('prev-month');
const nextBtn = document.getElementById('next-month');
const modal = document.getElementById('day-modal');
const closeModalBtn = document.getElementById('close-modal');
const modalDate = document.getElementById('modal-date');
const coworkersList = document.getElementById('coworkers-list');

// Init
async function init() {
    try {
        const response = await fetch(SHEET_URL);
        if (!response.ok) throw new Error("Network response was not ok");
        const csvText = await response.text();
        
        Papa.parse(csvText, {
            complete: function(results) {
                parseData(results.data);
                populateSelect();
                loadingState.classList.add('hidden');
                calendarView.classList.remove('hidden');
                
                // Set initial month to current real month if within year, else Jan
                const now = new Date();
                if (now.getFullYear() === currentYear) {
                    currentDisplayMonth = now.getMonth();
                } else {
                    currentDisplayMonth = 0;
                }
                renderCalendar();
            },
            error: function(err) {
                console.error(err);
                showError();
            }
        });
    } catch (err) {
        console.error("Fetch error:", err);
        showError();
    }
}

function showError() {
    loadingState.classList.add('hidden');
    errorState.classList.remove('hidden');
}

function parseData(rows) {
    let currentMonthIndex = -1;
    let dayColumns = {};

    // Try to extract year from first row
    if (rows[0] && rows[0][0]) {
        const match = rows[0][0].match(/20\d{2}/);
        if (match) currentYear = parseInt(match[0]);
    }

    rows.forEach(row => {
        let col0 = row[0] ? row[0].trim().toUpperCase() : "";
        
        if (monthNames.includes(col0)) {
            currentMonthIndex = monthNames.indexOf(col0);
            dayColumns = {};
            for (let i = 1; i < row.length; i++) {
                let val = parseInt(row[i]);
                if (!isNaN(val) && val >= 1 && val <= 31) {
                    dayColumns[i] = val;
                }
            }
        } else if (
            currentMonthIndex !== -1 && 
            col0 !== "" && 
            !col0.includes("HORAS") && 
            !col0.includes("FESTIVO") && 
            !col0.includes("JORNADA") &&
            !col0.includes("MEDIA") &&
            col0.length > 2
        ) {
            let employeeName = col0;
            employees.add(employeeName);
            for (let i = 1; i < row.length; i++) {
                if (dayColumns[i]) {
                    let day = dayColumns[i];
                    let shift = row[i] ? row[i].trim().toUpperCase() : "";
                    if (shift) {
                        allShifts.push({
                            employee: employeeName,
                            month: currentMonthIndex,
                            day: day,
                            shift: shift
                        });
                    }
                }
            }
        }
    });
}

function populateSelect() {
    const sortedEmployees = Array.from(employees).sort();
    sortedEmployees.forEach(emp => {
        const option = document.createElement('option');
        option.value = emp;
        option.textContent = emp;
        selectEl.appendChild(option);
    });
}

function getShiftClass(shift) {
    // Exact matches first
    if (shift === 'F') return 'shift-bg-f';
    if (shift === 'V') return 'shift-bg-v';
    
    // Prefixes
    if (shift.startsWith('MR') || shift === 'MR') return 'shift-bg-mr';
    if (shift.startsWith('TR') || shift === 'TR') return 'shift-bg-tr';
    if (shift.startsWith('M') && shift !== 'MR' && !shift.includes('MR/')) return 'shift-bg-m';
    if (shift.startsWith('T') && shift !== 'TR' && !shift.includes('TR/')) return 'shift-bg-t';
    
    // Check for mixed shifts like MR/TR
    if (shift.includes('MR/TR')) return 'shift-bg-custom';
    
    return 'shift-bg-custom';
}

function renderCalendar() {
    monthDisplay.textContent = `${monthNames[currentDisplayMonth]} ${currentYear}`;
    daysGrid.innerHTML = '';
    
    // Calculate days
    const firstDay = new Date(currentYear, currentDisplayMonth, 1);
    const lastDay = new Date(currentYear, currentDisplayMonth + 1, 0);
    const totalDays = lastDay.getDate();
    
    // JS days: 0=Sun, 1=Mon, ..., 6=Sat
    // We want Mon=0, Tue=1, ..., Sun=6
    let startDayOfWeek = firstDay.getDay() - 1;
    if (startDayOfWeek === -1) startDayOfWeek = 6;
    
    // Empty cells for alignment
    for (let i = 0; i < startDayOfWeek; i++) {
        const empty = document.createElement('div');
        empty.className = 'day-cell empty';
        daysGrid.appendChild(empty);
    }
    
    // Real days
    const today = new Date();
    const isCurrentMonthYear = today.getFullYear() === currentYear && today.getMonth() === currentDisplayMonth;
    const currentDayNum = today.getDate();

    for (let d = 1; d <= totalDays; d++) {
        const cell = document.createElement('div');
        cell.className = 'day-cell';
        if (isCurrentMonthYear && d === currentDayNum) {
            cell.classList.add('today');
        }
        
        const numEl = document.createElement('div');
        numEl.className = 'day-number';
        numEl.textContent = d;
        cell.appendChild(numEl);
        
        // Find shift for selected employee
        if (selectedEmployee) {
            const shiftObj = allShifts.find(s => s.employee === selectedEmployee && s.month === currentDisplayMonth && s.day === d);
            if (shiftObj && shiftObj.shift) {
                const badge = document.createElement('div');
                badge.className = `shift-badge ${getShiftClass(shiftObj.shift)}`;
                badge.textContent = shiftObj.shift;
                cell.appendChild(badge);
            }
        }
        
        // Add click listener for coworkers
        cell.addEventListener('click', () => openModal(d));
        
        daysGrid.appendChild(cell);
    }
}

function getCoworkersForDay(month, day) {
    return allShifts.filter(s => s.month === month && s.day === day && s.shift !== 'F' && s.shift !== 'V');
}

function openModal(dayNum) {
    const coworkers = getCoworkersForDay(currentDisplayMonth, dayNum);
    
    modalDate.textContent = `${dayNum} de ${monthNames[currentDisplayMonth]} ${currentYear}`;
    coworkersList.innerHTML = '';
    
    if (coworkers.length === 0) {
        coworkersList.innerHTML = '<li class="coworker-item text-secondary">Nadie trabajando registrado.</li>';
    } else {
        coworkers.forEach(c => {
            const li = document.createElement('li');
            li.className = 'coworker-item';
            
            const nameEl = document.createElement('span');
            nameEl.className = 'coworker-name';
            nameEl.textContent = c.employee;
            
            const shiftEl = document.createElement('span');
            shiftEl.className = `shift-badge ${getShiftClass(c.shift)}`;
            shiftEl.style.width = 'auto'; // override 100% width for list
            shiftEl.style.minWidth = '40px';
            shiftEl.textContent = c.shift;
            
            li.appendChild(nameEl);
            li.appendChild(shiftEl);
            coworkersList.appendChild(li);
        });
    }
    
    modal.classList.remove('hidden');
}

// Event Listeners
selectEl.addEventListener('change', (e) => {
    selectedEmployee = e.target.value;
    renderCalendar();
});

prevBtn.addEventListener('click', () => {
    currentDisplayMonth--;
    if (currentDisplayMonth < 0) {
        currentDisplayMonth = 11;
        currentYear--;
    }
    renderCalendar();
});

nextBtn.addEventListener('click', () => {
    currentDisplayMonth++;
    if (currentDisplayMonth > 11) {
        currentDisplayMonth = 0;
        currentYear++;
    }
    renderCalendar();
});

closeModalBtn.addEventListener('click', () => {
    modal.classList.add('hidden');
});

modal.addEventListener('click', (e) => {
    if (e.target === modal) {
        modal.classList.add('hidden');
    }
});

// Start
init();
