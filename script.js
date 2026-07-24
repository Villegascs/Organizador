// Inicializar los iconos de Lucide
lucide.createIcons();

// Elementos del DOM
const dropZone = document.getElementById('drop-zone');
const fileInput = document.getElementById('file-input');
const uploadSection = document.getElementById('upload-section');
const configSection = document.getElementById('config-section');
const fileNameDisplay = document.getElementById('file-name');
const btnRemove = document.getElementById('btn-remove');
const columnsContainer = document.getElementById('columns-container');
const btnGenerate = document.getElementById('btn-generate');
const toast = document.getElementById('toast');
const toastMessage = document.getElementById('toast-message');

// Variables globales para almacenar datos
let currentWorkbook = null;
let currentWorksheet = null;
let currentData = [];
let originalFileName = '';

// --- Event Listeners para Drag & Drop ---
['dragenter', 'dragover', 'dragleave', 'drop'].forEach(eventName => {
    dropZone.addEventListener(eventName, preventDefaults, false);
});

function preventDefaults(e) {
    e.preventDefault();
    e.stopPropagation();
}

['dragenter', 'dragover'].forEach(eventName => {
    dropZone.addEventListener(eventName, () => {
        dropZone.classList.add('dragover');
    }, false);
});

['dragleave', 'drop'].forEach(eventName => {
    dropZone.addEventListener(eventName, () => {
        dropZone.classList.remove('dragover');
    }, false);
});

dropZone.addEventListener('drop', (e) => {
    const dt = e.dataTransfer;
    const files = dt.files;
    handleFiles(files);
});

dropZone.addEventListener('click', () => {
    fileInput.click();
});

fileInput.addEventListener('change', function() {
    handleFiles(this.files);
});

btnRemove.addEventListener('click', resetApp);

btnGenerate.addEventListener('click', processAndDownload);

function updateGenerateButton() {
    const checkedBoxes = columnsContainer.querySelectorAll('input[type="checkbox"]:checked');
    btnGenerate.disabled = checkedBoxes.length === 0;
}

// --- Lógica Principal ---

function handleFiles(files) {
    if (files.length === 0) return;
    
    const file = files[0];
    const validExtensions = ['.xlsx', '.xls', '.csv'];
    const fileExtension = file.name.substring(file.name.lastIndexOf('.')).toLowerCase();
    
    if (!validExtensions.includes(fileExtension)) {
        showToast('Por favor, sube un archivo Excel o CSV válido.', true);
        return;
    }

    originalFileName = file.name.substring(0, file.name.lastIndexOf('.'));
    fileNameDisplay.textContent = file.name;
    
    // Leer el archivo con SheetJS
    const reader = new FileReader();
    
    reader.onload = function(e) {
        const data = new Uint8Array(e.target.result);
        
        try {
            currentWorkbook = XLSX.read(data, { type: 'array' });
            
            // Asumimos que los datos están en la primera hoja
            const firstSheetName = currentWorkbook.SheetNames[0];
            currentWorksheet = currentWorkbook.Sheets[firstSheetName];
            
            // Convertir la hoja a un array de objetos (json)
            // defval: '' asegura que celdas vacías tengan string vacío
            currentData = XLSX.utils.sheet_to_json(currentWorksheet, { defval: '' });
            
            if (currentData.length === 0) {
                showToast('El archivo está vacío o no se pudo leer correctamente.', true);
                return;
            }
            
            populateColumnSelect(currentData[0]);
            
            // Cambiar UI
            uploadSection.classList.add('hidden');
            configSection.classList.remove('hidden');
            
        } catch (error) {
            console.error(error);
            showToast('Error al leer el archivo. Puede estar corrupto.', true);
        }
    };
    
    reader.readAsArrayBuffer(file);
}

function populateColumnSelect(firstRow) {
    columnsContainer.innerHTML = '';
    
    const headers = Object.keys(firstRow);
    
    headers.forEach((header, index) => {
        const id = `col-${index}`;
        
        const label = document.createElement('label');
        label.className = 'checkbox-item';
        
        const checkbox = document.createElement('input');
        checkbox.type = 'checkbox';
        checkbox.value = header;
        checkbox.id = id;
        checkbox.addEventListener('change', updateGenerateButton);
        
        const text = document.createTextNode(header);
        
        label.appendChild(checkbox);
        label.appendChild(text);
        
        columnsContainer.appendChild(label);
    });
}

function processAndDownload() {
    const checkedBoxes = Array.from(columnsContainer.querySelectorAll('input[type="checkbox"]:checked'));
    
    if (checkedBoxes.length === 0) {
        showToast('Por favor, selecciona al menos una columna.', true);
        return;
    }
    
    const splitColumns = checkedBoxes.map(cb => cb.value);
    
    btnGenerate.disabled = true;
    btnGenerate.innerHTML = '<i data-lucide="loader" class="icon-spin"></i> Procesando...';
    lucide.createIcons();
    
    // Pequeño timeout para permitir que la UI se actualice
    setTimeout(() => {
        try {
            // Agrupar los datos
            const groupedData = {};
            
            currentData.forEach(row => {
                // Generar la clave combinando los valores de las columnas seleccionadas
                let keyParts = splitColumns.map(col => row[col]);
                let key = keyParts.join(' - ');
                
                // Limpiar la clave para usarla como nombre de hoja
                if (key === null || key === undefined || key.trim() === '' || key === ' - '.repeat(splitColumns.length - 1)) {
                    key = 'Sin clasificar';
                } else {
                    key = String(key).replace(/[\]\\[*?:\/]/g, '').trim(); // Eliminar caracteres inválidos
                    
                    // Límite de Excel: 31 caracteres para nombres de hojas
                    if (key.length > 31) {
                        // Conservamos el principio y el final para no perder los datos del final (como fechas o edades)
                        key = key.substring(0, 10) + '...' + key.substring(key.length - 18);
                    }
                }
                
                if (!groupedData[key]) {
                    groupedData[key] = [];
                }
                
                groupedData[key].push(row);
            });
            
            // Crear nuevo workbook
            const newWorkbook = XLSX.utils.book_new();

            // Función auxiliar para crear y estilar hojas
            function createStyledSheet(sheetData) {
                const worksheet = XLSX.utils.json_to_sheet(sheetData);
                
                // Auto-ajustar ancho de las columnas
                if (sheetData.length > 0) {
                    const colWidths = [];
                    const headers = Object.keys(sheetData[0]);
                    
                    headers.forEach(header => {
                        let maxLength = header.length; // Empezar con la longitud del título
                        sheetData.forEach(row => {
                            const val = row[header];
                            if (val !== null && val !== undefined) {
                                const strVal = String(val);
                                if (strVal.length > maxLength) {
                                    maxLength = strVal.length;
                                }
                            }
                        });
                        // Limitar ancho máximo a 60 para que no sea excesivamente largo, y añadir 2 de padding
                        colWidths.push({ wch: Math.min(maxLength + 2, 60) });
                    });
                    worksheet['!cols'] = colWidths;
                }
                
                // Estilar la primera fila (encabezados) con negrita y fondo amarillo
                if (worksheet['!ref']) {
                    const range = XLSX.utils.decode_range(worksheet['!ref']);
                    for (let C = range.s.c; C <= range.e.c; ++C) {
                        const cellAddress = XLSX.utils.encode_cell({ r: 0, c: C });
                        if (!worksheet[cellAddress]) continue;
                        
                        worksheet[cellAddress].s = {
                            font: { bold: true },
                            fill: { fgColor: { rgb: "FFFFFF00" } }
                        };
                    }
                }
                return worksheet;
            }

            // Ordenar las claves alfabéticamente para que en General esté ordenado lógicamente
            const sortedKeys = Object.keys(groupedData).sort();
            
            // 1. Crear y añadir la hoja "General"
            let generalData = [];
            sortedKeys.forEach(key => {
                generalData = generalData.concat(groupedData[key]);
            });
            
            if (generalData.length > 0) {
                const generalSheet = createStyledSheet(generalData);
                XLSX.utils.book_append_sheet(newWorkbook, generalSheet, "General");
            }
            
            // 2. Añadir cada grupo como una hoja separada
            sortedKeys.forEach(key => {
                const worksheet = createStyledSheet(groupedData[key]);
                XLSX.utils.book_append_sheet(newWorkbook, worksheet, key);
            });
            
            // Descargar el archivo
            const outFileName = `${originalFileName}_organizado.xlsx`;
            XLSX.writeFile(newWorkbook, outFileName);
            
            showToast('¡Archivo generado con éxito!');
            
        } catch (error) {
            console.error(error);
            showToast('Error al generar el archivo.', true);
        } finally {
            btnGenerate.disabled = false;
            btnGenerate.innerHTML = '<i data-lucide="sparkles"></i> Generar y Descargar Excel';
            lucide.createIcons();
        }
    }, 100);
}

function resetApp() {
    fileInput.value = '';
    currentWorkbook = null;
    currentWorksheet = null;
    currentData = [];
    originalFileName = '';
    
    btnGenerate.disabled = true;
    columnsContainer.innerHTML = '<span class="loading-text">Cargando columnas...</span>';
    
    configSection.classList.add('hidden');
    uploadSection.classList.remove('hidden');
}

function showToast(message, isError = false) {
    toastMessage.textContent = message;
    
    const icon = toast.querySelector('.icon-toast');
    if (isError) {
        toast.style.borderColor = 'var(--danger-color)';
        icon.style.color = 'var(--danger-color)';
        icon.setAttribute('data-lucide', 'alert-circle');
    } else {
        toast.style.borderColor = 'var(--success-color)';
        icon.style.color = 'var(--success-color)';
        icon.setAttribute('data-lucide', 'check-circle');
    }
    lucide.createIcons();
    
    toast.classList.add('show');
    
    setTimeout(() => {
        toast.classList.remove('show');
    }, 3000);
}
