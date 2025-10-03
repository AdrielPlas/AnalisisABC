let classA = 80
let classC = 5
let draggedRow = null
const sidebar = document.getElementById('sidebar')

function handleDragStart(e) {
    draggedRow = e.currentTarget;
    e.currentTarget.classList.add('dragging');
    e.dataTransfer.setData('text/plain', '');
    e.dataTransfer.effectAllowed = 'move';
}

function setupDragAndDrop() {
    const tbody = document.querySelector('#excel-table tbody');
    
    tbody.addEventListener('dragover', function(e) {
        e.preventDefault();
        const targetRow = e.target.closest('tr');
        
        if (!targetRow || targetRow === draggedRow) return;
        
        // Limpiar clases previas
        document.querySelectorAll('.drop-zone-above, .drop-zone-below').forEach(row => {
            row.classList.remove('drop-zone-above', 'drop-zone-below');
        });
        
        // Calcular posición relativa
        const rect = targetRow.getBoundingClientRect();
        const relativeY = e.clientY - rect.top;
        const threshold = rect.height / 2;
        
        if (relativeY < threshold) {
            targetRow.classList.add('drop-zone-above');
        } else {
            targetRow.classList.add('drop-zone-below');
        }
    });
    
    tbody.addEventListener('drop', function(e) {
        e.preventDefault();
        const targetRow = document.querySelector('.drop-zone-above, .drop-zone-below');
        
        if (draggedRow && targetRow) {
            if (targetRow.classList.contains('drop-zone-above')) {
                tbody.insertBefore(draggedRow, targetRow);
            } else {
                tbody.insertBefore(draggedRow, targetRow.nextElementSibling);
            }
        }
        
        cleanupDragState();
    });
}

function cleanupDragState() {
    document.querySelectorAll('.dragging, .drop-zone-above, .drop-zone-below').forEach(el => {
        el.classList.remove('dragging', 'drop-zone-above', 'drop-zone-below');
    });
    draggedRow = null;
}

// Inicialización al cargar la página
document.addEventListener('DOMContentLoaded', function() {
    setupDragAndDrop();
});



// Para añadir nuevas filas
function addNewRow(data) {
    const newRow = document.createElement('tr');
    
    // Asignar todos los atributos necesarios
    newRow.setAttribute('draggable', 'true');
    newRow.ondragstart = function(e) {
        e.dataTransfer.setData('text/plain', '');
        handleDragStart(e); // Tu función personalizada
        return true;
    };
    
    // Usar el método de creación manual de celdas
    const handleCell = document.createElement('td');
    handleCell.className = 'drag-handle';
    handleCell.innerHTML = '<i class="bi bi-grip-vertical"></i>';
    
    const nameCell = document.createElement('td');
    nameCell.contentEditable = 'true';
    nameCell.textContent = data.nombre || 'Nuevo';
    
    // Agregar celdas
    newRow.appendChild(handleCell);
    newRow.appendChild(nameCell);
    
    // Aún así usar addEventListener (mejor práctica)
    newRow.addEventListener('dragstart', handleDragStart);
    
    document.querySelector('#excel-table tbody').appendChild(newRow);
}

// Funciones del Sidebar
//Boton para descargar formato base ------------------------------------------------------------
function downloadFile() {
    // Ruta relativa al archivo 
    const filePath = 'assets/Base_Venta_Producto.xlsx';
    const fileName = 'Formato_ABC_Productos.xlsx';
    
    // Crear elemento <a> temporal
    const link = document.createElement('a');
    link.href = filePath;
    link.download = fileName;
    
    // Simular click para iniciar descarga
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    
    // Opcional: Mostrar feedback al usuario
    showDownloadFeedback();
}

// Función opcional para mostrar confirmación
function showDownloadFeedback() {
    const feedback = document.createElement('div');
    feedback.textContent = 'Descargando formato base...';
    feedback.style.position = 'fixed';
    feedback.style.bottom = '20px';
    feedback.style.right = '20px';
    feedback.style.padding = '10px';
    feedback.style.backgroundColor = '#28a745';
    feedback.style.color = 'white';
    feedback.style.borderRadius = '4px';
    feedback.style.zIndex = '1000';
    
    document.body.appendChild(feedback);
    
    setTimeout(() => {
        feedback.style.opacity = '0';
        setTimeout(() => feedback.remove(), 500);
    }, 2000);
}



// Boton de importar Excel ----------------------------------------------------------------------
function openImportModal() {
    // Crear input de tipo file oculto
    const fileInput = document.createElement('input');
    fileInput.type = 'file';
    fileInput.accept = '.xlsx, .xls, .csv';
    fileInput.style.display = 'none';
    
    // Manejar la selección de archivo
    fileInput.onchange = (e) => {
        const file = e.target.files[0];
        if (file) {
            importExcelFile(file);
        }
    };
    
    // Disparar el diálogo de selección de archivo
    document.body.appendChild(fileInput);
    fileInput.click();
    document.body.removeChild(fileInput);
}

async function importExcelFile(file) {
    try {
        // Cargar la librería xlsx (asegúrate de incluirla en tu HTML)
        if (typeof XLSX === 'undefined') {
            await loadScript('https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js');
        }
        
        const data = await readExcelFile(file);
        updateTableWithData(data);
        calculateGrandTotal();
        
    } catch (error) {
        console.error('Error al importar archivo:', error);
        alert('Error al importar el archivo: ' + error.message);
    }
}

function readExcelFile(file) {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        
        reader.onload = (e) => {
            try {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                const jsonData = XLSX.utils.sheet_to_json(firstSheet, { header: 1 });
                resolve(jsonData);
            } catch (error) {
                reject(error);
            }
        };
        
        reader.onerror = () => {
            reject(new Error('Error al leer el archivo'));
        };
        
        reader.readAsArrayBuffer(file);
    });
}

function updateTableWithData(data) {
    const tbody = document.querySelector('#excel-table tbody');
    tbody.innerHTML = ''; // Limpiar tabla existente
    
    // Saltar la primera fila si contiene encabezados
    const startRow = data[0] && data[0].some(cell => typeof cell === 'string' && cell.match(/nombre|producto/i)) ? 1 : 0;
    
    for (let i = startRow; i < data.length; i++) {
        const rowData = data[i];
        if (!rowData || rowData.length < 6) continue;
        
        const newRow = document.createElement('tr');
        newRow.setAttribute('draggable', 'true');
        newRow.addEventListener('dragstart', handleDragStart);
    
        newRow.innerHTML = `
            <td class="drag-handle"><i class="bi bi-grip-vertical"></i></td>
            <td contenteditable="true">${rowData[0] || `Producto ${i - startRow + 1}`}</td>
            <td contenteditable="true">${rowData[1] || '---'}</td>
            <td contenteditable="true">${rowData[2] || '---'}</td>
            <td contenteditable="true" class="quantity" oninput="validateNumber(this); calculateTotal(this)">${rowData[3] || ''}</td>
            <td contenteditable="true" class="price" oninput="validateNumber(this); calculateTotal(this)">${rowData[4] || ''}</td>
            <td class="total">${(parseFloat(rowData[3] || 0) * (parseFloat(rowData[4] || 0))).toFixed(2) || '0.00'}</td>
            <td class="porcentaje" style="display: none;"></td>
            <td class="porcentaje-acumulado" style="display: none;"></td>
            <td><button class="btn btn-sm btn-delete" onclick="deleteRow(this)"><i class="bi bi-trash"></i></button></td>
        `;
        
        tbody.appendChild(newRow);
    }
}

// Función para cargar dinámicamente la librería xlsx
function loadScript(src) {
    return new Promise((resolve, reject) => {
        const script = document.createElement('script');
        script.src = src;
        script.onload = resolve;
        script.onerror = reject;
        document.head.appendChild(script);
    });
}

function readCSVFile(file) {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = (e) => {
            const csvData = e.target.result;
            const rows = csvData.split('\n').map(row => row.split(','));
            resolve(rows);
        };
        reader.onerror = reject;
        reader.readAsText(file);
    });
}

// Boton de generar Analisis -------------------------------------------------------------------------
function generarAnalisisABC() {
    // Mostrar columnas ocultas
    document.getElementById('porcentaje').style.display = 'table-cell';
    document.getElementById('porcentaje-acumulado').style.display = 'table-cell';
    
    // Obtener el tbody y las filas
    const tbody = document.querySelector('#excel-table tbody');
    const rows = Array.from(tbody.querySelectorAll('tr'));
    
    // 1. Calcular suma total y preparar datos
    const totalSum = calculateGrandTotal();
    
    // 2. Crear array de datos con referencia a las filas
    const rowData = rows.map(row => {
        const cells = row.cells;
        const total = parseFloat(cells[6].textContent) || 0;
        return {
            row: row,
            total: total,
            porcentaje: (total * 100) / totalSum
        };
    });
    
    // 3. Ordenar por total descendente
    rowData.sort((a, b) => b.total - a.total);
    
    // 4. Calcular porcentaje acumulado y actualizar filas
    let accumulatedPercentage = 0;
    rowData.forEach((data, index) => {
        accumulatedPercentage += data.porcentaje;
        
        // Clonar la fila original para mantener los event listeners
        const newRow = data.row.cloneNode(true);
        const cells = newRow.cells;
        
        // Actualizar porcentajes
        cells[7].textContent = data.porcentaje.toFixed(2) + '%';
        cells[8].textContent = accumulatedPercentage.toFixed(2) + '%';
        cells[7].style.display = 'table-cell';
        cells[8].style.display = 'table-cell';
        
        // Clasificación ABC (opcional)
        if (accumulatedPercentage <= classA) {
            newRow.classList.add('class-a');
        } else if (accumulatedPercentage <= (100 - classC)) {
            newRow.classList.add('class-b');
        } else {
            newRow.classList.add('class-c');
        }
        
        // Reemplazar la fila en su nueva posición
        if (tbody.children[index]) {
            tbody.replaceChild(newRow, tbody.children[index]);
        } else {
            tbody.appendChild(newRow);
        }
    });


    // Seccion de ejemplo de colores por resultado
    let colores = document.createElement('div');
        let a = document.createElement('button');
        a.className = 'btn-class-a'
        a.setAttribute('onclick', 'showByClass("a")')
        a.innerHTML = 'PRODUCTOS A';
        colores.appendChild(a);
        let b = document.createElement('button');
        b.className = 'btn-class-b'
        b.setAttribute('onclick', 'showByClass("b")')
        b.innerHTML = 'PRODUCTOS B';
        colores.appendChild(b);
        let c = document.createElement('button');
        c.className = 'btn-class-c'
        c.setAttribute('onclick', 'showByClass("c")')
        c.innerHTML = 'PRODUCTOS C';
        colores.appendChild(c);

    colores.style = 'border-radius: 4px;'
    colores.className = 'colores';
    sidebar.appendChild(colores);
}

function showByClass(clase) {
    // Buscar el primer elemento de su clase
    const firstClass = document.querySelector(`.class-${clase}`);
    if (firstClass) {
        // Calcular posición del elemento
        const elementPosition = firstClass.getBoundingClientRect().top;
        const offsetPosition = elementPosition + window.pageYOffset - 100; // 100px de margen superior
        
        // Desplazamiento suave
        window.scrollTo({
            top: offsetPosition,
            behavior: 'smooth'
        });
    
    } else {
        mostrarError(clase);
    }
}

function mostrarError(clase){
    let e = document.createElement('div');
    e.innerHTML = `No hubieron productos ${clase.toUpperCase()}`;
    e.className = 'error-element';

    let colores = document.getElementsByClassName('colores')[0]
    colores.appendChild(e)

    setTimeout(() => {

        e.classList.add('fade-out');
        e.classList.add('hidden')
        setTimeout(() => e.remove(), 2000);

    }, 5000);
}


// Funcion que se llama al hacer input en price y/o quantity
function calculateTotal(element) {
    const row = element.closest('tr');
    calculateTotalRow(row);
    //Calcular el gran total de toda la tabla
    calculateGrandTotal();
}

// Funcion para calcular el total de la fila
function calculateTotalRow(row) {
    const quantityCell = row.querySelector('.quantity');
    const priceCell = row.querySelector('.price');
    const totalCell = row.querySelector('.total');
    
    const quantity = parseFloat(quantityCell.textContent) || 0;
    const price = parseFloat(priceCell.textContent) || 0;
    
    const total = (quantity * price).toFixed(2);
    
    // Actualizar la celda de total
    totalCell.textContent = total;
    
    return parseFloat(total);
}

function calculateGrandTotal() {
    const totals = Array.from(document.querySelectorAll('#excel-table .total'))
                     .map(cell => parseFloat(cell.textContent) || 0);
    const grandTotal = totals.reduce((sum, current) => sum + current, 0);
    document.getElementById('total-precio').textContent = '$ ' + grandTotal.toFixed(2);
    return grandTotal;
}

// Funcion que elimina la fila clickeada
function deleteRow(button) {
    const row = button.closest('tr');
    row.remove();
    
    calculateGrandTotal();
}

//Funcion añadir una fila nueva
function addRow() {
    // Obtener la tabla y el cuerpo de la tabla
    const table = document.getElementById('excel-table');
    const tbody = table.querySelector('tbody');
    
    // Crear una nueva fila
    const newRow = document.createElement('tr');
    newRow.setAttribute('draggable', 'true');
    newRow.addEventListener('dragstart', handleDragStart);
    
    // Número del nuevo producto (basado en las filas existentes)
    const rowCount = tbody.rows.length;
    const newProductNumber = rowCount + 1;
    
    // Crear el contenido de la fila
    newRow.innerHTML = `
        <td class="drag-handle"><i class="bi bi-grip-vertical"></i></td>
        <td contenteditable="true">Producto ${newProductNumber}</td>
        <td contenteditable="true">---</td>
        <td contenteditable="true">---</td>
        <td contenteditable="true" class="quantity" oninput="validateNumber(this); calculateTotal(this)"></td>
        <td contenteditable="true" class="price" oninput="validateNumber(this); calculateTotal(this)"></td>
        <td class="total">0.00</td>
        <td class="porcentaje" style="display: none;"></td>
        <td class="porcentaje-acumulado" style="display: none;"></td>
        <td><button class="btn btn-sm btn-delete" onclick="deleteRow(this)"><i class="bi bi-trash"></i></button></td>
    `;
    
    // Agregar la fila al final de la tabla
    tbody.appendChild(newRow);
    
    // Enfocar el campo de nombre del producto
    const productNameCell = newRow.cells[1];
    setTimeout(() => {
        productNameCell.focus();
    }, 0);

}
        
// FUNCIONES PARA ACEPTAR SOLO NUMEROS EN LAS CELDAS
function validateNumber(element) {
    // Obtener el texto actual
    let text = element.textContent;
    // Permitir solo números y punto decimal
    let newText = text.replace(/[^0-9.]/g, '');
    
    // Validar que no haya múltiples puntos decimales
    let decimalCount = newText.split('.').length - 1;
    if (decimalCount > 1) {
        newText = newText.substring(0, newText.lastIndexOf('.'));
    }
    
    // Si el texto cambió, actualizar el contenido
    if (text !== newText) {
        element.textContent = newText;
        // Mover el cursor al final
        placeCaretAtEnd(element);
    }
}

// Función auxiliar para colocar el cursor al final
function placeCaretAtEnd(el) {
    el.focus();
    if (typeof window.getSelection != "undefined" && typeof document.createRange != "undefined") {
        const range = document.createRange();
        range.selectNodeContents(el);
        range.collapse(false);
        const sel = window.getSelection();
        sel.removeAllRanges();
        sel.addRange(range);
    }
}