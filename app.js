let processedData = null;
let sqlInserts = '';
let fullViewMode = false;

function addColumn() {
    const container = document.getElementById('columnsContainer');
    const columnRow = document.createElement('div');
    columnRow.className = 'column-row';
    columnRow.innerHTML = `
        <input type="text" class="column-name" placeholder="Nome da coluna">
        <input type="text" class="column-mapping" placeholder="Nome no banco (opcional)">
        <button type="button" class="remove-column" onclick="removeColumn(this)">–</button>
    `;
    container.appendChild(columnRow);
}

function removeColumn(button) {
    const container = document.getElementById('columnsContainer');
    if (container.children.length > 1) {
        button.parentElement.remove();
    }
}

function validateForm() {
    const tableName = document.getElementById('tableName').value.trim();
    const columns = getColumns();
    const fileInput = document.getElementById('fileInput');
    
    if (!tableName) {
        showStatus('Nome da tabela é obrigatório.', 'error');
        return false;
    }
    
    if (columns.length === 0 || !columns.some(col => col.name.trim())) {
        showStatus('Pelo menos uma coluna deve ser definida.', 'error');
        return false;
    }
    
    if (!fileInput.files.length) {
        showStatus('Selecione um arquivo.', 'error');
        return false;
    }
    
    return true;
}

function getColumns() {
    const columnRows = document.querySelectorAll('.column-row');
    const columns = [];
    
    columnRows.forEach(row => {
        const name = row.querySelector('.column-name').value.trim();
        const mapping = row.querySelector('.column-mapping').value.trim();
        
        if (name) {
            columns.push({
                name: name,
                dbName: mapping || name
            });
        }
    });
    
    return columns;
}

async function generateInserts() {
    if (!validateForm()) {
        return;
    }
    
    const generateBtn = document.getElementById('generateBtn');
    generateBtn.disabled = true;
    generateBtn.innerHTML = '<span class="loading"></span>Processando...';
    
    try {
        const file = document.getElementById('fileInput').files[0];
        const sheetName = document.getElementById('sheetName').value.trim();
        
        const workbook = await readFile(file);
        const worksheet = getWorksheet(workbook, sheetName);
        const rawData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
        
        if (rawData.length === 0) {
            throw new Error('Arquivo vazio ou sem dados válidos.');
        }
        
        const headers = rawData[0];
        const dataRows = rawData.slice(1);
        
        const columns = getColumns();
        const mappedData = processData(headers, dataRows, columns);
        
        processedData = mappedData;
        showPreview(mappedData, columns);
        
        const tableName = document.getElementById('tableName').value.trim();
        const dialect = document.getElementById('sqlDialect').value;
        
        sqlInserts = generateSQL(tableName, columns, mappedData.data, dialect);
        
        showStatus(`Processadas ${mappedData.data.length} linhas com sucesso.${mappedData.warnings.length > 0 ? ' Verifique os avisos abaixo.' : ''}`, 'success');
        
        if (mappedData.warnings.length > 0) {
            showWarnings(mappedData.warnings);
        }
        
        document.getElementById('resultSection').style.display = 'block';
        
        // Auto-scroll para resultado e mostrar toast
        setTimeout(() => {
            document.getElementById('resultSection').scrollIntoView({ 
                behavior: 'smooth', 
                block: 'start' 
            });
            showToast('Geração concluída! Veja o preview abaixo ou baixe o .txt.');
        }, 100);
        
    } catch (error) {
        showStatus(`Erro: ${error.message}`, 'error');
    } finally {
        generateBtn.disabled = false;
        generateBtn.innerHTML = 'Gerar INSERTs';
    }
}

function readFile(file) {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = (e) => {
            try {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                resolve(workbook);
            } catch (error) {
                reject(new Error('Erro ao ler o arquivo. Verifique se é um arquivo Excel ou CSV válido.'));
            }
        };
        reader.onerror = () => reject(new Error('Erro ao ler o arquivo.'));
        reader.readAsArrayBuffer(file);
    });
}

function getWorksheet(workbook, sheetName) {
    const sheetNames = workbook.SheetNames;
    
    if (sheetNames.length === 0) {
        throw new Error('Arquivo não contém planilhas.');
    }
    
    let targetSheet;
    if (sheetName) {
        targetSheet = sheetName;
        if (!sheetNames.includes(targetSheet)) {
            throw new Error(`Aba "${targetSheet}" não encontrada. Abas disponíveis: ${sheetNames.join(', ')}`);
        }
    } else {
        targetSheet = sheetNames[0];
    }
    
    return workbook.Sheets[targetSheet];
}

function processData(headers, dataRows, columns) {
    const warnings = [];
    const processedRows = [];
    
    // Mapear índices das colunas
    const columnIndexes = {};
    columns.forEach(col => {
        const index = headers.findIndex(h => 
            h && h.toString().toLowerCase().trim() === col.name.toLowerCase().trim()
        );
        if (index === -1) {
            warnings.push(`Coluna '${col.name}' não encontrada no Excel.`);
        }
        columnIndexes[col.name] = index;
    });
    
    // Processar dados
    dataRows.forEach((row, rowIndex) => {
        const processedRow = [];
        columns.forEach(col => {
            const colIndex = columnIndexes[col.name];
            let value = colIndex !== -1 ? row[colIndex] : undefined;
            
            if (value === undefined || value === null || value === '') {
                processedRow.push(null);
            } else {
                processedRow.push(formatValue(value));
            }
        });
        processedRows.push(processedRow);
    });
    
    if (processedRows.some(row => row.some(val => val === null))) {
        warnings.push('Células vazias convertidas para NULL.');
    }
    
    return {
        data: processedRows,
        warnings: warnings
    };
}

function formatValue(value) {
    if (value === null || value === undefined || value === '') {
        return null;
    }
    
    const str = value.toString().trim();
    
    // Detectar datas apenas com padrões explícitos de string
    if (isDate(value)) {
        return formatDate(value);
    }
    
    // Para números: manter como número sem assumir que são datas
    if (typeof value === 'number' && !isNaN(value)) {
        return value;
    }
    
    // Tentar converter string para número (mas manter strings que são códigos)
    if (typeof value === 'string') {
        // Se a string contém apenas dígitos, provavelmente é um código
        if (/^\d+$/.test(str)) {
            // Se for muito longo, é provavelmente um código, não um número
            if (str.length > 6) {
                return str; // Manter como string
            }
        }
        
        // Tentar converter para número apenas se parece com um número decimal
        const numStr = str.replace(/[.,]/g, match => match === ',' ? '.' : match);
        const num = parseFloat(numStr.replace(/[^\d.-]/g, ''));
        if (!isNaN(num) && numStr.match(/^\s*-?[\d.,]+\s*$/) && numStr.includes('.') || numStr.includes(',')) {
            return num;
        }
    }
    
    return str;
}

function isDate(value) {
    // 1. Se é uma instância de Date, é data
    if (value instanceof Date) return true;
    
    // 2. Para strings, verificar padrões de data explícitos
    if (typeof value === 'string') {
        const str = value.trim();
        // Padrões de data: YYYY-MM-DD, DD/MM/YYYY, MM/DD/YYYY, DD-MM-YYYY
        const dateRegex = /^\d{4}[-\/]\d{1,2}[-\/]\d{1,2}$|^\d{1,2}[-\/]\d{1,2}[-\/]\d{4}$/;
        if (dateRegex.test(str)) {
            // Verificar se realmente é uma data válida
            const testDate = new Date(str);
            return !isNaN(testDate.getTime());
        }
    }
    
    // 3. Para números: SER MUITO MAIS ESPECÍFICO
    // Removemos a detecção automática de "Excel date serial"
    // Apenas consideramos número como data se vier com formatação específica do Excel
    
    return false;
}

function formatDate(value) {
    let date;
    
    if (value instanceof Date) {
        date = value;
    } else if (typeof value === 'string') {
        // Tentar diferentes formatos de string
        const str = value.trim();
        
        // Formato ISO: YYYY-MM-DD
        if (/^\d{4}-\d{2}-\d{2}$/.test(str)) {
            date = new Date(str);
        }
        // Formato brasileiro: DD/MM/YYYY
        else if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(str)) {
            const parts = str.split('/');
            date = new Date(parts[2], parts[1] - 1, parts[0]);
        }
        // Formato americano: MM/DD/YYYY
        else if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(str)) {
            date = new Date(str);
        }
        // Outros formatos
        else {
            date = new Date(str);
        }
    }
    
    if (date && !isNaN(date.getTime())) {
        return date.toISOString().split('T')[0]; // YYYY-MM-DD
    }
    
    // Se não conseguiu converter, retornar o valor original
    return value;
}

function generateSQL(tableName, columns, data, dialect) {
    const batchSize = dialect === 'oracle' ? 1 : 500;
    let sql = '';
    
    const tableIdentifier = formatIdentifier(tableName, dialect);
    const columnIdentifiers = columns.map(col => formatIdentifier(col.dbName, dialect));
    const columnsList = columnIdentifiers.join(', ');
    
    sql += `-- Comandos INSERT gerados para ${dialect.toUpperCase()}\n`;
    sql += `-- Tabela: ${tableName}\n`;
    sql += `-- Colunas: ${columns.map(c => c.dbName).join(', ')}\n`;
    sql += `-- Total de registros: ${data.length}\n\n`;
    
    for (let i = 0; i < data.length; i += batchSize) {
        const batch = data.slice(i, i + batchSize);
        
        if (dialect === 'oracle' && batchSize === 1) {
            // Oracle: INSERTs individuais
            batch.forEach(row => {
                const values = row.map(val => formatSQLValue(val, dialect)).join(', ');
                sql += `INSERT INTO ${tableIdentifier} (${columnsList}) VALUES (${values});\n`;
            });
        } else {
            // MySQL, PostgreSQL, SQLite: batch INSERT
            sql += `INSERT INTO ${tableIdentifier} (${columnsList}) VALUES\n`;
            const valueRows = batch.map(row => {
                const values = row.map(val => formatSQLValue(val, dialect)).join(', ');
                return `    (${values})`;
            });
            sql += valueRows.join(',\n') + ';\n\n';
        }
    }
    
    return sql;
}

function formatIdentifier(name, dialect) {
    switch (dialect) {
        case 'mysql':
            return `\`${name}\``;
        case 'postgresql':
        case 'sqlite':
            return `"${name}"`;
        case 'oracle':
            return name.toUpperCase();
        default:
            return name;
    }
}

function formatSQLValue(value, dialect) {
    if (value === null || value === undefined) {
        return 'NULL';
    }
    
    if (typeof value === 'number') {
        return value.toString();
    }
    
    if (typeof value === 'string') {
        // Escapar aspas simples
        const escaped = value.replace(/'/g, "''");
        
        // Verificar se é data no formato YYYY-MM-DD
        if (/^\d{4}-\d{2}-\d{2}$/.test(value)) {
            if (dialect === 'oracle') {
                return `TO_DATE('${escaped}','YYYY-MM-DD')`;
            }
        }
        
        return `'${escaped}'`;
    }
    
    return `'${value.toString().replace(/'/g, "''")}'`;
}

function showPreview(data, columns) {
    const recordCounter = document.getElementById('recordCounter');
    const previewHeader = document.getElementById('previewHeader');
    const previewWrapper = document.getElementById('previewWrapper');
    const previewTable = document.getElementById('previewTable');
    
    const totalRows = data.data.length;
    const previewRows = fullViewMode ? data.data : data.data.slice(0, 10);
    const displayCount = fullViewMode ? totalRows : Math.min(10, totalRows);
    
    // Atualizar contador
    recordCounter.textContent = fullViewMode ? 
        `Mostrando todas as ${totalRows} linhas processadas` :
        `Mostrando ${displayCount} de ${totalRows} linhas processadas`;
    
    // Construir tabela
    let html = '<thead><tr>';
    columns.forEach(col => {
        html += `<th>${col.dbName}</th>`;
    });
    html += '</tr></thead><tbody>';
    
    previewRows.forEach(row => {
        html += '<tr>';
        row.forEach(cell => {
            const displayValue = cell === null ? 'NULL' : cell.toString();
            html += `<td>${displayValue}</td>`;
        });
        html += '</tr>';
    });
    
    html += '</tbody>';
    previewTable.innerHTML = html;
    
    // Mostrar elementos
    previewHeader.style.display = 'block';
    previewWrapper.style.display = 'block';
    
    // Atualizar botão de visualização
    const viewAllBtn = document.getElementById('viewAllBtn');
    viewAllBtn.textContent = fullViewMode ? 'Ver preview (10 linhas)' : 'Ver tudo (sem preview)';
}

function toggleFullView() {
    fullViewMode = !fullViewMode;
    if (processedData) {
        const columns = getColumns();
        showPreview(processedData, columns);
    }
}

function copyAllInserts() {
    if (!sqlInserts) {
        showStatus('Nenhum dado para copiar.', 'error');
        return;
    }
    
    navigator.clipboard.writeText(sqlInserts).then(() => {
        showToast('Comandos SQL copiados para a área de transferência!');
    }).catch(err => {
        console.error('Erro ao copiar:', err);
        showStatus('Erro ao copiar para a área de transferência.', 'error');
    });
}

function showToast(message) {
    const toast = document.getElementById('toast');
    const toastMessage = document.getElementById('toastMessage');
    
    toastMessage.textContent = message;
    toast.classList.remove('hidden');
    
    // Auto-fechar após 5 segundos
    setTimeout(() => {
        closeToast();
    }, 5000);
}

function closeToast() {
    const toast = document.getElementById('toast');
    toast.classList.add('hidden');
}

function showStatus(message, type = 'info') {
    const statusDiv = document.getElementById('statusInfo');
    let className = 'status-info';
    if (type === 'error') className += ' error-info';
    if (type === 'warning') className += ' warning-info';
    
    statusDiv.className = className;
    statusDiv.innerHTML = message;
}

function showWarnings(warnings) {
    const statusDiv = document.getElementById('statusInfo');
    let warningHtml = statusDiv.innerHTML + '<br><br><strong>Avisos:</strong><ul>';
    warnings.forEach(warning => {
        warningHtml += `<li>${warning}</li>`;
    });
    warningHtml += '</ul>';
    statusDiv.innerHTML = warningHtml;
}

function downloadFile() {
    if (!sqlInserts) {
        showStatus('Nenhum dado para download.', 'error');
        return;
    }
    
    const tableName = document.getElementById('tableName').value.trim();
    const dialect = document.getElementById('sqlDialect').value;
    const filename = `${tableName}_inserts_${dialect}.txt`;
    
    const blob = new Blob([sqlInserts], { type: 'text/plain;charset=utf-8' });
    saveAs(blob, filename);
}

// Inicialização
document.addEventListener('DOMContentLoaded', function() {
    // Adicionar primeira coluna por padrão se não houver nenhuma
    const container = document.getElementById('columnsContainer');
    if (container.children.length === 0) {
        addColumn();
    }
    
    // Configurar scroll horizontal com Shift
    const resultWrapper = document.querySelector('.result-wrapper');
    if (resultWrapper) {
        resultWrapper.addEventListener('wheel', (e) => {
            if (e.shiftKey) {
                resultWrapper.scrollLeft += e.deltaY;
                e.preventDefault();
            }
        }, { passive: false });
    }
    
    // Listener para scroll horizontal em elementos criados dinamicamente
    document.addEventListener('wheel', (e) => {
        const target = e.target.closest('.result-wrapper');
        if (target && e.shiftKey) {
            target.scrollLeft += e.deltaY;
            e.preventDefault();
        }
    }, { passive: false });
});