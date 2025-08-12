// Variáveis globais
let financialData = [];
let filteredData = [];
let charts = {};

// Elementos DOM
const uploadArea = document.getElementById('uploadArea');
const fileInput = document.getElementById('fileInput');
const fileInfo = document.getElementById('fileInfo');
const fileName = document.getElementById('fileName');
const removeFileBtn = document.getElementById('removeFile');

// Seções
const summarySection = document.getElementById('summarySection');
const filtersSection = document.getElementById('filtersSection');
const chartsSection = document.getElementById('chartsSection');
const futureSection = document.getElementById('futureSection');

// Filtros
const periodFilter = document.getElementById('periodFilter');
const groupFilter = document.getElementById('groupFilter');
const paymentFilter = document.getElementById('paymentFilter');
const institutionFilter = document.getElementById('institutionFilter');
const customDateFilter = document.getElementById('customDateFilter');
const startDate = document.getElementById('startDate');
const endDate = document.getElementById('endDate');
const applyFiltersBtn = document.getElementById('applyFilters');
const clearFiltersBtn = document.getElementById('clearFilters');

// Inicialização
document.addEventListener('DOMContentLoaded', function() {
    initializeEventListeners();
});

function initializeEventListeners() {
    // Upload events
    uploadArea.addEventListener('click', () => fileInput.click());
    uploadArea.addEventListener('dragover', handleDragOver);
    uploadArea.addEventListener('dragleave', handleDragLeave);
    uploadArea.addEventListener('drop', handleDrop);
    fileInput.addEventListener('change', handleFileSelect);
    removeFileBtn.addEventListener('click', removeFile);

    // Filter events
    periodFilter.addEventListener('change', handlePeriodChange);
    applyFiltersBtn.addEventListener('click', applyFilters);
    clearFiltersBtn.addEventListener('click', clearFilters);
}

// Funções de upload
function handleDragOver(e) {
    e.preventDefault();
    uploadArea.classList.add('dragover');
}

function handleDragLeave(e) {
    e.preventDefault();
    uploadArea.classList.remove('dragover');
}

function handleDrop(e) {
    e.preventDefault();
    uploadArea.classList.remove('dragover');
    const files = e.dataTransfer.files;
    if (files.length > 0) {
        processFile(files[0]);
    }
}

function handleFileSelect(e) {
    const file = e.target.files[0];
    if (file) {
        processFile(file);
    }
}

function processFile(file) {
    // Validar tipo de arquivo
    const validTypes = [
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'application/vnd.ms-excel',
        'text/csv'
    ];
    
    if (!validTypes.includes(file.type) && !file.name.endsWith('.csv')) {
        alert('Por favor, selecione um arquivo .xlsx ou .csv válido.');
        return;
    }

    // Mostrar informações do arquivo
    fileName.textContent = file.name;
    uploadArea.style.display = 'none';
    fileInfo.style.display = 'flex';

    // Processar arquivo
    if (file.name.endsWith('.csv')) {
        processCSV(file);
    } else {
        processExcel(file);
    }
}

function processCSV(file) {
    const reader = new FileReader();
    reader.onload = function(e) {
        const csv = e.target.result;
        const lines = csv.split('\n');
        const headers = lines[0].split(',').map(h => h.trim());
        
        const data = [];
        for (let i = 1; i < lines.length; i++) {
            if (lines[i].trim()) {
                const values = lines[i].split(',').map(v => v.trim());
                const row = {};
                headers.forEach((header, index) => {
                    row[header] = values[index] || '';
                });
                data.push(row);
            }
        }
        
        processFinancialData(data);
    };
    reader.readAsText(file);
}

function processExcel(file) {
    const reader = new FileReader();
    reader.onload = function(e) {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        const jsonData = XLSX.utils.sheet_to_json(worksheet);
        
        processFinancialData(jsonData);
    };
    reader.readAsArrayBuffer(file);
}

function processFinancialData(rawData) {
    try {
        // Normalizar dados
        financialData = normalizeData(rawData);
        
        // Gerar lançamentos futuros
        financialData = generateFutureTransactions(financialData);
        
        // Inicializar filtros
        populateFilters();
        
        // Aplicar dados iniciais
        filteredData = [...financialData];
        
        // Atualizar interface
        updateSummary();
        updateCharts();
        updateFutureTable();
        updateMonthlyTable();
        
        // Mostrar seções
        showSections();
        
        console.log('Dados processados:', financialData);
    } catch (error) {
        console.error('Erro ao processar dados:', error);
        alert('Erro ao processar o arquivo. Verifique se o formato está correto.');
    }
}

function normalizeData(rawData) {
    return rawData.map(row => {
        // Normalizar nomes das colunas
        const normalizedRow = {};
        Object.keys(row).forEach(key => {
            const normalizedKey = normalizeColumnName(key);
            normalizedRow[normalizedKey] = row[key];
        });
        
        // Processar dados
        const data = normalizedRow.data || normalizedRow.DATA;
        const item = (normalizedRow.item || normalizedRow.ITEM || '').toUpperCase();
        const tipoPagamento = normalizedRow.tipoPagamento || normalizedRow['TIPO DE PAGAMENTO'] || '';
        const grupo = (normalizedRow.grupo || normalizedRow['GRUPO '] || normalizedRow.GRUPO || '').trim();
        const descricao = normalizedRow.descricao || normalizedRow.DESCRIÇÃO || '';
        const parcelas = parseFloat(normalizedRow.parcelas || normalizedRow.PARCELAS || 1);
        const precoTotal = parseFloat(normalizedRow.precoTotal || normalizedRow['PREÇO TOTAL'] || 0);
        const instituicao = normalizedRow.instituicao || normalizedRow.INSTITUIÇÃO || '';
        
        // Calcular valores
        const precoUn = precoTotal / parcelas;
        const valorTotal = item.includes('DÉBITO') ? -precoTotal : precoTotal;
        
        return {
            data: parseDate(data),
            item: item.includes('DÉBITO') ? 'Débito' : 'Crédito',
            tipoPagamento,
            grupo,
            descricao,
            parcelas,
            precoUn,
            precoTotal,
            valorTotal,
            instituicao,
            isOriginal: true
        };
    }).filter(row => row.data && row.precoTotal > 0);
}

function normalizeColumnName(columnName) {
    const mapping = {
        'DATA': 'data',
        'ITEM': 'item',
        'TIPO DE PAGAMENTO': 'tipoPagamento',
        'GRUPO ': 'grupo',
        'GRUPO': 'grupo',
        'DESCRIÇÃO': 'descricao',
        'PARCELAS': 'parcelas',
        'PREÇO TOTAL': 'precoTotal',
        'INSTITUIÇÃO': 'instituicao'
    };
    
    return mapping[columnName] || columnName.toLowerCase().replace(/\s+/g, '');
}

function parseDate(dateValue) {
    if (!dateValue) return null;
    
    // Se já é um objeto Date válido, retornar diretamente
    if (dateValue instanceof Date && !isNaN(dateValue.getTime())) {
        return dateValue;
    }
    
    // Se é uma string, tentar fazer parsing
    if (typeof dateValue === 'string') {
        // Remover espaços e normalizar
        const cleanDate = dateValue.trim();
        
        // Tentar diferentes formatos
        const formats = [
            /^\d{4}-\d{2}-\d{2}/, // YYYY-MM-DD
            /^\d{2}\/\d{2}\/\d{4}/, // DD/MM/YYYY
            /^\d{2}-\d{2}-\d{4}/ // DD-MM-YYYY
        ];
        
        for (let format of formats) {
            if (format.test(cleanDate)) {
                let date;
                if (cleanDate.includes('/')) {
                    // Formato DD/MM/YYYY - converter para YYYY-MM-DD
                    const parts = cleanDate.split('/');
                    if (parts.length === 3) {
                        date = new Date(`${parts[2]}-${parts[1]}-${parts[0]}`);
                    }
                } else {
                    date = new Date(cleanDate);
                }
                
                if (date && !isNaN(date.getTime())) {
                    return date;
                }
            }
        }
    }
    
    // Se é um número (formato Excel serial date)
    if (typeof dateValue === 'number') {
        // Excel armazena datas como número de dias desde 1900-01-01
        // Mas há um bug histórico: Excel considera 1900 como ano bissexto
        const excelEpoch = new Date(1900, 0, 1);
        const date = new Date(excelEpoch.getTime() + (dateValue - 1) * 24 * 60 * 60 * 1000);
        if (!isNaN(date.getTime())) {
            return date;
        }
    }
    
    // Última tentativa: conversão direta
    try {
        const date = new Date(dateValue);
        if (!isNaN(date.getTime())) {
            return date;
        }
    } catch (e) {
        console.warn('Erro ao fazer parsing da data:', dateValue, e);
    }
    
    console.warn('Data inválida encontrada:', dateValue);
    return null;
}

function generateFutureTransactions(data) {
    const allTransactions = [];
    
    data.forEach(transaction => {
        allTransactions.push(transaction);
        
        if (transaction.parcelas > 1) {
            for (let i = 1; i < transaction.parcelas; i++) {
                const futureDate = new Date(transaction.data);
                // Incrementar apenas o mês, mantendo o dia
                futureDate.setMonth(futureDate.getMonth() + i);
                
                const futureTransaction = {
                    ...transaction,
                    data: futureDate,
                    descricao: `${transaction.descricao} (${i + 1}/${transaction.parcelas})`,
                    precoTotal: transaction.precoUn,
                    valorTotal: transaction.item === 'Débito' ? -transaction.precoUn : transaction.precoUn,
                    isOriginal: false,
                    parcelaAtual: i + 1
                };
                
                allTransactions.push(futureTransaction);
            }
        }
    });
    
    return allTransactions.sort((a, b) => a.data - b.data);
}

function populateFilters() {
    // Grupos únicos
    const grupos = [...new Set(financialData.map(item => item.grupo))].filter(Boolean).sort();
    groupFilter.innerHTML = '<option value="all">Todos os grupos</option>';
    grupos.forEach(grupo => {
        const option = document.createElement('option');
        option.value = grupo;
        option.textContent = grupo;
        groupFilter.appendChild(option);
    });
    
    // Tipos de pagamento únicos
    const tiposPagamento = [...new Set(financialData.map(item => item.tipoPagamento))].filter(Boolean).sort();
    paymentFilter.innerHTML = '<option value="all">Todos os tipos</option>';
    tiposPagamento.forEach(tipo => {
        const option = document.createElement('option');
        option.value = tipo;
        option.textContent = tipo;
        paymentFilter.appendChild(option);
    });
    
    // Instituições únicas
    const instituicoes = [...new Set(financialData.map(item => item.instituicao))].filter(Boolean).sort();
    institutionFilter.innerHTML = '<option value="all">Todas as instituições</option>';
    instituicoes.forEach(instituicao => {
        const option = document.createElement('option');
        option.value = instituicao;
        option.textContent = instituicao;
        institutionFilter.appendChild(option);
    });
}

function handlePeriodChange() {
    if (periodFilter.value === 'custom') {
        customDateFilter.style.display = 'grid';
    } else {
        customDateFilter.style.display = 'none';
    }
}

function applyFilters() {
    filteredData = financialData.filter(item => {
        // Filtro de período
        if (!passesDateFilter(item.data)) return false;
        
        // Filtro de grupo
        if (groupFilter.value !== 'all' && item.grupo !== groupFilter.value) return false;
        
        // Filtro de tipo de pagamento
        if (paymentFilter.value !== 'all' && item.tipoPagamento !== paymentFilter.value) return false;
        
        // Filtro de instituição
        if (institutionFilter.value !== 'all' && item.instituicao !== institutionFilter.value) return false;
        
        return true;
    });
    
    updateSummary();
    updateCharts();
    updateFutureTable();
}

function passesDateFilter(date) {
    const now = new Date();
    const itemDate = new Date(date);
    
    switch (periodFilter.value) {
        case 'all':
            return true;
        case 'current-month':
            return itemDate.getMonth() === now.getMonth() && itemDate.getFullYear() === now.getFullYear();
        case 'last-month':
            const lastMonth = new Date(now.getFullYear(), now.getMonth() - 1, 1);
            return itemDate.getMonth() === lastMonth.getMonth() && itemDate.getFullYear() === lastMonth.getFullYear();
        case 'last-3-months':
            const threeMonthsAgo = new Date(now.getFullYear(), now.getMonth() - 3, 1);
            return itemDate >= threeMonthsAgo;
        case 'custom':
            const start = startDate.value ? new Date(startDate.value) : new Date('1900-01-01');
            const end = endDate.value ? new Date(endDate.value) : new Date('2100-12-31');
            return itemDate >= start && itemDate <= end;
        default:
            return true;
    }
}

function clearFilters() {
    periodFilter.value = 'all';
    groupFilter.value = 'all';
    paymentFilter.value = 'all';
    institutionFilter.value = 'all';
    startDate.value = '';
    endDate.value = '';
    customDateFilter.style.display = 'none';
    
    filteredData = [...financialData];
    updateSummary();
    updateCharts();
    updateFutureTable();
}

function updateSummary() {
    const totalIncome = filteredData
        .filter(item => item.item === 'Crédito')
        .reduce((sum, item) => sum + Math.abs(item.valorTotal), 0);
    
    const totalExpense = filteredData
        .filter(item => item.item === 'Débito')
        .reduce((sum, item) => sum + Math.abs(item.valorTotal), 0);
    
    const currentBalance = totalIncome - totalExpense;
    
    // Projeção futura (próximos 6 meses)
    const sixMonthsFromNow = new Date();
    sixMonthsFromNow.setMonth(sixMonthsFromNow.getMonth() + 6);
    
    const futureTransactions = financialData.filter(item => 
        item.data > new Date() && item.data <= sixMonthsFromNow
    );
    
    const futureIncome = futureTransactions
        .filter(item => item.item === 'Crédito')
        .reduce((sum, item) => sum + Math.abs(item.valorTotal), 0);
    
    const futureExpense = futureTransactions
        .filter(item => item.item === 'Débito')
        .reduce((sum, item) => sum + Math.abs(item.valorTotal), 0);
    
    const futureProjection = currentBalance + futureIncome - futureExpense;
    
    // Atualizar interface
    document.getElementById('totalIncome').textContent = formatCurrency(totalIncome);
    document.getElementById('totalExpense').textContent = formatCurrency(totalExpense);
    document.getElementById('currentBalance').textContent = formatCurrency(currentBalance);
    document.getElementById('currentBalance').className = `amount ${currentBalance >= 0 ? 'positive' : 'negative'}`;
    document.getElementById('futureProjection').textContent = formatCurrency(futureProjection);
    document.getElementById('futureProjection').className = `amount ${futureProjection >= 0 ? 'positive' : 'negative'}`;
}

function formatCurrency(value) {
    return new Intl.NumberFormat('pt-BR', {
        style: 'currency',
        currency: 'BRL'
    }).format(value);
}

function removeFile() {
    fileInput.value = '';
    uploadArea.style.display = 'block';
    fileInfo.style.display = 'none';
    
    // Limpar dados
    financialData = [];
    filteredData = [];
    
    // Ocultar seções
    hideSections();
    
    // Destruir gráficos
    Object.values(charts).forEach(chart => chart.destroy());
    charts = {};
}

function showSections() {
    summarySection.style.display = 'block';
    filtersSection.style.display = 'block';
    chartsSection.style.display = 'block';
    futureSection.style.display = 'block';
    
    // Adicionar animação
    [summarySection, filtersSection, chartsSection, futureSection].forEach((section, index) => {
        setTimeout(() => {
            section.classList.add('fade-in');
        }, index * 200);
    });
}

function hideSections() {
    summarySection.style.display = 'none';
    filtersSection.style.display = 'none';
    chartsSection.style.display = 'none';
    futureSection.style.display = 'none';
}

// Placeholder para funções de gráficos (serão implementadas na próxima fase)
function updateCharts() {
    updateGroupChart();
    updateBalanceChart();
    updateInstitutionChart();
}

function updateGroupChart() {
    const ctx = document.getElementById('groupChart').getContext('2d');
    
    // Destruir gráfico anterior se existir
    if (charts.groupChart) {
        charts.groupChart.destroy();
    }
    
    // Agrupar dados por grupo (apenas débitos)
    const groupData = {};
    filteredData
        .filter(item => item.item === 'Débito')
        .forEach(item => {
            if (!groupData[item.grupo]) {
                groupData[item.grupo] = 0;
            }
            groupData[item.grupo] += Math.abs(item.valorTotal);
        });
    
    const labels = Object.keys(groupData);
    const data = Object.values(groupData);
    const colors = generateColors(labels.length);
    
    charts.groupChart = new Chart(ctx, {
        type: 'doughnut',
        data: {
            labels: labels,
            datasets: [{
                data: data,
                backgroundColor: colors,
                borderWidth: 2,
                borderColor: '#fff'
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: {
                    position: 'bottom',
                    labels: {
                        padding: 20,
                        usePointStyle: true
                    }
                },
                tooltip: {
                    callbacks: {
                        label: function(context) {
                            const value = formatCurrency(context.parsed);
                            const total = context.dataset.data.reduce((a, b) => a + b, 0);
                            const percentage = ((context.parsed / total) * 100).toFixed(1);
                            return `${context.label}: ${value} (${percentage}%)`;
                        }
                    }
                }
            }
        }
    });
}

function updateBalanceChart() {
    const ctx = document.getElementById('balanceChart').getContext('2d');
    
    // Destruir gráfico anterior se existir
    if (charts.balanceChart) {
        charts.balanceChart.destroy();
    }
    
    // Agrupar dados por mês
    const monthlyData = {};
    
    filteredData.forEach(item => {
        // Garantir que a data seja válida
        const date = new Date(item.data);
        if (isNaN(date.getTime())) {
            console.warn('Data inválida encontrada:', item.data);
            return;
        }
        
        const monthKey = `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}`;
        
        if (!monthlyData[monthKey]) {
            monthlyData[monthKey] = { income: 0, expense: 0, balance: 0 };
        }
        
        if (item.item === 'Crédito') {
            monthlyData[monthKey].income += Math.abs(item.valorTotal);
        } else {
            monthlyData[monthKey].expense += Math.abs(item.valorTotal);
        }
    });
    
    // Calcular saldo acumulado
    let accumulatedBalance = 0;
    const sortedMonths = Object.keys(monthlyData).sort();
    
    sortedMonths.forEach(month => {
        accumulatedBalance += monthlyData[month].income - monthlyData[month].expense;
        monthlyData[month].balance = accumulatedBalance;
    });
    
    // Criar labels formatados corretamente
    const labels = sortedMonths.map(month => {
        const [year, monthNum] = month.split('-');
        const monthNames = [
            'Jan', 'Fev', 'Mar', 'Abr', 'Mai', 'Jun',
            'Jul', 'Ago', 'Set', 'Out', 'Nov', 'Dez'
        ];
        return `${monthNames[parseInt(monthNum) - 1]}/${year}`;
    });
    
    const balanceData = sortedMonths.map(month => monthlyData[month].balance);
    const incomeData = sortedMonths.map(month => monthlyData[month].income);
    const expenseData = sortedMonths.map(month => monthlyData[month].expense);
    
    charts.balanceChart = new Chart(ctx, {
        type: 'line',
        data: {
            labels: labels,
            datasets: [
                {
                    label: 'Saldo Acumulado',
                    data: balanceData,
                    borderColor: '#007bff',
                    backgroundColor: 'rgba(0, 123, 255, 0.1)',
                    fill: true,
                    tension: 0.4,
                    borderWidth: 3
                },
                {
                    label: 'Receitas',
                    data: incomeData,
                    borderColor: '#28a745',
                    backgroundColor: 'rgba(40, 167, 69, 0.1)',
                    fill: false,
                    tension: 0.4,
                    borderWidth: 2
                },
                {
                    label: 'Despesas',
                    data: expenseData,
                    borderColor: '#dc3545',
                    backgroundColor: 'rgba(220, 53, 69, 0.1)',
                    fill: false,
                    tension: 0.4,
                    borderWidth: 2
                }
            ]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: {
                    position: 'top',
                    labels: {
                        usePointStyle: true,
                        padding: 20
                    }
                },
                tooltip: {
                    mode: 'index',
                    intersect: false,
                    callbacks: {
                        label: function(context) {
                            return `${context.dataset.label}: ${formatCurrency(context.parsed.y)}`;
                        }
                    }
                }
            },
            scales: {
                y: {
                    beginAtZero: false,
                    ticks: {
                        callback: function(value) {
                            return formatCurrency(value);
                        }
                    }
                }
            },
            interaction: {
                mode: 'nearest',
                axis: 'x',
                intersect: false
            }
        }
    });
}

function updateInstitutionChart() {
    const ctx = document.getElementById('institutionChart').getContext('2d');
    
    // Destruir gráfico anterior se existir
    if (charts.institutionChart) {
        charts.institutionChart.destroy();
    }
    
    // Agrupar dados por instituição (apenas débitos para mostrar gastos)
    const institutionData = {};
    filteredData
        .filter(item => item.item === 'Débito')
        .forEach(item => {
            if (!institutionData[item.instituicao]) {
                institutionData[item.instituicao] = 0;
            }
            institutionData[item.instituicao] += Math.abs(item.valorTotal);
        });
    
    const labels = Object.keys(institutionData);
    const data = Object.values(institutionData);
    const colors = generateColors(labels.length);
    
    charts.institutionChart = new Chart(ctx, {
        type: 'bar',
        data: {
            labels: labels,
            datasets: [{
                label: 'Gastos por Instituição',
                data: data,
                backgroundColor: colors,
                borderColor: colors.map(color => color.replace('0.8', '1')),
                borderWidth: 2
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: {
                    display: false
                },
                tooltip: {
                    callbacks: {
                        label: function(context) {
                            const value = formatCurrency(context.parsed.y);
                            const total = context.dataset.data.reduce((a, b) => a + b, 0);
                            const percentage = ((context.parsed.y / total) * 100).toFixed(1);
                            return `${context.label}: ${value} (${percentage}%)`;
                        }
                    }
                }
            },
            scales: {
                y: {
                    beginAtZero: true,
                    ticks: {
                        callback: function(value) {
                            return formatCurrency(value);
                        }
                    }
                },
                x: {
                    ticks: {
                        maxRotation: 45,
                        minRotation: 0
                    }
                }
            }
        }
    });
}

function generateColors(count) {
    const colors = [
        '#FF6384', '#36A2EB', '#FFCE56', '#4BC0C0', '#9966FF',
        '#FF9F40', '#FF6384', '#C9CBCF', '#4BC0C0', '#FF6384',
        '#36A2EB', '#FFCE56', '#4BC0C0', '#9966FF', '#FF9F40'
    ];
    
    return colors.slice(0, count);
}

function updateFutureTable() {
    const futureTableBody = document.getElementById('futureTableBody');
    futureTableBody.innerHTML = '';
    
    // Filtrar lançamentos futuros (próximos 12 meses)
    const now = new Date();
    const twelveMonthsFromNow = new Date();
    twelveMonthsFromNow.setMonth(twelveMonthsFromNow.getMonth() + 12);
    
    // Pegar apenas transações que não são originais (são parcelas futuras) ou originais com data futura
    const futureTransactions = financialData
        .filter(item => {
            const itemDate = new Date(item.data);
            return (itemDate > now && itemDate <= twelveMonthsFromNow) || 
                   (!item.isOriginal && itemDate <= twelveMonthsFromNow);
        })
        .sort((a, b) => new Date(a.data) - new Date(b.data));
    
    if (futureTransactions.length === 0) {
        const row = futureTableBody.insertRow();
        const cell = row.insertCell(0);
        cell.colSpan = 5;
        cell.textContent = 'Nenhum lançamento futuro encontrado nos próximos 12 meses.';
        cell.style.textAlign = 'center';
        cell.style.padding = '20px';
        cell.style.color = '#666';
        return;
    }
    
    futureTransactions.forEach(transaction => {
        const row = futureTableBody.insertRow();
        
        // Data
        const dateCell = row.insertCell(0);
        const transactionDate = new Date(transaction.data);
        dateCell.textContent = transactionDate.toLocaleDateString('pt-BR');
        
        // Descrição
        const descCell = row.insertCell(1);
        descCell.textContent = transaction.descricao;
        
        // Grupo
        const groupCell = row.insertCell(2);
        groupCell.textContent = transaction.grupo;
        
        // Valor
        const valueCell = row.insertCell(3);
        valueCell.textContent = formatCurrency(Math.abs(transaction.valorTotal));
        valueCell.className = transaction.item === 'Crédito' ? 'positive' : 'negative';
        
        // Parcela
        const installmentCell = row.insertCell(4);
        if (transaction.parcelaAtual) {
            installmentCell.textContent = `${transaction.parcelaAtual}/${transaction.parcelas}`;
        } else {
            installmentCell.textContent = transaction.parcelas > 1 ? `1/${transaction.parcelas}` : 'À vista';
        }
    });
}


// Funções para controle de abas
function showTab(tabName) {
    // Remover classe active de todos os botões e conteúdos
    document.querySelectorAll('.tab-button').forEach(btn => btn.classList.remove('active'));
    document.querySelectorAll('.tab-content').forEach(content => content.classList.remove('active'));
    
    // Adicionar classe active ao botão e conteúdo selecionados
    event.target.classList.add('active');
    document.getElementById(`${tabName}-tab`).classList.add('active');
}

// Função para atualizar tabela de compilado mensal
function updateMonthlyTable() {
    const monthlyTableBody = document.getElementById('monthlyTableBody');
    monthlyTableBody.innerHTML = '';
    
    // Filtrar lançamentos futuros (próximos 12 meses)
    const now = new Date();
    const twelveMonthsFromNow = new Date();
    twelveMonthsFromNow.setMonth(twelveMonthsFromNow.getMonth() + 12);
    
    const futureTransactions = financialData
        .filter(item => {
            const itemDate = new Date(item.data);
            return (itemDate > now && itemDate <= twelveMonthsFromNow) || 
                   (!item.isOriginal && itemDate <= twelveMonthsFromNow);
        });
    
    if (futureTransactions.length === 0) {
        const row = monthlyTableBody.insertRow();
        const cell = row.insertCell(0);
        cell.colSpan = 4;
        cell.textContent = 'Nenhum lançamento futuro encontrado nos próximos 12 meses.';
        cell.style.textAlign = 'center';
        cell.style.padding = '20px';
        cell.style.color = '#666';
        return;
    }
    
    // Agrupar por mês
    const monthlyData = {};
    
    futureTransactions.forEach(transaction => {
        const date = new Date(transaction.data);
        const monthKey = `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}`;
        const monthLabel = `${getMonthName(date.getMonth())}/${date.getFullYear()}`;
        
        if (!monthlyData[monthKey]) {
            monthlyData[monthKey] = {
                label: monthLabel,
                count: 0,
                total: 0,
                transactions: []
            };
        }
        
        monthlyData[monthKey].count++;
        monthlyData[monthKey].total += Math.abs(transaction.valorTotal);
        monthlyData[monthKey].transactions.push(transaction);
    });
    
    // Ordenar por data
    const sortedMonths = Object.keys(monthlyData).sort();
    
    sortedMonths.forEach(monthKey => {
        const monthData = monthlyData[monthKey];
        const row = monthlyTableBody.insertRow();
        
        // Mês/Ano
        const monthCell = row.insertCell(0);
        monthCell.textContent = monthData.label;
        monthCell.style.fontWeight = 'bold';
        
        // Total de Lançamentos
        const countCell = row.insertCell(1);
        countCell.textContent = monthData.count;
        countCell.style.textAlign = 'center';
        
        // Valor Total
        const totalCell = row.insertCell(2);
        totalCell.textContent = formatCurrency(monthData.total);
        totalCell.style.fontWeight = 'bold';
        totalCell.className = 'negative'; // Assumindo que são principalmente despesas
        
        // Detalhes
        const detailsCell = row.insertCell(3);
        const detailsList = document.createElement('ul');
        detailsList.className = 'monthly-details';
        
        // Agrupar por descrição
        const groupedTransactions = {};
        monthData.transactions.forEach(t => {
            const key = t.descricao;
            if (!groupedTransactions[key]) {
                groupedTransactions[key] = { count: 0, total: 0 };
            }
            groupedTransactions[key].count++;
            groupedTransactions[key].total += Math.abs(t.valorTotal);
        });
        
        Object.entries(groupedTransactions).forEach(([desc, data]) => {
            const listItem = document.createElement('li');
            listItem.textContent = `${desc}: ${formatCurrency(data.total)}`;
            if (data.count > 1) {
                listItem.textContent += ` (${data.count}x)`;
            }
            detailsList.appendChild(listItem);
        });
        
        detailsCell.appendChild(detailsList);
    });
}

// Função auxiliar para obter nome do mês
function getMonthName(monthIndex) {
    const months = [
        'Jan', 'Fev', 'Mar', 'Abr', 'Mai', 'Jun',
        'Jul', 'Ago', 'Set', 'Out', 'Nov', 'Dez'
    ];
    return months[monthIndex];
}

