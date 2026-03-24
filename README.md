<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0, user-scalable=yes">
    <title>Claro Dashboard | Business Intelligence</title>
    <!-- Chart.js CDN para gráficos -->
    <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js"></script>
    <!-- SheetJS para leer CSV -->
    <script src="https://cdn.sheetjs.com/xlsx-0.20.2/package/dist/xlsx.full.min.js"></script>
    <!-- Font Awesome para iconos -->
    <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css">
    <style>
        * {
            margin: 0;
            padding: 0;
            box-sizing: border-box;
            font-family: 'Segoe UI', 'Roboto', 'Helvetica Neue', 'Arial', sans-serif;
        }

        body {
            background: linear-gradient(135deg, #f5f5f5 0%, #e8e8e8 100%);
            padding: 0;
            min-height: 100vh;
        }

        .dashboard-container {
            max-width: 1600px;
            margin: 0 auto;
            padding: 20px;
        }

        /* Header Rojo Claro */
        .claro-header {
            background: linear-gradient(135deg, #e00000 0%, #b00000 100%);
            border-radius: 20px;
            margin-bottom: 25px;
            box-shadow: 0 10px 30px rgba(224,0,0,0.2);
            overflow: hidden;
            position: relative;
        }

        .claro-header::before {
            content: "";
            position: absolute;
            top: -50%;
            right: -20%;
            width: 300px;
            height: 300px;
            background: radial-gradient(circle, rgba(255,255,255,0.15) 0%, rgba(255,255,255,0) 70%);
            border-radius: 50%;
        }

        .header-content {
            padding: 28px 32px;
            position: relative;
            z-index: 1;
        }

        .logo-area {
            display: flex;
            align-items: center;
            gap: 15px;
            margin-bottom: 15px;
            flex-wrap: wrap;
        }

        .claro-logo {
            font-size: 2.5rem;
            font-weight: 800;
            color: white;
            letter-spacing: -1px;
            text-shadow: 2px 2px 4px rgba(0,0,0,0.2);
        }

        .claro-logo span {
            font-weight: 300;
            opacity: 0.9;
        }

        .tagline {
            color: rgba(255,255,255,0.95);
            font-size: 0.9rem;
            border-left: 3px solid white;
            padding-left: 15px;
            margin-left: 10px;
            font-weight: 500;
        }

        .header-stats {
            display: flex;
            justify-content: space-between;
            align-items: flex-end;
            flex-wrap: wrap;
            gap: 20px;
            margin-top: 20px;
        }

        .update-badge {
            background: rgba(255,255,255,0.2);
            backdrop-filter: blur(10px);
            padding: 8px 18px;
            border-radius: 50px;
            font-size: 0.8rem;
            color: white;
            display: inline-flex;
            align-items: center;
            gap: 8px;
            font-weight: 500;
        }

        .refresh-btn {
            background: rgba(255,255,255,0.2);
            border: none;
            color: white;
            padding: 8px 18px;
            border-radius: 50px;
            font-size: 0.8rem;
            cursor: pointer;
            transition: all 0.3s;
            display: inline-flex;
            align-items: center;
            gap: 8px;
            font-weight: 500;
        }

        .refresh-btn:hover {
            background: rgba(255,255,255,0.3);
            transform: scale(1.02);
        }

        /* Filtros card */
        .filters-card {
            background: white;
            border-radius: 20px;
            padding: 24px 28px;
            margin-bottom: 28px;
            box-shadow: 0 4px 20px rgba(0,0,0,0.08);
            border: 1px solid #e0e0e0;
        }

        .filters-title {
            display: flex;
            align-items: center;
            gap: 10px;
            margin-bottom: 20px;
            color: #e00000;
            font-weight: 700;
            font-size: 1rem;
        }

        .filters-grid {
            display: flex;
            flex-wrap: wrap;
            gap: 20px;
            align-items: flex-end;
        }

        .filter-group {
            flex: 1;
            min-width: 180px;
        }

        .filter-group label {
            display: block;
            font-weight: 700;
            color: #4a4a4a;
            margin-bottom: 8px;
            font-size: 0.8rem;
            text-transform: uppercase;
            letter-spacing: 0.5px;
        }

        .filter-group label i {
            margin-right: 6px;
            color: #e00000;
        }

        .filter-group select, .filter-group input {
            width: 100%;
            padding: 12px 16px;
            border: 2px solid #e0e0e0;
            border-radius: 12px;
            font-size: 0.9rem;
            background: white;
            transition: all 0.3s;
            cursor: pointer;
            font-weight: 500;
        }

        .filter-group select:hover, .filter-group input:hover {
            border-color: #e00000;
        }

        .filter-group select:focus, .filter-group input:focus {
            outline: none;
            border-color: #e00000;
            box-shadow: 0 0 0 3px rgba(224,0,0,0.1);
        }

        .date-range {
            display: flex;
            gap: 10px;
            align-items: center;
        }

        .date-range input {
            flex: 1;
        }

        .apply-btn {
            background: linear-gradient(135deg, #e00000 0%, #b00000 100%);
            color: white;
            border: none;
            border-radius: 12px;
            padding: 12px 28px;
            font-weight: 700;
            cursor: pointer;
            transition: all 0.3s;
            display: inline-flex;
            align-items: center;
            gap: 8px;
            font-size: 0.9rem;
            box-shadow: 0 2px 4px rgba(224,0,0,0.3);
        }

        .apply-btn:hover {
            transform: translateY(-2px);
            box-shadow: 0 8px 20px rgba(224,0,0,0.4);
        }

        /* KPI Cards */
        .kpi-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(280px, 1fr));
            gap: 24px;
            margin-bottom: 32px;
        }

        .kpi-card-claro {
            background: white;
            border-radius: 20px;
            padding: 24px;
            box-shadow: 0 4px 15px rgba(0,0,0,0.08);
            transition: all 0.3s;
            position: relative;
            overflow: hidden;
            border-left: 4px solid #e00000;
        }

        .kpi-card-claro:hover {
            transform: translateY(-5px);
            box-shadow: 0 12px 30px rgba(224,0,0,0.15);
        }

        .kpi-icon {
            font-size: 2rem;
            color: #e00000;
            margin-bottom: 15px;
        }

        .kpi-title {
            font-size: 0.85rem;
            text-transform: uppercase;
            color: #6c757d;
            letter-spacing: 1px;
            font-weight: 700;
            margin-bottom: 10px;
        }

        .kpi-value {
            font-size: 2.8rem;
            font-weight: 800;
            color: #2c3e50;
            line-height: 1;
        }

        .kpi-trend {
            font-size: 0.75rem;
            color: #e00000;
            margin-top: 10px;
            font-weight: 600;
        }

        /* Gráfico */
        .chart-card {
            background: white;
            border-radius: 20px;
            padding: 24px;
            margin-bottom: 32px;
            box-shadow: 0 4px 15px rgba(0,0,0,0.08);
        }

        .chart-header {
            display: flex;
            align-items: center;
            gap: 12px;
            margin-bottom: 24px;
            padding-bottom: 16px;
            border-bottom: 2px solid #f0f0f0;
        }

        .chart-header i {
            font-size: 1.8rem;
            color: #e00000;
        }

        .chart-header h3 {
            color: #2c3e50;
            font-weight: 700;
            font-size: 1.3rem;
        }

        canvas {
            max-height: 400px;
            width: 100%;
        }

        /* Tabla */
        .table-card {
            background: white;
            border-radius: 20px;
            padding: 24px;
            box-shadow: 0 4px 15px rgba(0,0,0,0.08);
            overflow-x: auto;
        }

        .table-header {
            display: flex;
            align-items: center;
            gap: 12px;
            margin-bottom: 24px;
            padding-bottom: 16px;
            border-bottom: 2px solid #f0f0f0;
        }

        .table-header i {
            font-size: 1.5rem;
            color: #e00000;
        }

        .table-header h3 {
            color: #2c3e50;
            font-weight: 700;
            font-size: 1.2rem;
        }

        .client-table {
            width: 100%;
            border-collapse: collapse;
            font-size: 0.85rem;
            min-width: 1000px;
        }

        .client-table th {
            background: linear-gradient(135deg, #f8f9fa 0%, #f1f3f5 100%);
            color: #e00000;
            padding: 14px 12px;
            text-align: left;
            font-weight: 800;
            font-size: 0.8rem;
            text-transform: uppercase;
            letter-spacing: 0.5px;
            border-bottom: 2px solid #e00000;
        }

        .client-table td {
            padding: 12px;
            border-bottom: 1px solid #e9ecef;
            color: #495057;
        }

        .client-table tr:hover {
            background: #fff5f5;
        }

        .footer-claro {
            text-align: center;
            margin-top: 32px;
            padding: 20px;
            background: white;
            border-radius: 16px;
            font-size: 0.75rem;
            color: #6c757d;
            border-top: 1px solid #e9ecef;
        }

        .loading-overlay {
            position: fixed;
            top: 0;
            left: 0;
            right: 0;
            bottom: 0;
            background: rgba(0,0,0,0.5);
            display: none;
            justify-content: center;
            align-items: center;
            z-index: 1000;
        }

        .loading-spinner {
            background: white;
            padding: 20px 40px;
            border-radius: 20px;
            display: flex;
            flex-direction: column;
            align-items: center;
            gap: 15px;
        }

        .loading-spinner i {
            font-size: 2rem;
            color: #e00000;
        }

        @media (max-width: 768px) {
            .dashboard-container { padding: 12px; }
            .kpi-value { font-size: 2rem; }
            .filters-grid { flex-direction: column; }
            .date-range { flex-direction: column; }
        }
    </style>
</head>
<body>
<div class="dashboard-container">
    <!-- Header Rojo Claro -->
    <div class="claro-header">
        <div class="header-content">
            <div class="logo-area">
                <div class="claro-logo">CLARO<span> | BUSINESS INTELLIGENCE</span></div>
                <div class="tagline">El Salvador | Datos en Tiempo Real</div>
            </div>
            <div class="header-stats">
                <div class="update-badge">
                    <i class="fas fa-sync-alt"></i>
                    <span id="updateTimestamp">Cargando datos...</span>
                </div>
                <button class="refresh-btn" id="manualRefreshBtn">
                    <i class="fas fa-arrow-rotate-right"></i> Actualizar Ahora
                </button>
            </div>
        </div>
    </div>

    <!-- Filtros -->
    <div class="filters-card">
        <div class="filters-title">
            <i class="fas fa-sliders-h"></i>
            <span>PANEL DE CONTROL Y FILTRADO</span>
        </div>
        <div class="filters-grid">
            <div class="filter-group">
                <label><i class="fas fa-user-tie"></i> VENDEDOR</label>
                <select id="vendedorFilter">
                    <option value="todos">Todos los vendedores</option>
                </select>
            </div>
            <div class="filter-group">
                <label><i class="fas fa-chalkboard-user"></i> SUPERVISOR</label>
                <select id="supervisorFilter">
                    <option value="todos">Todos los supervisores</option>
                </select>
            </div>
            <div class="filter-group">
                <label><i class="fas fa-calendar-alt"></i> RANGO DE FECHAS</label>
                <div class="date-range">
                    <input type="date" id="fechaInicio">
                    <span>→</span>
                    <input type="date" id="fechaFin">
                </div>
            </div>
            <div class="filter-group">
                <button id="aplicarFiltros" class="apply-btn">
                    <i class="fas fa-chart-line"></i> APLICAR FILTROS
                </button>
            </div>
        </div>
    </div>

    <!-- KPIs -->
    <div class="kpi-grid">
        <div class="kpi-card-claro">
            <div class="kpi-icon"><i class="fas fa-boxes"></i></div>
            <div class="kpi-title">Suma Total de Productos</div>
            <div class="kpi-value" id="sumaTotalProductos">-</div>
            <div class="kpi-trend"><i class="fas fa-chart-line"></i> Productos comercializados</div>
        </div>
        <div class="kpi-card-claro">
            <div class="kpi-icon"><i class="fas fa-users"></i></div>
            <div class="kpi-title">Total de Clientes</div>
            <div class="kpi-value" id="totalClientes">-</div>
            <div class="kpi-trend"><i class="fas fa-user-plus"></i> Clientes activos</div>
        </div>
        <div class="kpi-card-claro">
            <div class="kpi-icon"><i class="fas fa-chart-simple"></i></div>
            <div class="kpi-title">Promedio de Productos por Cliente</div>
            <div class="kpi-value" id="promedioClientes">-</div>
            <div class="kpi-trend"><i class="fas fa-chart-line"></i> Rendimiento comercial</div>
        </div>
    </div>

    <!-- Gráfico -->
    <div class="chart-card">
        <div class="chart-header">
            <i class="fas fa-chart-line"></i>
            <h3>Evolución Diaria de Productos Vendidos</h3>
        </div>
        <canvas id="timeChart" width="800" height="350"></canvas>
    </div>

    <!-- Tabla -->
    <div class="table-card">
        <div class="table-header">
            <i class="fas fa-table-list"></i>
            <h3>Detalle de Clientes - Información Comercial</h3>
        </div>
        <table class="client-table" id="clientTable">
            <thead>
                <tr>
                    <th><i class="fas fa-user"></i> NOMBRE DE CLIENTES</th>
                    <th><i class="fas fa-id-card"></i> DUI</th>
                    <th><i class="fas fa-tag"></i> PAQUETE</th>
                    <th><i class="fas fa-dollar-sign"></i> VALOR</th>
                    <th><i class="fas fa-phone-alt"></i> CONTACTO</th>
                    <th><i class="fas fa-barcode"></i> ID</th>
                    <th><i class="fas fa-file-invoice"></i> SOL</th>
                    <th><i class="fas fa-sticky-note"></i> ND</th>
                </tr>
            </thead>
            <tbody id="clientTableBody">
                <tr><td colspan="8" style="text-align: center;"><i class="fas fa-spinner fa-spin"></i> Cargando información comercial...</td></tr>
            </tbody>
        </table>
    </div>

    <div class="footer-claro">
        <i class="fas fa-chart-pie"></i> Dashboard Corporativo Claro | Datos actualizados automáticamente desde la fuente oficial
        <br>
        <small>© 2026 Claro El Salvador - Red & White Intelligence Edition | Actualización en tiempo real</small>
    </div>
</div>

<script>
    // ============================================================
    // URL PÚBLICA DE LA HOJA DE CÁLCULO CON ANTI-CACHÉ INTEGRADO
    // ============================================================
    const BASE_URL = "https://docs.google.com/spreadsheets/d/e/2PACX-1vQ1JCfPtMwmrUKi4PMmxGEZsCBRrje_LUKN7vgjCfEOLJynimnNpelB9-cVayUlAHCp36g3oM6OMajN/pub?gid=1592038904&single=true&output=csv";
    
    // Función para obtener URL con timestamp anti-caché
    function getUrlWithTimestamp() {
        return BASE_URL + "&_t=" + new Date().getTime();
    }
    
    let rawData = [];
    let chartInstance = null;
    let isLoading = false;

    // Parseo de fechas en formato "1-mar", "2-mar", etc.
    function parseFechaClaro(fechaStr) {
        if (!fechaStr) return null;
        const partes = String(fechaStr).trim().split('-');
        if(partes.length === 2){
            let dia = parseInt(partes[0]);
            let mesAbr = partes[1].toLowerCase();
            const meses = {ene:0,feb:1,mar:2,abr:3,may:4,jun:5,jul:6,ago:7,sep:8,oct:9,nov:10,dic:11};
            let mesNum = meses[mesAbr];
            if(!isNaN(dia) && mesNum !== undefined){
                return new Date(2026, mesNum, dia);
            }
        }
        const d = new Date(fechaStr);
        return isNaN(d.getTime()) ? null : d;
    }

    function formatDateYMD(date){
        if(!date) return '';
        let y = date.getFullYear();
        let m = String(date.getMonth()+1).padStart(2,'0');
        let d = String(date.getDate()).padStart(2,'0');
        return `${y}-${m}-${d}`;
    }

    async function cargarDatosCSV() {
        if (isLoading) return;
        isLoading = true;
        
        // Mostrar estado de carga
        document.getElementById("updateTimestamp").innerHTML = '<i class="fas fa-spinner fa-spin"></i> Actualizando datos...';
        document.getElementById("clientTableBody").innerHTML = '<tr><td colspan="8" style="text-align: center;"><i class="fas fa-spinner fa-spin"></i> Cargando información comercial...</td></tr>';
        
        try {
            const url = getUrlWithTimestamp(); // URL con anti-caché
            const response = await fetch(url);
            const csvText = await response.text();
            const workbook = XLSX.read(csvText, {type: 'string', raw: true});
            const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
            const json = XLSX.utils.sheet_to_json(firstSheet, {defval: ""});
            
            rawData = json.map(row => {
                let fechaRaw = row["FECHA"] || "";
                let fechaDate = parseFechaClaro(fechaRaw);
                let totalProd = parseFloat(row["TOTAL DE PRODUCTOS"]);
                if(isNaN(totalProd)) totalProd = 0;
                return {
                    ...row,
                    fechaObj: fechaDate,
                    totalProductosNum: totalProd,
                    VENDEDOR: row["VENDEDOR"] || "No asignado",
                    SUPERVISOR: row["SUPERVISOR"] || "No asignado",
                    "NOMBRE DE CLIENTES": row["NOMBRE DE CLIENTES"] || "Sin nombre",
                    DUI: row["DUI"] || "",
                    PAQUETE: row["PAQUETE"] || "",
                    VALOR: row["VALOR"] || "",
                    CONTACTO: row["CONTACTO"] || "",
                    ID: row["ID"] || "",
                    SOL: row["SOL"] || "",
                    ND: row["ND"] || ""
                };
            });
            
            poblarFiltros();
            aplicarFiltrosYActualizar();
            
            const fechaActual = new Date().toLocaleString();
            document.getElementById("updateTimestamp").innerHTML = `<i class="fas fa-check-circle"></i> Actualizado: ${fechaActual}`;
            
        } catch (error) {
            console.error("Error cargando CSV:", error);
            document.getElementById("updateTimestamp").innerHTML = '<i class="fas fa-exclamation-triangle"></i> Error de conexión';
            document.getElementById("clientTableBody").innerHTML = '<tr><td colspan="8" style="text-align: center; color: #e00000;"><i class="fas fa-exclamation-triangle"></i> Error al cargar datos. Verifique su conexión a internet.</td></tr>';
        } finally {
            isLoading = false;
        }
    }

    function poblarFiltros() {
        const vendedoresSet = new Set();
        const supervisoresSet = new Set();
        rawData.forEach(row => {
            if(row.VENDEDOR) vendedoresSet.add(row.VENDEDOR);
            if(row.SUPERVISOR) supervisoresSet.add(row.SUPERVISOR);
        });
        
        const vendedorSelect = document.getElementById("vendedorFilter");
        vendedorSelect.innerHTML = '<option value="todos">📊 Todos los vendedores</option>';
        Array.from(vendedoresSet).sort().forEach(v => {
            vendedorSelect.innerHTML += `<option value="${escapeHtml(v)}">👤 ${escapeHtml(v)}</option>`;
        });
        
        const supSelect = document.getElementById("supervisorFilter");
        supSelect.innerHTML = '<option value="todos">📋 Todos los supervisores</option>';
        Array.from(supervisoresSet).sort().forEach(s => {
            supSelect.innerHTML += `<option value="${escapeHtml(s)}">👔 ${escapeHtml(s)}</option>`;
        });
        
        const fechasValidas = rawData.filter(r => r.fechaObj).map(r => r.fechaObj);
        if(fechasValidas.length){
            let minDate = new Date(Math.min(...fechasValidas));
            let maxDate = new Date(Math.max(...fechasValidas));
            document.getElementById("fechaInicio").value = formatDateYMD(minDate);
            document.getElementById("fechaFin").value = formatDateYMD(maxDate);
        }
    }

    function filtrarDatos() {
        let datosFiltrados = [...rawData];
        const vendedor = document.getElementById("vendedorFilter").value;
        const supervisor = document.getElementById("supervisorFilter").value;
        const fechaInicioStr = document.getElementById("fechaInicio").value;
        const fechaFinStr = document.getElementById("fechaFin").value;
        
        if(vendedor !== "todos") {
            datosFiltrados = datosFiltrados.filter(row => row.VENDEDOR === vendedor);
        }
        if(supervisor !== "todos") {
            datosFiltrados = datosFiltrados.filter(row => row.SUPERVISOR === supervisor);
        }
        if(fechaInicioStr && fechaFinStr) {
            const start = new Date(fechaInicioStr);
            const end = new Date(fechaFinStr);
            end.setHours(23,59,59);
            datosFiltrados = datosFiltrados.filter(row => {
                if(!row.fechaObj) return false;
                return row.fechaObj >= start && row.fechaObj <= end;
            });
        }
        return datosFiltrados;
    }

    function actualizarKPIyTablaGrafico(datos) {
        let sumaTotal = datos.reduce((sum, d) => sum + d.totalProductosNum, 0);
        document.getElementById("sumaTotalProductos").innerText = sumaTotal.toLocaleString();
        const totalClientes = datos.length;
        document.getElementById("totalClientes").innerText = totalClientes.toLocaleString();
        let promedio = totalClientes > 0 ? (sumaTotal / totalClientes).toFixed(2) : 0;
        document.getElementById("promedioClientes").innerText = promedio;

        const tbody = document.getElementById("clientTableBody");
        if(datos.length === 0){
            tbody.innerHTML = '<tr><td colspan="8" style="text-align: center;">📭 No hay datos con los filtros seleccionados</td></tr>';
        } else {
            tbody.innerHTML = datos.map(row => `
                <tr>
                    <td><strong>${escapeHtml(row["NOMBRE DE CLIENTES"] || '')}</strong></td>
                    <td>${escapeHtml(row.DUI || '')}</td>
                    <td>${escapeHtml(row.PAQUETE || '')}</td>
                    <td>${escapeHtml(row.VALOR || '')}</td>
                    <td>${escapeHtml(row.CONTACTO || '')}</td>
                    <td>${escapeHtml(row.ID || '')}</td>
                    <td>${escapeHtml(row.SOL || '')}</td>
                    <td>${escapeHtml(row.ND || '')}</td>
                </tr>
            `).join('');
        }

        const mapaDias = new Map();
        datos.forEach(row => {
            if(row.fechaObj){
                const key = formatDateYMD(row.fechaObj);
                const prev = mapaDias.get(key) || 0;
                mapaDias.set(key, prev + row.totalProductosNum);
            }
        });
        const fechasOrdenadas = Array.from(mapaDias.keys()).sort();
        const valores = fechasOrdenadas.map(f => mapaDias.get(f));
        
        const ctx = document.getElementById('timeChart').getContext('2d');
        if(chartInstance) chartInstance.destroy();
        chartInstance = new Chart(ctx, {
            type: 'line',
            data: {
                labels: fechasOrdenadas,
                datasets: [{
                    label: 'Productos Vendidos',
                    data: valores,
                    borderColor: '#e00000',
                    backgroundColor: 'rgba(224,0,0,0.05)',
                    borderWidth: 3,
                    tension: 0.3,
                    fill: true,
                    pointBackgroundColor: '#e00000',
                    pointBorderColor: '#ffffff',
                    pointBorderWidth: 2,
                    pointRadius: 5,
                    pointHoverRadius: 8,
                    pointStyle: 'circle'
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: true,
                plugins: {
                    tooltip: { 
                        callbacks: { label: (ctx) => `📦 ${ctx.raw} productos` },
                        backgroundColor: '#e00000',
                        titleColor: '#ffffff',
                        bodyColor: '#f0f0f0'
                    },
                    legend: { 
                        position: 'top',
                        labels: { font: { weight: 'bold', size: 12 }, color: '#e00000' }
                    }
                },
                scales: { 
                    y: { 
                        beginAtZero: true, 
                        title: { display: true, text: 'Cantidad de Productos', color: '#e00000', font: { weight: 'bold' } },
                        grid: { color: '#e9ecef' }
                    },
                    x: { 
                        title: { display: true, text: 'Fecha', color: '#e00000', font: { weight: 'bold' } },
                        ticks: { rotation: 45, maxRotation: 45 }
                    }
                }
            }
        });
    }

    function aplicarFiltrosYActualizar() {
        const datosFiltrados = filtrarDatos();
        actualizarKPIyTablaGrafico(datosFiltrados);
    }

    function escapeHtml(str) { 
        if(!str) return ''; 
        return String(str).replace(/[&<>]/g, function(m){
            if(m==='&') return '&amp;';
            if(m==='<') return '&lt;';
            if(m==='>') return '&gt;';
            return m;
        });
    }

    // Event Listeners
    document.getElementById("aplicarFiltros").addEventListener("click", aplicarFiltrosYActualizar);
    document.getElementById("manualRefreshBtn").addEventListener("click", () => {
        cargarDatosCSV();
    });
    
    // Carga inicial
    cargarDatosCSV();
    
    // Opcional: auto-refresco cada 5 minutos (300000 ms)
    setInterval(() => {
        cargarDatosCSV();
    }, 300000);
</script>
</body>
</html>
