/**
 * DataX - Main Application Logic
 * A modern data visualization platform.
 */

class DataXApp {
    constructor() {
        this.state = {
            dataset: null,
            columns: [],
            columnTypes: {}, // numeric, categorical, date
            widgets: [],
            theme: 'dark',
            filters: {}
        };

        this.init();
        this.addSampleData(); // Add some initial data for demo
    }

    init() {
        this.cacheDOM();
        this.bindEvents();
        this.setupInteract();
        this.loadSavedDashboard();
        console.log('🚀 DataX initialized');
    }

    cacheDOM() {
        this.dom = {
            fileInput: document.getElementById('file-upload'),
            uploadBtn: document.getElementById('btn-upload-trigger'),
            dataStatus: document.getElementById('data-status'),
            dataPreview: document.getElementById('data-preview-container'),
            selectX: document.getElementById('select-x-axis'),
            selectY: document.getElementById('select-y-axis'),
            chartType: document.getElementById('chart-type'),
            aggType: document.getElementById('select-agg'),
            btnAddWidget: document.getElementById('btn-add-widget'),
            canvas: document.getElementById('dashboard-canvas'),
            canvasPlaceholder: document.getElementById('canvas-placeholder'),
            aiInsights: document.getElementById('ai-insights-list'),
            widgetCount: document.getElementById('widget-count'),
            saveBtn: document.getElementById('btn-save'),
            exportBtn: document.getElementById('btn-export'),
            modalPreview: document.getElementById('modal-preview'),
            previewWrapper: document.getElementById('preview-table-wrapper')
        };
    }

    bindEvents() {
        this.dom.uploadBtn.addEventListener('click', () => this.dom.fileInput.click());
        this.dom.fileInput.addEventListener('change', (e) => this.handleFileUpload(e));
        this.dom.btnAddWidget.addEventListener('click', () => this.createWidget());
        this.dom.saveBtn.addEventListener('click', () => this.saveDashboard());
        this.dom.exportBtn.addEventListener('click', () => this.exportDashboard());
        document.getElementById('theme-toggle').addEventListener('click', () => this.toggleTheme());
        
        document.querySelector('.close-modal').addEventListener('click', () => {
            this.dom.modalPreview.style.display = 'none';
        });

        // Update builder preview when inputs change
        ['chart-type', 'select-x-axis', 'select-y-axis', 'select-agg'].forEach(id => {
            document.getElementById(id).addEventListener('change', () => this.updateBuilderPreview());
        });
    }

    /**
     * --- Data Processing ---
     */

    async handleFileUpload(e) {
        const file = e.target.files[0];
        if (!file) return;

        const extension = file.name.split('.').pop().toLowerCase();
        
        try {
            if (extension === 'csv') {
                this.parseCSV(file);
            } else if (extension === 'xlsx') {
                this.parseExcel(file);
            } else if (extension === 'json') {
                this.parseJSON(file);
            }
        } catch (err) {
            console.error('Upload failed:', err);
            alert('Failed to parse file. Please check the format.');
        }
    }

    parseCSV(file) {
        Papa.parse(file, {
            header: true,
            dynamicTyping: true,
            complete: (results) => this.processData(results.data)
        });
    }

    parseExcel(file) {
        const reader = new FileReader();
        reader.onload = (e) => {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const sheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[sheetName];
            const jsonData = XLSX.utils.sheet_to_json(worksheet);
            this.processData(jsonData);
        };
        reader.readAsArrayBuffer(file);
    }

    parseJSON(file) {
        const reader = new FileReader();
        reader.onload = (e) => {
            const jsonData = JSON.parse(e.target.result);
            this.processData(Array.isArray(jsonData) ? jsonData : [jsonData]);
        };
        reader.readAsText(file);
    }

    processData(data) {
        if (!data || data.length === 0) return;
        
        this.state.dataset = data;
        this.state.columns = Object.keys(data[0]);
        this.detectColumnTypes();
        this.updateUI();
        this.generateAIInsights();
        
        // Show status
        this.dom.dataStatus.textContent = 'Ready';
        this.dom.dataStatus.className = 'status-badge ready';
    }

    detectColumnTypes() {
        const sample = this.state.dataset[0];
        this.state.columnTypes = {};
        
        this.state.columns.forEach(col => {
            const val = sample[col];
            if (typeof val === 'number') {
                this.state.columnTypes[col] = 'numeric';
            } else if (this.isDate(val)) {
                this.state.columnTypes[col] = 'date';
            } else {
                this.state.columnTypes[col] = 'categorical';
            }
        });
    }

    isDate(val) {
        if (typeof val !== 'string') return false;
        const d = new Date(val);
        return d instanceof Date && !isNaN(d) && val.includes('-');
    }

    /**
     * --- UI Updates ---
     */

    updateUI() {
        // Populate selectors
        const populateSelect = (select, cols, filterType = null) => {
            select.innerHTML = '<option value="">Select Column...</option>';
            cols.forEach(col => {
                if (!filterType || this.state.columnTypes[col] === filterType) {
                    const opt = document.createElement('option');
                    opt.value = col;
                    opt.textContent = col;
                    select.appendChild(opt);
                }
            });
        };

        populateSelect(this.dom.selectX, this.state.columns);
        populateSelect(this.dom.selectY, this.state.columns, 'numeric');

        // Update Data Preview sidebar
        this.dom.dataPreview.innerHTML = `
            <div class="data-info">
                <p><strong>Rows:</strong> ${this.state.dataset.length}</p>
                <p><strong>Columns:</strong> ${this.state.columns.length}</p>
            </div>
            <button id="view-full-data" class="btn-secondary w-100 mt-2">View Data Table</button>
        `;

        document.getElementById('view-full-data').addEventListener('click', () => this.showDataTable());
    }

    showDataTable() {
        const table = document.createElement('table');
        const thead = `<thead><tr>${this.state.columns.map(c => `<th>${c}</th>`).join('')}</tr></thead>`;
        const tbody = `<tbody>${this.state.dataset.slice(0, 50).map(row => 
            `<tr>${this.state.columns.map(c => `<td>${row[c]}</td>`).join('')}</tr>`
        ).join('')}</tbody>`;
        
        table.innerHTML = thead + tbody;
        this.dom.previewWrapper.innerHTML = '';
        this.dom.previewWrapper.appendChild(table);
        this.dom.modalPreview.style.display = 'block';
    }

    /**
     * --- Widget & Chart Logic ---
     */

    createWidget() {
        const xCol = this.dom.selectX.value;
        const yCol = this.dom.selectY.value;
        const type = this.dom.chartType.value;
        const agg = this.dom.aggType.value;

        if (!xCol || !yCol) {
            alert('Please select X and Y axes.');
            return;
        }

        this.dom.canvasPlaceholder.style.display = 'none';

        const widgetId = 'widget-' + Date.now();
        const widgetEl = document.createElement('div');
        widgetEl.className = 'widget';
        widgetEl.id = widgetId;
        widgetEl.style.width = '450px';
        widgetEl.style.height = '350px';
        widgetEl.style.left = '20px';
        widgetEl.style.top = '20px';

        widgetEl.innerHTML = `
            <div class="widget-header">
                <span class="widget-title">${yCol} by ${xCol}</span>
                <div class="widget-actions">
                    <button class="widget-btn export" title="Export PNG" onclick="app.exportWidgetPNG('${widgetId}')"><i data-lucide="image"></i></button>
                    <button class="widget-btn delete" title="Remove" onclick="app.deleteWidget('${widgetId}')"><i data-lucide="trash-2"></i></button>
                </div>
            </div>
            <div class="widget-content">
                <canvas id="canvas-${widgetId}"></canvas>
            </div>
        `;

        this.dom.canvas.appendChild(widgetEl);
        lucide.createIcons();

        const data = this.aggregateData(xCol, yCol, agg);
        this.renderChart(`canvas-${widgetId}`, type, data, xCol, yCol);

        this.state.widgets.push({
            id: widgetId,
            type,
            xCol,
            yCol,
            agg,
            pos: { x: 20, y: 20 },
            size: { w: 450, h: 350 }
        });

        this.updateWidgetCount();
    }

    aggregateData(xCol, yCol, agg) {
        const groups = {};
        this.state.dataset.forEach(row => {
            const key = row[xCol];
            if (!groups[key]) groups[key] = [];
            groups[key].push(row[yCol]);
        });

        const labels = Object.keys(groups);
        const values = labels.map(key => {
            const vals = groups[key];
            if (agg === 'sum') return vals.reduce((a, b) => a + b, 0);
            if (agg === 'avg') return vals.reduce((a, b) => a + b, 0) / vals.length;
            if (agg === 'count') return vals.length;
            if (agg === 'max') return Math.max(...vals);
            return 0;
        });

        return { labels, values };
    }

    renderChart(canvasId, type, data, xLabel, yLabel) {
        const ctx = document.getElementById(canvasId).getContext('2d');
        
        // Modern palette
        const colors = [
            '#38bdf8', '#818cf8', '#f472b6', '#34d399', '#fbbf24', 
            '#f87171', '#a78bfa', '#2dd4bf', '#fb923c'
        ];

        new Chart(ctx, {
            type: type,
            data: {
                labels: data.labels,
                datasets: [{
                    label: yLabel,
                    data: data.values,
                    backgroundColor: type === 'pie' || type === 'doughnut' ? colors : colors[0] + '88',
                    borderColor: colors[0],
                    borderWidth: 2,
                    borderRadius: 6,
                    tension: 0.4, // For area/line
                    fill: type === 'area' || type.includes('area')
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                plugins: {
                    legend: {
                        display: type === 'pie' || type === 'doughnut',
                        labels: { color: '#94a3b8', font: { family: 'Inter' } }
                    },
                    tooltip: {
                        backgroundColor: '#1e293b',
                        titleColor: '#f8fafc',
                        bodyColor: '#94a3b8',
                        padding: 12,
                        cornerRadius: 8,
                        displayColors: false
                    }
                },
                scales: type === 'pie' || type === 'doughnut' ? {} : {
                    x: { 
                        grid: { color: 'rgba(255,255,255,0.05)' },
                        ticks: { color: '#94a3b8' }
                    },
                    y: { 
                        grid: { color: 'rgba(255,255,255,0.05)' },
                        ticks: { color: '#94a3b8' }
                    }
                }
            }
        });
    }

    deleteWidget(id) {
        const el = document.getElementById(id);
        if (el) el.remove();
        this.state.widgets = this.state.widgets.filter(w => w.id !== id);
        this.updateWidgetCount();
        if (this.state.widgets.length === 0) {
            this.dom.canvasPlaceholder.style.display = 'block';
        }
    }

    updateWidgetCount() {
        this.dom.widgetCount.textContent = `${this.state.widgets.length} Widgets`;
    }

    /**
     * --- Drag & Resize ---
     */

    setupInteract() {
        interact('.widget')
            .draggable({
                inertia: true,
                modifiers: [
                    interact.modifiers.restrictRect({
                        restriction: 'parent',
                        endOnly: true
                    })
                ],
                autoScroll: true,
                listeners: {
                    move: (event) => {
                        const target = event.target;
                        const x = (parseFloat(target.getAttribute('data-x')) || 0) + event.dx;
                        const y = (parseFloat(target.getAttribute('data-y')) || 0) + event.dy;

                        target.style.transform = `translate(${x}px, ${y}px)`;
                        target.setAttribute('data-x', x);
                        target.setAttribute('data-y', y);
                        
                        // Update state
                        const widget = this.state.widgets.find(w => w.id === target.id);
                        if (widget) {
                            widget.pos.x = x;
                            widget.pos.y = y;
                        }
                    }
                }
            })
            .resizable({
                edges: { left: false, right: true, bottom: true, top: false },
                listeners: {
                    move: (event) => {
                        const target = event.target;
                        let x = (parseFloat(target.getAttribute('data-x')) || 0);
                        let y = (parseFloat(target.getAttribute('data-y')) || 0);

                        target.style.width = event.rect.width + 'px';
                        target.style.height = event.rect.height + 'px';

                        x += event.deltaRect.left;
                        y += event.deltaRect.top;

                        target.style.transform = `translate(${x}px, ${y}px)`;
                        target.setAttribute('data-x', x);
                        target.setAttribute('data-y', y);

                        const widget = this.state.widgets.find(w => w.id === target.id);
                        if (widget) {
                            widget.size.w = event.rect.width;
                            widget.size.h = event.rect.height;
                        }
                    }
                },
                modifiers: [
                    interact.modifiers.restrictSize({
                        min: { width: 200, height: 150 }
                    })
                ]
            });
    }

    /**
     * --- AI & Insights ---
     */

    generateAIInsights() {
        if (!this.state.dataset) return;
        
        const insights = [];
        const numericCols = this.state.columns.filter(c => this.state.columnTypes[c] === 'numeric');
        const categoricalCols = this.state.columns.filter(c => this.state.columnTypes[c] === 'categorical');

        // Suggestion 1: Correlation or Distribution
        if (numericCols.length >= 1) {
            const col = numericCols[0];
            const sum = this.state.dataset.reduce((a, b) => a + (b[col] || 0), 0);
            insights.push({
                icon: 'trending-up',
                title: `Key Metric: ${col}`,
                text: `Total sum detected as ${sum.toLocaleString()}. Consider a Bar chart for distribution.`
            });
        }

        // Suggestion 2: Best Chart type
        if (categoricalCols.length > 0 && numericCols.length > 0) {
            insights.push({
                icon: 'zap',
                title: 'Smart Suggestion',
                text: `Visualize ${numericCols[0]} by ${categoricalCols[0]} using a Pie chart for share analysis.`
            });
        }

        // Suggestion 3: Row count
        insights.push({
            icon: 'database',
            title: 'Data Density',
            text: `Analyzing ${this.state.dataset.length} records across ${this.state.columns.length} features.`
        });

        this.dom.aiInsights.innerHTML = insights.map(i => `
            <div class="insight-card">
                <div class="insight-icon"><i data-lucide="${i.icon}"></i></div>
                <div class="insight-text">
                    <h4>${i.title}</h4>
                    <p>${i.text}</p>
                </div>
            </div>
        `).join('');
        
        lucide.createIcons();
    }

    /**
     * --- Persistence ---
     */

    /**
     * --- Extra Features ---
     */

    addSampleData() {
        const sampleData = [
            { Region: 'North', Sales: 4500, Growth: 12, Category: 'Electronics' },
            { Region: 'South', Sales: 3200, Growth: -5, Category: 'Furniture' },
            { Region: 'East', Sales: 5100, Growth: 23, Category: 'Electronics' },
            { Region: 'West', Sales: 2900, Growth: 8, Category: 'Clothing' },
            { Region: 'Central', Sales: 3800, Growth: 15, Category: 'Furniture' }
        ];
        setTimeout(() => this.processData(sampleData), 500);
    }

    toggleTheme() {
        this.state.theme = this.state.theme === 'dark' ? 'light' : 'dark';
        document.body.className = this.state.theme + '-theme';
        const icon = document.querySelector('#theme-toggle i');
        icon.setAttribute('data-lucide', this.state.theme === 'dark' ? 'sun' : 'moon');
        lucide.createIcons();
    }

    exportWidgetPNG(id) {
        const canvas = document.getElementById(`canvas-${id}`);
        const link = document.createElement('a');
        link.download = `datax_chart_${id}.png`;
        link.href = canvas.toDataURL('image/png');
        link.click();
    }

    exportDashboard() {
        // Simple export: Download JSON configuration
        const dataStr = "data:text/json;charset=utf-8," + encodeURIComponent(JSON.stringify(this.state.widgets));
        const downloadAnchorNode = document.createElement('a');
        downloadAnchorNode.setAttribute("href",     dataStr);
        downloadAnchorNode.setAttribute("download", "datax_dashboard.json");
        document.body.appendChild(downloadAnchorNode);
        downloadAnchorNode.click();
        downloadAnchorNode.remove();
    }

    saveDashboard() {
        const dashboardData = {
            widgets: this.state.widgets,
            timestamp: new Date().toISOString()
        };
        localStorage.setItem('datax_dashboard', JSON.stringify(dashboardData));
        
        // Visual feedback
        const btn = this.dom.saveBtn;
        const originalText = btn.innerHTML;
        btn.innerHTML = '<i data-lucide="check"></i> Saved';
        lucide.createIcons();
        setTimeout(() => {
            btn.innerHTML = originalText;
            lucide.createIcons();
        }, 2000);
    }

    loadSavedDashboard() {
        const saved = localStorage.getItem('datax_dashboard');
        if (saved && confirm('Found a saved dashboard. Would you like to load it?')) {
            const data = JSON.parse(saved);
            // In a real app, we'd wait for the dataset to match, 
            // but for this demo we'll just log it.
            console.log('Restoring dashboard:', data);
        }
    }
}

// Global instance
const app = new DataXApp();
