// OrgCraft - 组织架构分析平台

const app = {
    data: {
        orgNodes: [],
        employees: [],
        filteredEmployees: [],
        orgConfig: null,
        empConfig: null,
        issues: [],
        expandedNodes: new Set(),
        selectedNodeId: null,
        filterTreeExpanded: new Set(),
        filters: {
            orgNodes: new Set(),
            empTypes: new Set(),
            jobLevels: new Set(),
            jobFamilies: new Set(),
            locations: new Set(),
            search: ''
        },
        charts: {},
        currentDrillData: [],
        currentDrillTitle: '',
        isFullscreen: false,
        orgViewMode: 'tree' // 'tree' 或 'card'
    },

    init() {
        this.bindEvents();
        this.setupDragDrop();
    },

    bindEvents() {
        document.getElementById('org-file-input')?.addEventListener('change', (e) => this.handleOrgFile(e.target.files[0]));
        document.getElementById('emp-file-input')?.addEventListener('change', (e) => this.handleEmpFile(e.target.files[0]));
        document.getElementById('filter-search')?.addEventListener('input', (e) => {
            this.data.filters.search = e.target.value.toLowerCase();
            this.applyFilters();
        });
    },

    setupDragDrop() {
        ['org-upload-area', 'emp-upload-area'].forEach(id => {
            const area = document.getElementById(id);
            if (!area) return;
            area.addEventListener('dragover', (e) => { e.preventDefault(); area.classList.add('dragover'); });
            area.addEventListener('dragleave', () => area.classList.remove('dragover'));
            area.addEventListener('drop', (e) => {
                e.preventDefault();
                area.classList.remove('dragover');
                const file = e.dataTransfer.files[0];
                id === 'org-upload-area' ? this.handleOrgFile(file) : this.handleEmpFile(file);
            });
        });
    },

    parseExcelDate(value) {
        if (!value) return null;
        if (value instanceof Date) {
            // 如果已经是Date对象，返回本地日期对象（重新构建避免时区问题）
            return new Date(value.getFullYear(), value.getMonth(), value.getDate());
        }
        
        if (typeof value === 'string') {
            // 匹配 YYYY-MM-DD 格式
            const match1 = value.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
            if (match1) {
                const year = parseInt(match1[1]);
                const month = parseInt(match1[2]) - 1;
                const day = parseInt(match1[3]);
                const d = new Date(year, month, day);
                if (!isNaN(d.getTime())) return d;
            }
            
            // 匹配 M/D/YYYY 格式（美国格式，月/日/年）
            const matchUS = value.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
            if (matchUS) {
                const month = parseInt(matchUS[1]) - 1;
                const day = parseInt(matchUS[2]);
                const year = parseInt(matchUS[3]);
                // 验证月日是否合法
                if (month >= 0 && month <= 11 && day >= 1 && day <= 31) {
                    const d = new Date(year, month, day);
                    if (!isNaN(d.getTime())) return d;
                }
            }
            
            // 匹配中文格式：2024年3月29日
            const cnMatch = value.match(/(\d{4})年(\d{1,2})月(\d{1,2})日/);
            if (cnMatch) {
                const year = parseInt(cnMatch[1]);
                const month = parseInt(cnMatch[2]) - 1;
                const day = parseInt(cnMatch[3]);
                const d = new Date(year, month, day);
                if (!isNaN(d.getTime())) return d;
            }
            
            // 匹配纯数字的月日年格式 (MMDDYYYY 或 MDDYYYY)
            // 比如 "03292024"=2024/03/29, "3282024"=2024/03/28, "12252024"=2024/12/25
            // 8位数字: MMDDYYYY (月份2位)
            const mdyMatch8 = value.match(/^(\d{2})(\d{2})(\d{4})$/);
            if (mdyMatch8) {
                const month = parseInt(mdyMatch8[1]) - 1;
                const day = parseInt(mdyMatch8[2]);
                const year = parseInt(mdyMatch8[3]);
                // 验证月份和日期是否合法
                if (month >= 0 && month <= 11 && day >= 1 && day <= 31) {
                    const d = new Date(year, month, day);
                    if (!isNaN(d.getTime())) return d;
                }
            }
            // 7位数字: MDDYYYY (月份1位)
            const mdyMatch7 = value.match(/^(\d)(\d{2})(\d{4})$/);
            if (mdyMatch7) {
                const month = parseInt(mdyMatch7[1]) - 1;
                const day = parseInt(mdyMatch7[2]);
                const year = parseInt(mdyMatch7[3]);
                if (month >= 0 && month <= 11 && day >= 1 && day <= 31) {
                    const d = new Date(year, month, day);
                    if (!isNaN(d.getTime())) return d;
                }
            }
        }
        
        if (typeof value === 'number') {
            // Excel序列号：从1899年12月30日开始计数
            // 注意：Excel认为1900年是闰年（实际不是），需要调整
            const excelEpoch = new Date(1899, 11, 30);
            const days = Math.floor(value);
            const d = new Date(excelEpoch.getFullYear(), excelEpoch.getMonth(), excelEpoch.getDate() + days);
            return d;
        }
        
        return null;
    },

    // 格式化日期为字符串（避免时区问题）
    formatDate(date) {
        if (!date) return '-';
        const y = date.getFullYear();
        const m = String(date.getMonth() + 1).padStart(2, '0');
        const d = String(date.getDate()).padStart(2, '0');
        return `${y}-${m}-${d}`;
    },

    async parseExcel(file) {
        return new Promise((resolve, reject) => {
            const reader = new FileReader();
            reader.onload = (e) => {
                try {
                    const data = new Uint8Array(e.target.result);
                    const workbook = XLSX.read(data, { type: 'array', cellDates: true });
                    const sheet = workbook.Sheets[workbook.SheetNames[0]];
                    const jsonData = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: false });
                    
                    if (jsonData.length < 2) {
                        reject(new Error('文件至少需要包含表头和一行数据'));
                        return;
                    }

                    const headers = jsonData[0].map(h => String(h).trim());
                    const rows = jsonData.slice(1).map(row => {
                        const obj = {};
                        headers.forEach((h, i) => {
                            const val = row[i];
                            obj[h] = val !== undefined ? val : '';
                        });
                        return obj;
                    }).filter(r => Object.values(r).some(v => v !== '' && v !== null));

                    resolve({ headers, rows });
                } catch (err) { reject(err); }
            };
            reader.onerror = () => reject(new Error('读取文件失败'));
            reader.readAsArrayBuffer(file);
        });
    },

    detectOrgConfig(headers) {
        const divisions = [];
        const patterns = [['板块'], ['事业部'], ['二级部门'], ['三级部门'], ['四级部门']];
        
        for (const p of patterns) {
            const m = headers.find(h => p.some(x => h === x || h.includes(x)));
            if (m) divisions.push(m);
        }

        return {
            divisions,
            managerIdField: headers.find(h => h.includes('Manager工号') || h.includes('负责人工号')) || '',
            managerNameField: headers.find(h => h.includes('Manager姓名') || h.includes('负责人姓名')) || ''
        };
    },

    detectEmpConfig(headers) {
        const fields = {
            idField: headers.find(h => h.includes('工号') || h === 'ID') || '',
            nameField: headers.find(h => h.includes('姓名')) || '',
            titleField: headers.find(h => h.includes('岗位') || h.includes('职位')) || '',
            jobLevelField: headers.find(h => h.includes('职级') || h.includes('级别')) || '',
            jobFamilyL1Field: headers.find(h => h.includes('一级职类')) || '',
            jobFamilyL2Field: headers.find(h => h.includes('二级职类')) || '',
            jobFamilyField: headers.find(h => h.includes('职类') && !h.includes('一级') && !h.includes('二级')) || '',
            locationField: headers.find(h => h.includes('工作地') || h.includes('城市')) || '',
            managerField: headers.find(h => h.includes('汇报人') || h.includes('上级') || h.toLowerCase().includes('manager') || h.toLowerCase().includes('report to')) || null,
            empTypeField: headers.find(h => h.includes('员工类型') || h.includes('用工形式')) || '',
            entryDateField: headers.find(h => h.includes('入本公司') || h.includes('入职日期')) || '',
            joinSystemDateField: headers.find(h => h.includes('入体系') || h.includes('入组织')) || '',
            tenureField: headers.find(h => h === '司龄' || h.includes('司龄')) || '',
            ageField: headers.find(h => h === '年龄' || h.includes('周岁')) || '',
            birthDateField: headers.find(h => h.includes('出生日期') || h.includes('生日')) || '',
            genderField: headers.find(h => h.includes('性别')) || ''
        };
        
        const divisions = [];
        const pats = [['板块'], ['事业部'], ['二级部门'], ['三级部门'], ['四级部门']];
        for (const p of pats) {
            const m = headers.find(h => p.some(x => h === x || h.includes(x)));
            if (m) divisions.push(m);
        }

        return { ...fields, divisions };
    },

    async handleOrgFile(file) {
        if (!file) return;
        try {
            const { headers, rows } = await this.parseExcel(file);
            const config = this.detectOrgConfig(headers);
            if (config.divisions.length === 0) { alert('未识别到部门层级'); return; }
            
            this.data.orgConfig = config;
            this.data.orgNodes = this.parseOrgNodes(rows, config);
            
            // 默认展开所有节点
            this.data.orgNodes.forEach(n => this.data.expandedNodes.add(n.id));
            
            document.getElementById('org-node-count').textContent = this.data.orgNodes.length;
            this.goToStep(2);
        } catch (e) { alert('解析失败: ' + e.message); }
    },

    parseOrgNodes(rows, config) {
        const nodes = [], map = new Map();
        
        for (const row of rows) {
            const parts = [];
            
            for (let i = 0; i < config.divisions.length; i++) {
                const fieldName = config.divisions[i];
                const v = row[fieldName];
                const vStr = v !== undefined && v !== null ? String(v).trim() : '';
                
                if (vStr) {
                    parts.push(vStr);
                    
                    const currentPath = parts.join('/');
                    if (!map.has(currentPath)) {
                        const parentParts = parts.slice(0, -1);
                        const parentPath = parentParts.length > 0 ? parentParts.join('/') : null;
                        
                        const level = i;
                        
                        const node = {
                            id: currentPath, 
                            name: vStr, 
                            level: level, 
                            levelName: this.getLevelName(level),
                            parentId: parentPath, 
                            path: currentPath,
                            managerId: (i === config.divisions.length - 1 || !row[config.divisions[i+1]] || !String(row[config.divisions[i+1]]).trim()) 
                                ? (row[config.managerIdField] ? String(row[config.managerIdField]).trim() : null)
                                : null,
                            managerName: (i === config.divisions.length - 1 || !row[config.divisions[i+1]] || !String(row[config.divisions[i+1]]).trim())
                                ? (row[config.managerNameField] ? String(row[config.managerNameField]).trim() : null)
                                : null,
                            managerMatched: false, 
                            managerEmployee: null,
                            directCount: 0,
                            totalCount: 0,
                            children: []
                        };
                        nodes.push(node);
                        map.set(currentPath, node);
                    }
                }
            }
        }
        
        for (const n of nodes) {
            if (n.parentId && map.has(n.parentId)) {
                const parent = map.get(n.parentId);
                parent.children.push(n);
            }
        }
        
        return nodes;
    },

    async handleEmpFile(file) {
        if (!file) return;
        try {
            const { headers, rows } = await this.parseExcel(file);
            const config = this.detectEmpConfig(headers);
            this.data.empConfig = config;
            this.data.employees = this.parseEmployees(rows, config);
            
            this.matchEmployeesToOrgNodes();
            this.matchManagersToEmployees();
            this.calculateOrgStats();
            this.checkDataQuality();
            
            this.goToStep(3);
        } catch (e) { alert('解析失败: ' + e.message); }
    },

    parseEmployees(rows, config) {
        return rows.map(row => {
            const parts = config.divisions.map(f => {
                const v = row[f];
                return v !== undefined && v !== null ? String(v).trim() : '';
            }).filter(Boolean);
            const fullPath = parts.join('/');
            
            let entryDate = null;
            if (row[config.entryDateField]) {
                entryDate = this.parseExcelDate(row[config.entryDateField]);

            }
            
            let birthDate = null;
            if (row[config.birthDateField]) {
                birthDate = this.parseExcelDate(row[config.birthDateField]);
            }
            
            let joinSystemDate = null;
            let joinSystemDateRaw = null; // 保存原始值用于显示
            if (row[config.joinSystemDateField]) {
                joinSystemDateRaw = row[config.joinSystemDateField];
                joinSystemDate = this.parseExcelDate(joinSystemDateRaw);
            }
            
            let tenureYears = null;
            if (config.tenureField && row[config.tenureField] !== undefined && row[config.tenureField] !== null) {
                const t = parseFloat(row[config.tenureField]);
                if (!isNaN(t)) tenureYears = t;
            }
            
            let age = null;
            if (config.ageField && row[config.ageField] !== undefined && row[config.ageField] !== null) {
                const a = parseInt(row[config.ageField]);
                if (!isNaN(a)) age = a;
            }
            
            const jobFamilyL1 = row[config.jobFamilyL1Field] ? String(row[config.jobFamilyL1Field]).trim() : '';
            const jobFamilyL2 = row[config.jobFamilyL2Field] ? String(row[config.jobFamilyL2Field]).trim() : '';
            const jobFamily = row[config.jobFamilyField] ? String(row[config.jobFamilyField]).trim() : jobFamilyL1 || '';
            
            const jobLevelRaw = row[config.jobLevelField] ? String(row[config.jobLevelField]).trim() : '';
            
            return {
                id: row[config.idField] ? String(row[config.idField]).trim() : '',
                name: row[config.nameField] ? String(row[config.nameField]).trim() : '',
                fullOrgPath: fullPath,
                orgNodeId: fullPath,
                title: row[config.titleField] ? String(row[config.titleField]).trim() : '',
                jobLevel: jobLevelRaw,
                jobLevelDisplay: jobLevelRaw,
                jobFamily,
                jobFamilyL1,
                jobFamilyL2,
                location: row[config.locationField] ? String(row[config.locationField]).trim() : '',
                // 存储汇报人信息（可能是ID或姓名）
                managerId: config.managerField && row[config.managerField] ? String(row[config.managerField]).trim() : null,
                managerName: config.managerField && row[config.managerField] ? String(row[config.managerField]).trim() : null,
                empType: row[config.empTypeField] ? String(row[config.empTypeField]).trim() : '正式',
                entryDate,
                joinSystemDate,
                joinSystemDateRaw,  // 原始值用于显示
                birthDate,
                tenureYears,
                age,
                gender: row[config.genderField] ? String(row[config.genderField]).trim() : '',
                matched: false
            };
        }).filter(e => e.id && e.name);
    },

    getJobLevelMapping(level) {
        const map = { 'T6': ['M1'], 'T7': ['M2'], 'T8': ['M3'], 'T9': ['M4'], 'T10': ['M5'], 'T11': ['M6'] };
        return map[level] || [];
    },

    matchEmployeesToOrgNodes() {
        const map = new Map(this.data.orgNodes.map(n => [n.id, n]));
        
        for (const emp of this.data.employees) {
            let id = emp.fullOrgPath;
            if (!map.has(id)) {
                let p = id;
                while (p && !map.has(p)) {
                    const i = p.lastIndexOf('/');
                    p = i > 0 ? p.substring(0, i) : '';
                }
                id = p;
            }
            emp.orgNodeId = id || null;
            emp.matched = !!id;
        }
    },

    matchManagersToEmployees() {
        for (const n of this.data.orgNodes) {
            if (n.managerId) {
                const e = this.data.employees.find(x => x.id === n.managerId);
                if (e) { n.managerMatched = true; n.managerEmployee = e; }
                else { n.managerMatched = false; }
            } else if (n.managerName) {
                const e = this.data.employees.find(x => x.name === n.managerName);
                if (e) { n.managerId = e.id; n.managerMatched = true; n.managerEmployee = e; }
                else { n.managerMatched = false; }
            }
        }
    },

    calculateOrgStats() {
        const directCounts = new Map();
        for (const e of this.data.employees) {
            if (e.orgNodeId) {
                directCounts.set(e.orgNodeId, (directCounts.get(e.orgNodeId) || 0) + 1);
            }
        }
        
        const calcTotal = (n) => {
            const direct = directCounts.get(n.id) || 0;
            n.directCount = direct;
            
            let childrenTotal = 0;
            for (const c of n.children) {
                childrenTotal += calcTotal(c);
            }
            
            n.totalCount = direct + childrenTotal;
            return n.totalCount;
        };
        
        const roots = this.data.orgNodes.filter(n => !n.parentId);
        for (const r of roots) calcTotal(r);
    },

    checkDataQuality() {
        const issues = [];
        
        const unmatched = this.data.employees.filter(e => !e.matched);
        if (unmatched.length > 0) issues.push({ type: 'error', title: '未匹配组织的员工', desc: `${unmatched.length}人未找到对应部门` });
        
        const external = this.data.orgNodes.filter(n => n.managerId && !n.managerMatched);
        if (external.length > 0) issues.push({ type: 'warning', title: '外部负责人', desc: `${external.length}个节点负责人不在花名册` });
        
        const noMgr = this.data.orgNodes.filter(n => !n.managerId && !n.managerName);
        if (noMgr.length > 0) issues.push({ type: 'warning', title: '无负责人节点', desc: `${noMgr.length}个节点无负责人` });
        
        this.data.issues = issues;
        this.renderQualityReport();
    },

    renderQualityReport() {
        const c = document.getElementById('data-quality-report');
        if (!c) return;
        
        if (this.data.issues.length === 0) {
            c.innerHTML = `<div class="p-4 bg-green-50 rounded-lg border border-green-200"><div class="flex items-center text-green-800"><i class="fas fa-check-circle mr-2"></i><span class="font-medium">数据质量良好</span></div></div>`;
        } else {
            c.innerHTML = this.data.issues.map(i => `
                <div class="p-4 ${i.type === 'error' ? 'bg-red-50 border-red-200 text-red-800' : 'bg-yellow-50 border-yellow-200 text-yellow-800'} rounded-lg border">
                    <div class="flex items-center"><i class="fas fa-${i.type === 'error' ? 'times' : 'exclamation'}-circle mr-2"></i><span class="font-medium">${i.title}</span></div>
                    <div class="text-sm mt-1 ml-6">${i.desc}</div>
                </div>
            `).join('');
        }
        document.getElementById('final-org-count').textContent = this.data.orgNodes.length;
        document.getElementById('final-emp-count').textContent = this.data.employees.length;
    },

    getLevelName(l) { 
        const names = ['板块', '事业部', '二级部门', '三级部门', '四级部门'];
        return names[l] || `第${l}级`; 
    },

    goToStep(s) {
        document.querySelectorAll('.step-content').forEach(e => e.style.display = 'none');
        const stepEl = document.getElementById(`step-${s}`);
        if (stepEl) stepEl.style.display = 'block';
        
        for (let i = 1; i <= 4; i++) {
            const ind = document.getElementById(`step-indicator-${i}`);
            if (!ind) continue;
            ind.classList.remove('active', 'completed');
            if (i < s) ind.classList.add('completed');
            else if (i === s) ind.classList.add('active');
        }
    },

    showWelcomePage() { this.togglePage('welcome-page'); },
    showImportPage() { this.togglePage('import-page'); this.goToStep(1); },
    showDashboard() { 
        this.togglePage('dashboard-page'); 
        // 显示导出按钮
        const headerActions = document.getElementById('header-actions');
        if (headerActions) headerActions.style.display = 'flex'; 
        // 显示筛选栏
        const filterBar = document.getElementById('dashboard-filter-bar');
        if (filterBar) filterBar.classList.remove('hidden');
        this.initDashboard(); 
    },
    
    togglePage(id) {
        ['welcome-page', 'import-page', 'dashboard-page'].forEach(p => {
            const el = document.getElementById(p);
            if (el) el.style.display = p === id ? 'block' : 'none';
        });
        // 隐藏筛选栏（只在 Dashboard 显示）
        if (id !== 'dashboard-page') {
            const filterBar = document.getElementById('dashboard-filter-bar');
            if (filterBar) filterBar.classList.add('hidden');
            // 隐藏导出按钮
            const headerActions = document.getElementById('header-actions');
            if (headerActions) headerActions.style.display = 'none';
        }
    },

    // ========== Dashboard ==========
    
    initDashboard() {
        console.log('初始化Dashboard:', {
            员工总数: this.data.employees.length,
            组织节点数: this.data.orgNodes.length,
            示例员工: this.data.employees[0] ? {
                id: this.data.employees[0].id,
                name: this.data.employees[0].name,
                orgNodeId: this.data.employees[0].orgNodeId,
                empType: this.data.employees[0].empType
            } : null,
            示例节点: this.data.orgNodes[0] ? {
                id: this.data.orgNodes[0].id,
                name: this.data.orgNodes[0].name
            } : null
        });
        
        this.data.filteredEmployees = [...this.data.employees];
        this.initFilters();
        // initFilters 中已经调用了 applyFilters，这里不再重复调用
        
        // 初始化组织架构编辑器
        if (window.OrgEditor) {
            OrgEditor.init(this.data.employees, this.data.orgNodes);
        }
    },

    initFilters() {
        console.log('初始化筛选');
        this.renderOtherFilters();
        this.data.filteredEmployees = [...this.data.employees];
        this.applyFilters();
    },

    // 设置默认部门筛选：勾选"众安保险"下的所有二级部门
    setDefaultOrgFilter() {
        if (this.data.filters.orgNodes.size > 0) {
            console.log('已有部门筛选，跳过默认设置');
            return; // 已有筛选，不覆盖
        }
        
        // 找到根节点（众安保险）
        const root = this.data.orgNodes.find(n => !n.parentId);
        console.log('根节点:', root?.name, '子节点数:', root?.children?.length);
        
        if (!root || !root.children) {
            console.log('没有根节点或子节点，跳过默认筛选');
            return;
        }
        
        // 勾选所有二级部门（事业部级别）
        for (const child of root.children) {
            const allIds = this.getAllNodeIds(child);
            console.log('勾选部门:', child.name, '包含节点数:', allIds.length);
            allIds.forEach(id => this.data.filters.orgNodes.add(id));
        }
        
        console.log('默认部门筛选设置完成，共', this.data.filters.orgNodes.size, '个节点');
        this.renderFilterOrgTree();
        this.applyFilters();
    },

    // 获取节点及其所有子节点的ID
    getAllNodeIds(node) {
        const ids = [node.id];
        if (node.children) {
            for (const c of node.children) ids.push(...this.getAllNodeIds(c));
        }
        return ids;
    },

    // 渲染其他筛选条件（基于当前筛选结果动态更新）
    renderOtherFilters() {
        // 更新徽章数字
        const updateBadge = (id, count) => {
            const badge = document.getElementById(id);
            if (badge) {
                if (count > 0) {
                    badge.textContent = count;
                    badge.classList.remove('hidden');
                } else {
                    badge.classList.add('hidden');
                }
            }
        };
        
        updateBadge('badge-dept', this.data.filters.orgNodes.size);
        updateBadge('badge-type', this.data.filters.empTypes.size);
        updateBadge('badge-level', this.data.filters.jobLevels.size);
        
        // 更新已选标签显示
        this.renderSelectedTags();
        
        // 如果抽屉打开，更新抽屉内容
        this.updateFilterDrawer();
    },
    
    renderSelectedTags() {
        const container = document.getElementById('filter-selected-tags');
        if (!container) return;
        
        let html = '';
        
        // 已选部门（显示前2个）
        const selectedDepts = Array.from(this.data.filters.orgNodes).slice(0, 2);
        selectedDepts.forEach(nodeId => {
            const node = this.data.orgNodes.find(n => n.id === nodeId);
            if (node) {
                html += `<span onclick="app.toggleOrgFilter('${nodeId}')" class="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-blue-100 text-blue-700 text-xs cursor-pointer hover:bg-blue-200">
                    <i class="fas fa-building text-[10px]"></i>${node.name}
                    <i class="fas fa-times text-[10px] opacity-50"></i>
                </span>`;
            }
        });
        if (this.data.filters.orgNodes.size > 2) {
            html += `<span class="text-xs text-gray-400">+${this.data.filters.orgNodes.size - 2}</span>`;
        }
        
        // 已选类型
        this.data.filters.empTypes.forEach(t => {
            html += `<span onclick="app.toggleFilter('empTypes', '${t}')" class="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-green-100 text-green-700 text-xs cursor-pointer hover:bg-green-200">
                ${t}<i class="fas fa-times text-[10px] opacity-50"></i>
            </span>`;
        });
        
        // 已选职级
        this.data.filters.jobLevels.forEach(l => {
            html += `<span onclick="app.toggleFilter('jobLevels', '${l}')" class="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-orange-100 text-orange-700 text-xs cursor-pointer hover:bg-orange-200">
                ${l}<i class="fas fa-times text-[10px] opacity-50"></i>
            </span>`;
        });
        
        // 已选工作地
        this.data.filters.locations.forEach(l => {
            html += `<span onclick="app.toggleFilter('locations', '${l}')" class="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-purple-100 text-purple-700 text-xs cursor-pointer hover:bg-purple-200">
                ${l}<i class="fas fa-times text-[10px] opacity-50"></i>
            </span>`;
        });
        
        container.innerHTML = html || '<span class="text-xs text-gray-400">全部数据</span>';
    },
    
    currentDrawerType: null,
    
    toggleFilterDrawer(type) {
        this.currentDrawerType = type;
        const drawer = document.getElementById('filter-drawer');
        const overlay = document.getElementById('filter-drawer-overlay');
        const title = document.getElementById('filter-drawer-title');
        
        if (!drawer || !overlay) return;
        
        // 设置标题
        const titles = { 'dept': '选择部门', 'type': '员工类型', 'level': '职级', 'other': '更多筛选' };
        title.textContent = titles[type] || '筛选';
        
        // 显示遮罩和抽屉
        overlay.classList.remove('hidden');
        drawer.classList.remove('translate-x-full');
        
        // 渲染内容
        this.updateFilterDrawer();
    },
    
    closeFilterDrawer() {
        const drawer = document.getElementById('filter-drawer');
        const overlay = document.getElementById('filter-drawer-overlay');
        
        if (drawer) drawer.classList.add('translate-x-full');
        if (overlay) overlay.classList.add('hidden');
        
        this.currentDrawerType = null;
    },
    
    updateFilterDrawer() {
        const content = document.getElementById('filter-drawer-content');
        if (!content || !this.currentDrawerType) return;
        
        const emps = this.data.filteredEmployees;
        let html = '';
        
        switch (this.currentDrawerType) {
            case 'dept':
                // 确保树已展开
                if (this.data.filterTreeExpanded.size === 0) {
                    this.data.orgNodes.filter(n => !n.parentId || n.level <= 1).forEach(n => {
                        this.data.filterTreeExpanded.add(n.id);
                    });
                }
                html = this.renderDeptDrawerContent();
                break;
            case 'type':
                const types = {};
                for (const e of emps) types[e.empType || '未设置'] = (types[e.empType || '未设置'] || 0) + 1;
                html = Object.entries(types).map(([t, c]) => `
                    <label class="flex items-center gap-3 p-2 hover:bg-gray-50 rounded cursor-pointer">
                        <input type="checkbox" ${this.data.filters.empTypes.has(t) ? 'checked' : ''} onchange="app.toggleFilter('empTypes', '${t}')" class="rounded">
                        <span class="flex-1">${t}</span>
                        <span class="text-xs text-gray-400">${c}人</span>
                    </label>
                `).join('');
                break;
            case 'level':
                const levels = {};
                for (const e of emps) levels[e.jobLevel || '未设置'] = (levels[e.jobLevel || '未设置'] || 0) + 1;
                const levelWeights = {'G6': 110, 'M6': 105, 'G5': 100, 'M5': 95, 'T10': 90, 'G4': 85, 'M4': 80, 'T9': 75, 'G3': 70, 'M3': 65, 'T8': 60, 'G2': 55, 'M2': 50, 'T7': 45, 'G1': 40, 'M1': 35, 'T6': 30, 'T5': 25, 'T4': 20, 'T3': 15, 'T2': 10, 'T1': 5};
                const sortedLevels = Object.entries(levels).sort((a, b) => (levelWeights[b[0]] || 0) - (levelWeights[a[0]] || 0));
                html = sortedLevels.map(([l, c]) => `
                    <label class="flex items-center gap-3 p-2 hover:bg-gray-50 rounded cursor-pointer">
                        <input type="checkbox" ${this.data.filters.jobLevels.has(l) ? 'checked' : ''} onchange="app.toggleFilter('jobLevels', '${l}')" class="rounded">
                        <span class="flex-1 font-medium">${l}</span>
                        <span class="text-xs text-gray-400">${c}人</span>
                    </label>
                `).join('');
                break;
            case 'other':
                // 职类 + 工作地
                html = '<div class="space-y-4">';
                // 职类
                html += '<div><h4 class="font-medium text-gray-700 mb-2">职类</h4><div id="drawer-job-family"></div></div>';
                // 工作地
                const locs = {};
                for (const e of emps) locs[e.location || '未设置'] = (locs[e.location || '未设置'] || 0) + 1;
                html += '<div><h4 class="font-medium text-gray-700 mb-2">工作地</h4>';
                html += Object.entries(locs).map(([l, c]) => `
                    <label class="flex items-center gap-3 p-2 hover:bg-gray-50 rounded cursor-pointer">
                        <input type="checkbox" ${this.data.filters.locations.has(l) ? 'checked' : ''} onchange="app.toggleFilter('locations', '${l}')" class="rounded">
                        <span class="flex-1">${l}</span>
                        <span class="text-xs text-gray-400">${c}人</span>
                    </label>
                `).join('');
                html += '</div></div>';
                break;
        }
        
        content.innerHTML = html;
        
        // 如果是其他面板，渲染职类树
        if (this.currentDrawerType === 'other') {
            this.renderJobFamilyTreeInDrawer();
        }
    },
    
    renderDeptDrawerContent() {
        const roots = this.data.orgNodes.filter(n => !n.parentId);
        if (roots.length === 0) return '<div class="text-gray-400">暂无部门数据</div>';
        
        return `<div class="space-y-1">${roots.map(n => this.renderDeptDrawerNode(n, 0)).join('')}</div>`;
    },
    
    renderDeptDrawerNode(node, depth) {
        const hasChildren = node.children && node.children.length > 0;
        const isExpanded = this.data.filterTreeExpanded.has(node.id);
        const isChecked = this.data.filters.orgNodes.has(node.id);
        
        let html = `<div style="margin-left: ${depth * 16}px">`;
        html += `<div class="flex items-center gap-2 py-1.5 hover:bg-gray-50 rounded cursor-pointer" onclick="event.stopPropagation(); app.toggleOrgFilter('${node.id}')">`;
        
        // 展开按钮（仅占位，点击行即可勾选）
        if (hasChildren) {
            html += `<button onclick="event.stopPropagation(); app.toggleFilterNode('${node.id}')" class="w-5 h-5 flex items-center justify-center text-gray-400 hover:text-blue-600">`;
            html += `<i class="fas fa-chevron-${isExpanded ? 'down' : 'right'} text-xs"></i>`;
            html += `</button>`;
        } else {
            html += `<span class="w-5"></span>`;
        }
        
        // 复选框
        html += `<input type="checkbox" ${isChecked ? 'checked' : ''} class="rounded pointer-events-none">`;
        
        // 名称
        html += `<span class="flex-1 text-sm ${hasChildren ? 'font-medium' : ''}">${node.name}</span>`;
        
        // 人数
        html += `<span class="text-xs text-gray-400">${node.totalCount}人</span>`;
        
        html += `</div>`;
        
        // 子节点
        if (hasChildren && isExpanded) {
            html += `<div>${node.children.map(c => this.renderDeptDrawerNode(c, depth + 1)).join('')}</div>`;
        }
        
        html += `</div>`;
        return html;
    },
    
    renderJobFamilyTreeInDrawer() {
        const container = document.getElementById('drawer-job-family');
        if (!container) return;
        
        const emps = this.data.filteredEmployees;
        const tree = {};
        for (const e of emps) {
            const family = e.jobFamily || '未设置';
            const l1 = e.jobFamilyL1 || '其他';
            const l2 = e.jobFamilyL2 || '其他';
            
            if (!tree[family]) tree[family] = { count: 0, children: {} };
            tree[family].count++;
            
            if (!tree[family].children[l1]) tree[family].children[l1] = { count: 0, children: {} };
            tree[family].children[l1].count++;
            
            if (!tree[family].children[l1].children[l2]) tree[family].children[l1].children[l2] = { count: 0 };
            tree[family].children[l1].children[l2].count++;
        }
        
        let html = '';
        for (const [family, familyData] of Object.entries(tree)) {
            const isFamilyChecked = this.isJobFamilyChecked(family);
            html += `<div class="mb-2">`;
            html += `<label class="flex items-center gap-2 py-1 cursor-pointer hover:bg-gray-50 rounded">`;
            html += `<input type="checkbox" ${isFamilyChecked ? 'checked' : ''} onchange="app.toggleJobFamilyFilter('${family}', null, null)" class="rounded">`;
            html += `<span class="flex-1 font-medium">${family}</span>`;
            html += `<span class="text-xs text-gray-400">${familyData.count}人</span>`;
            html += `</label>`;
            
            // 一级职类
            for (const [l1, l1Data] of Object.entries(familyData.children)) {
                const isL1Checked = this.isJobFamilyChecked(family, l1);
                html += `<div style="margin-left: 20px;">`;
                html += `<label class="flex items-center gap-2 py-1 cursor-pointer hover:bg-gray-50 rounded">`;
                html += `<input type="checkbox" ${isL1Checked ? 'checked' : ''} onchange="app.toggleJobFamilyFilter('${family}', '${l1}', null)" class="rounded">`;
                html += `<span class="flex-1">${l1}</span>`;
                html += `<span class="text-xs text-gray-400">${l1Data.count}人</span>`;
                html += `</label>`;
                
                // 二级职类
                for (const [l2, l2Data] of Object.entries(l1Data.children)) {
                    const isL2Checked = this.isJobFamilyChecked(family, l1, l2);
                    html += `<div style="margin-left: 20px;">`;
                    html += `<label class="flex items-center gap-2 py-1 cursor-pointer hover:bg-gray-50 rounded">`;
                    html += `<input type="checkbox" ${isL2Checked ? 'checked' : ''} onchange="app.toggleJobFamilyFilter('${family}', '${l1}', '${l2}')" class="rounded">`;
                    html += `<span class="flex-1 text-sm text-gray-600">${l2}</span>`;
                    html += `<span class="text-xs text-gray-400">${l2Data.count}人</span>`;
                    html += `</label>`;
                    html += `</div>`;
                }
                html += `</div>`;
            }
            html += `</div>`;
        }
        
        container.innerHTML = html;
    },
    
    clearCurrentFilter() {
        switch (this.currentDrawerType) {
            case 'dept':
                this.data.filters.orgNodes.clear();
                break;
            case 'type':
                this.data.filters.empTypes.clear();
                break;
            case 'level':
                this.data.filters.jobLevels.clear();
                break;
            case 'other':
                this.data.filters.jobFamilies.clear();
                this.data.filters.locations.clear();
                break;
        }
        this.applyFilters();
        this.updateFilterDrawer();
    },

    // 渲染职类级联树 - 复选框
    renderJobFamilyTree() {
        const container = document.getElementById('filter-job-family');
        if (!container) return;
        
        const emps = this.data.filteredEmployees;
        
        // 构建职类树结构
        const tree = {};
        for (const e of emps) {
            const family = e.jobFamily || '未设置';
            const l1 = e.jobFamilyL1 || '其他';
            const l2 = e.jobFamilyL2 || '其他';
            
            if (!tree[family]) tree[family] = { count: 0, children: {} };
            tree[family].count++;
            
            if (!tree[family].children[l1]) tree[family].children[l1] = { count: 0, children: {} };
            tree[family].children[l1].count++;
            
            if (!tree[family].children[l1].children[l2]) tree[family].children[l1].children[l2] = { count: 0 };
            tree[family].children[l1].children[l2].count++;
        }
        
        // 渲染树 - 复选框
        let html = '';
        for (const [family, familyData] of Object.entries(tree)) {
            const familyId = `jf-${family}`;
            const isFamilyExpanded = this.data.filterTreeExpanded.has(familyId);
            const isFamilyChecked = this.isJobFamilyChecked(family);
            const hasL1 = Object.keys(familyData.children).length > 0;
            
            html += `<div class="mb-1">`;
            html += `<div class="flex items-center gap-1 py-1 hover:bg-gray-50 rounded">`;
            
            if (hasL1) {
                html += `<button onclick="event.stopPropagation(); app.toggleJobFamilyNode('${family}')" class="w-4 h-4 flex items-center justify-center text-gray-400 hover:text-blue-600 flex-shrink-0">`;
                html += `<i class="fas fa-chevron-${isFamilyExpanded ? 'down' : 'right'} text-xs"></i>`;
                html += `</button>`;
            } else {
                html += `<span class="w-4 flex-shrink-0"></span>`;
            }
            
            html += `<label class="flex items-center gap-2 cursor-pointer flex-1 min-w-0">`;
            html += `<input type="checkbox" ${isFamilyChecked ? 'checked' : ''} onchange="app.toggleJobFamilyFilter('${family}', null, null)" class="rounded text-blue-600 flex-shrink-0">`;
            html += `<span class="text-sm font-medium truncate">${family}</span>`;
            html += `<span class="text-xs text-gray-400 flex-shrink-0">${familyData.count}</span>`;
            html += `</label>`;
            html += `</div>`;
            
            if (isFamilyExpanded && hasL1) {
                for (const [l1, l1Data] of Object.entries(familyData.children)) {
                    const l1Id = `jf-${family}-${l1}`;
                    const isL1Expanded = this.data.filterTreeExpanded.has(l1Id);
                    const isL1Checked = this.isJobFamilyChecked(family, l1);
                    const hasL2 = Object.keys(l1Data.children).length > 0;
                    
                    html += `<div style="padding-left: 16px;">`;
                    html += `<div class="flex items-center gap-1 py-1 hover:bg-gray-50 rounded">`;
                    
                    if (hasL2) {
                        html += `<button onclick="event.stopPropagation(); app.toggleJobFamilyNode('${family}-${l1}')" class="w-4 h-4 flex items-center justify-center text-gray-400 hover:text-blue-600 flex-shrink-0">`;
                        html += `<i class="fas fa-chevron-${isL1Expanded ? 'down' : 'right'} text-xs"></i>`;
                        html += `</button>`;
                    } else {
                        html += `<span class="w-4 flex-shrink-0"></span>`;
                    }
                    
                    html += `<label class="flex items-center gap-2 cursor-pointer flex-1 min-w-0">`;
                    html += `<input type="checkbox" ${isL1Checked ? 'checked' : ''} onchange="app.toggleJobFamilyFilter('${family}', '${l1}', null)" class="rounded text-blue-600 flex-shrink-0">`;
                    html += `<span class="text-sm truncate">${l1}</span>`;
                    html += `<span class="text-xs text-gray-400 flex-shrink-0">${l1Data.count}</span>`;
                    html += `</label>`;
                    html += `</div>`;
                    
                    if (isL1Expanded && hasL2) {
                        for (const [l2, l2Data] of Object.entries(l1Data.children)) {
                            const isL2Checked = this.isJobFamilyChecked(family, l1, l2);
                            
                            html += `<div style="padding-left: 32px;">`;
                            html += `<div class="flex items-center gap-1 py-1 hover:bg-gray-50 rounded">`;
                            html += `<span class="w-4 flex-shrink-0"></span>`;
                            
                            html += `<label class="flex items-center gap-2 cursor-pointer flex-1 min-w-0">`;
                            html += `<input type="checkbox" ${isL2Checked ? 'checked' : ''} onchange="app.toggleJobFamilyFilter('${family}', '${l1}', '${l2}')" class="rounded text-blue-600 flex-shrink-0">`;
                            html += `<span class="text-sm truncate">${l2}</span>`;
                            html += `<span class="text-xs text-gray-400 flex-shrink-0">${l2Data.count}</span>`;
                            html += `</label>`;
                            html += `</div>`;
                            html += `</div>`;
                        }
                    }
                    
                    html += `</div>`;
                }
            }
            
            html += `</div>`;
        }
        
        container.innerHTML = html || '<div class="text-gray-400 text-sm">暂无职类数据</div>';
    },

    // 切换职类节点展开/收起
    toggleJobFamilyNode(key) {
        const id = `jf-${key}`;
        if (this.data.filterTreeExpanded.has(id)) {
            this.data.filterTreeExpanded.delete(id);
        } else {
            this.data.filterTreeExpanded.add(id);
        }
        this.renderJobFamilyTree();
    },

    // 检查职类是否被选中（级联逻辑）
    isJobFamilyChecked(family, l1, l2) {
        const set = this.data.filters.jobFamilies;
        const path = l2 ? `${family}|${l1}|${l2}` : (l1 ? `${family}|${l1}` : family);
        
        // 对于二级职类：检查是否自己被选中
        if (l2) {
            return set.has(path);
        }
        
        // 对于一级职类：检查自己是否被选中，或是否有子级被选中
        if (l1) {
            if (set.has(path)) return true;
            // 检查是否有子二级职类被选中
            for (const val of set) {
                if (val.startsWith(path + '|')) return true;
            }
            return false;
        }
        
        // 对于职类：检查自己是否被选中，或是否有子级被选中
        if (set.has(path)) return true;
        for (const val of set) {
            if (val.startsWith(family + '|')) return true;
        }
        return false;
    },

    // 切换职类筛选（级联逻辑）
    toggleJobFamilyFilter(family, l1, l2) {
        const set = this.data.filters.jobFamilies;
        const path = l2 ? `${family}|${l1}|${l2}` : (l1 ? `${family}|${l1}` : family);
        
        // 获取当前职类树，用于级联操作
        const emps = this.data.filteredEmployees;
        const tree = {};
        for (const e of this.data.employees) {
            const f = e.jobFamily || '未设置';
            const lvl1 = e.jobFamilyL1 || '其他';
            const lvl2 = e.jobFamilyL2 || '其他';
            if (!tree[f]) tree[f] = {};
            if (!tree[f][lvl1]) tree[f][lvl1] = new Set();
            tree[f][lvl1].add(lvl2);
        }
        
        const isAdding = !set.has(path);
        
        if (isAdding) {
            // 勾选操作
            set.add(path);
            
            // 如果勾选的是父级（职类或一级职类），需要级联勾选所有子级
            if (!l2) {
                // 勾选的是职类或一级职类，级联勾选所有子级
                const cascadeAdd = (prefix) => {
                    for (const val of set) {
                        if (val.startsWith(prefix + '|')) {
                            // 这个子级已经被勾选了，不用重复添加
                        }
                    }
                };
                cascadeAdd(path);
            }
        } else {
            // 取消勾选操作
            set.delete(path);
            
            // 如果取消的是父级，需要级联取消所有子级
            if (!l2) {
                const toDelete = [];
                for (const val of set) {
                    if (val.startsWith(path + '|')) {
                        toDelete.push(val);
                    }
                }
                toDelete.forEach(v => set.delete(v));
            }
        }
        
        this.renderJobFamilyTree();
        this.applyFilters();
    },

    renderFilterOrgTree() {
        const container = document.getElementById('filter-org-tree');
        if (!container) return;
        
        const roots = this.data.orgNodes.filter(n => !n.parentId);
        if (roots.length === 0) {
            container.innerHTML = '<div class="text-gray-400 text-sm">暂无部门数据</div>';
            return;
        }
        
        if (this.data.filterTreeExpanded.size === 0) {
            this.data.orgNodes.forEach(n => {
                if (n.level <= 1) this.data.filterTreeExpanded.add(n.id);
            });
        }
        
        container.innerHTML = roots.map(n => this.renderFilterOrgNode(n, 0)).join('');
    },

    renderFilterOrgNode(node, depth) {
        const hasChildren = node.children && node.children.length > 0;
        const isExpanded = this.data.filterTreeExpanded.has(node.id);
        const isChecked = this.data.filters.orgNodes.has(node.id);
        
        let html = `<div style="padding-left: ${depth * 12}px">`;
        
        html += `<div class="flex items-center gap-1 py-1 hover:bg-gray-50 rounded">`;
        
        if (hasChildren) {
            html += `<button onclick="event.stopPropagation(); app.toggleFilterNode('${node.id}')" class="w-4 h-4 flex items-center justify-center text-gray-400 hover:text-blue-600 flex-shrink-0">`;
            html += `<i class="fas fa-chevron-${isExpanded ? 'down' : 'right'} text-xs"></i>`;
            html += `</button>`;
        } else {
            html += `<span class="w-4 flex-shrink-0"></span>`;
        }
        
        html += `<label class="flex items-center gap-2 cursor-pointer flex-1 min-w-0">`;
        html += `<input type="checkbox" value="${node.id}" ${isChecked ? 'checked' : ''} onchange="app.toggleOrgFilter('${node.id}')" class="rounded text-blue-600 flex-shrink-0">`;
        html += `<span class="text-sm truncate ${hasChildren ? 'font-medium' : ''}">${node.name}</span>`;
        html += `<span class="text-xs text-gray-400 flex-shrink-0">${node.directCount}/${node.totalCount}</span>`;
        html += `</label>`;
        
        html += `</div>`;
        
        if (hasChildren && isExpanded) {
            html += `<div>${node.children.map(c => this.renderFilterOrgNode(c, depth + 1)).join('')}</div>`;
        }
        
        html += `</div>`;
        return html;
    },

    toggleFilterNode(nodeId) {
        if (this.data.filterTreeExpanded.has(nodeId)) {
            this.data.filterTreeExpanded.delete(nodeId);
        } else {
            this.data.filterTreeExpanded.add(nodeId);
        }
        // 更新抽屉中的部门树
        this.updateFilterDrawer();
    },



    toggleFilter(type, value) {
        const set = this.data.filters[type];
        set.has(value) ? set.delete(value) : set.add(value);
        this.applyFilters();
    },

    toggleOrgFilter(nodeId) {
        const node = this.data.orgNodes.find(n => n.id === nodeId);
        const set = this.data.filters.orgNodes;
        
        const getAllNodeIds = (n) => {
            const ids = [n.id];
            if (n.children) {
                for (const c of n.children) ids.push(...getAllNodeIds(c));
            }
            return ids;
        };
        
        const allIds = getAllNodeIds(node);
        
        if (set.has(nodeId)) {
            allIds.forEach(id => set.delete(id));
        } else {
            allIds.forEach(id => set.add(id));
        }
        
        this.renderFilterOrgTree();
        this.applyFilters();
    },

    // 应用筛选条件
    applyFilters() {
        const f = this.data.filters;
        const beforeCount = this.data.employees.length;
        
        // 如果没有设置任何筛选条件，显示所有数据
        const hasFilters = f.orgNodes.size > 0 || f.empTypes.size > 0 || 
                          f.jobLevels.size > 0 || f.jobFamilies.size > 0 || 
                          f.locations.size > 0 || f.search;
        
        if (!hasFilters) {
            this.data.filteredEmployees = [...this.data.employees];
        } else {
            // 预构建用于快速查找的数据结构
            const orgNodeParents = new Map();
            for (const node of this.data.orgNodes) {
                orgNodeParents.set(node.id, node.parentId);
            }
            
            this.data.filteredEmployees = this.data.employees.filter(e => {
                // 部门筛选
                if (f.orgNodes.size > 0) {
                    if (!e.orgNodeId) return false;
                    
                    let currentNodeId = e.orgNodeId;
                    let isInSelected = false;
                    
                    while (currentNodeId) {
                        if (f.orgNodes.has(currentNodeId)) {
                            isInSelected = true;
                            break;
                        }
                        currentNodeId = orgNodeParents.get(currentNodeId);
                    }
                    
                    if (!isInSelected) return false;
                }
                
                if (f.empTypes.size > 0 && !f.empTypes.has(e.empType)) return false;
                
                if (f.jobLevels.size > 0) {
                    let match = f.jobLevels.has(e.jobLevel);
                    if (!match) {
                        const mapped = this.getJobLevelMapping(e.jobLevel);
                        match = mapped.some(m => f.jobLevels.has(m));
                    }
                    if (!match) return false;
                }
                
                // 职类级联筛选
                if (f.jobFamilies.size > 0) {
                    const family = e.jobFamily || '未设置';
                    const l1 = e.jobFamilyL1 || '其他';
                    const l2 = e.jobFamilyL2 || '其他';
                    
                    const empPath3 = `${family}|${l1}|${l2}`;
                    const empPath2 = `${family}|${l1}`;
                    const empPath1 = family;
                    
                    let match = false;
                    for (const key of f.jobFamilies) {
                        if (empPath3.startsWith(key) || empPath2.startsWith(key) || empPath1 === key) {
                            match = true;
                            break;
                        }
                    }
                    
                    if (!match) return false;
                }
                
                if (f.locations.size > 0 && !f.locations.has(e.location)) return false;
                if (f.search && !e.name.toLowerCase().includes(f.search) && !e.id.toLowerCase().includes(f.search)) return false;
                return true;
            });
        }
        
        // 更新所有组件
        this.updateKPIs();
        this.renderCharts();
        this.renderOtherFilters();
        this.updateClearFiltersButton();
        
        // 更新组织架构编辑器
        if (window.OrgEditor) {
            OrgEditor.render();
        }
    },

    updateKPIs() {
        const emps = this.data.filteredEmployees;
        
        const totalEl = document.getElementById('kpi-total-employees');
        if (totalEl) totalEl.textContent = emps.length;
        
        // 平均管理幅度 - 统计筛选范围内是管理者的人（基于全量数据计算管理幅度）
        // 步骤1：在全量数据中统计每个人的直接下属数
        const allEmps = this.data.employees;
        const allManagerDirectCounts = {};
        for (const emp of allEmps) {
            if (emp.managerName) {
                const mgrName = String(emp.managerName).trim();
                allManagerDirectCounts[mgrName] = (allManagerDirectCounts[mgrName] || 0) + 1;
            }
        }
        
        // 步骤2：在筛选范围内找出是管理者的人（在全量数据中有下属）
        let totalDirectSpan = 0;
        let managerCount = 0;
        for (const emp of emps) {
            const count = allManagerDirectCounts[emp.name] || 0;
            if (count > 0) {
                totalDirectSpan += count;
                managerCount++;
            }
        }
        
        const spanEl = document.getElementById('kpi-span-control');
        if (spanEl) spanEl.textContent = managerCount > 0 ? (totalDirectSpan / managerCount).toFixed(1) : '0';
        
        const managerCountEl = document.getElementById('kpi-manager-count');
        if (managerCountEl) managerCountEl.textContent = managerCount;
        
        const depth = Math.max(...this.data.orgNodes.map(n => n.level), 0);
        const depthEl = document.getElementById('kpi-org-depth');
        if (depthEl) depthEl.textContent = depth;
        
        const tenures = emps.map(e => e.tenureYears).filter(t => t !== null);
        const avgTenure = tenures.length > 0 ? (tenures.reduce((a, b) => a + b, 0) / tenures.length).toFixed(1) : '-';
        const tenureEl = document.getElementById('kpi-avg-tenure');
        if (tenureEl) tenureEl.textContent = avgTenure;
        
        const ages = emps.map(e => e.age).filter(a => a !== null);
        const avgAge = ages.length > 0 ? Math.round(ages.reduce((a, b) => a + b, 0) / ages.length) : '-';
        const ageEl = document.getElementById('kpi-avg-age');
        if (ageEl) ageEl.textContent = avgAge;
        
        // 性别统计（包含未知）
        const males = emps.filter(e => e.gender === '男').length;
        const females = emps.filter(e => e.gender === '女').length;
        const unknown = emps.filter(e => !e.gender || (e.gender !== '男' && e.gender !== '女')).length;
        this.renderKpiGenderChart(males, females, unknown);
        
        const statNodes = document.getElementById('stat-org-nodes');
        if (statNodes) statNodes.textContent = this.data.orgNodes.length;
        const statEmps = document.getElementById('stat-employees');
        if (statEmps) statEmps.textContent = emps.length;
        
        // 入体系周年提醒 - 未来7天内有入体系周年
        const anniversaryReminders = this.getAnniversaryReminders(emps);
        const anniversaryEl = document.getElementById('kpi-anniversary-count');
        if (anniversaryEl) anniversaryEl.textContent = anniversaryReminders.length;
        this.data.anniversaryReminders = anniversaryReminders;
    },

    // 获取入体系周年提醒 - 未来7天内有入体系周年的员工
    getAnniversaryReminders(emps) {
        const reminders = [];
        
        // 获取今天的年月日
        const now = new Date();
        const today = {
            year: now.getFullYear(),
            month: now.getMonth(),      // 0-11
            date: now.getDate()         // 1-31
        };
        
        for (const emp of emps) {
            // 只使用入体系时间
            const joinSystemDate = emp.joinSystemDate;
            if (!joinSystemDate) continue;
            
            // 使用保存的原始值显示（如果是Date对象则格式化）
            const joinSystemDateStr = emp.joinSystemDateRaw || (typeof joinSystemDate === 'string' ? joinSystemDate : this.formatDate(joinSystemDate));
            
            // 解析日期为年月日
            const baseDate = this.parseDateParts(joinSystemDate);
            if (!baseDate) continue;
            
            // 计算工作年数
            const yearsWorked = today.year - baseDate.year;
            if (yearsWorked < 1) continue; // 小于1年不显示
            
            // 计算今年纪念日与今天的天数差
            // daysUntil = 目标日期 - 今天
            let daysUntil = this.getDaysDiff(today.year, today.month, today.date, today.year, baseDate.month, baseDate.date);
            let anniversaryYear = today.year - baseDate.year;
            
            // 如果天数为负（纪念日已过），则看明年
            if (daysUntil < 0) {
                daysUntil = this.getDaysDiff(today.year, today.month, today.date, today.year + 1, baseDate.month, baseDate.date);
                anniversaryYear = today.year + 1 - baseDate.year;
            }
            
            // 只显示未来7天内的（包括今天）
            if (daysUntil >= 0 && daysUntil <= 7) {
                reminders.push({
                    ...emp,
                    joinSystemDateStr: joinSystemDateStr,
                    daysUntil: daysUntil,
                    anniversaryYear: anniversaryYear
                });
            }
        }
        
        // 按还有几天排序
        return reminders.sort((a, b) => a.daysUntil - b.daysUntil);
    },

    // 解析日期为年月日对象 {year, month, date}
    parseDateParts(dateValue) {
        if (!dateValue) return null;
        
        if (dateValue instanceof Date) {
            return {
                year: dateValue.getFullYear(),
                month: dateValue.getMonth(),
                date: dateValue.getDate()
            };
        }
        
        const str = String(dateValue).trim();
        
        // 匹配 YYYY-MM-DD 或 YYYY/MM/DD
        const match1 = str.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
        if (match1) {
            return {
                year: parseInt(match1[1]),
                month: parseInt(match1[2]) - 1,
                date: parseInt(match1[3])
            };
        }
        
        // 匹配月日年格式 MMDDYYYY (8位数字)
        const match2 = str.match(/^(\d{2})(\d{2})(\d{4})$/);
        if (match2) {
            const month = parseInt(match2[1]) - 1;
            const date = parseInt(match2[2]);
            const year = parseInt(match2[3]);
            // 验证月日合法性
            if (month >= 0 && month <= 11 && date >= 1 && date <= 31) {
                return { year, month, date };
            }
        }
        
        // 匹配月日年格式 MDDYYYY (7位数字)
        const match3 = str.match(/^(\d)(\d{2})(\d{4})$/);
        if (match3) {
            const month = parseInt(match3[1]) - 1;
            const date = parseInt(match3[2]);
            const year = parseInt(match3[3]);
            if (month >= 0 && month <= 11 && date >= 1 && date <= 31) {
                return { year, month, date };
            }
        }
        
        return null;
    },

    // 计算两个日期的天数差（结果 = 目标日期 - 今天）
    getDaysDiff(fromYear, fromMonth, fromDate, toYear, toMonth, toDate) {
        const d1 = new Date(fromYear, fromMonth, fromDate);
        const d2 = new Date(toYear, toMonth, toDate);
        return Math.round((d2 - d1) / (1000 * 60 * 60 * 24));
    },

    // 辅助方法：获取本地日期（保留以兼容其他代码）
    getLocalDate(dateValue) {
        const parts = this.parseDateParts(dateValue);
        if (!parts) return null;
        return new Date(parts.year, parts.month, parts.date);
    },

    // KPI性别小饼图
    renderKpiGenderChart(males, females, unknown) {
        const ctx = document.getElementById('kpi-gender-chart')?.getContext('2d');
        if (!ctx) return;
        
        const data = [];
        const labels = [];
        const colors = [];
        
        if (males > 0) {
            data.push(males);
            labels.push(`男 ${males}人`);
            colors.push('#3b82f6'); // 蓝色
        }
        if (females > 0) {
            data.push(females);
            labels.push(`女 ${females}人`);
            colors.push('#ec4899'); // 粉色
        }
        if (unknown > 0) {
            data.push(unknown);
            labels.push(`未知 ${unknown}人`);
            colors.push('#9ca3af'); // 灰色
        }
        
        if (data.length === 0) {
            // 没有数据时清空
            ctx.clearRect(0, 0, ctx.canvas.width, ctx.canvas.height);
            return;
        }
        
        if (this.data.charts.kpiGender) {
            this.data.charts.kpiGender.destroy();
        }
        
        this.data.charts.kpiGender = new Chart(ctx, {
            type: 'pie',
            data: {
                labels: labels,
                datasets: [{
                    data: data,
                    backgroundColor: colors,
                    borderWidth: 1,
                    borderColor: '#fff'
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                plugins: {
                    legend: {
                        position: 'right',
                        labels: {
                            boxWidth: 10,
                            font: { size: 10 },
                            padding: 5
                        }
                    },
                    tooltip: {
                        callbacks: {
                            label: (context) => {
                                const value = context.raw;
                                const total = context.dataset.data.reduce((a, b) => a + b, 0);
                                const percentage = ((value / total) * 100).toFixed(1);
                                return `${context.label}: ${percentage}%`;
                            }
                        }
                    }
                }
            }
        });
    },

    renderCharts() {
        this.renderDeptChart();
        this.renderLevelChart();
        this.renderAgeChart();
        this.renderTenureChart();
    },

    renderDeptChart() {
        const ctx = document.getElementById('chart-dept')?.getContext('2d');
        if (!ctx) return;
        
        // 获取当前选中的部门节点
        const selectedNodeIds = Array.from(this.data.filters.orgNodes);
        
        // 找出选中的部门节点对象
        const selectedNodes = selectedNodeIds.map(id => 
            this.data.orgNodes.find(n => n.id === id)
        ).filter(Boolean);
        
        // 确定要显示的层级
        let targetLevel = 1;
        let displayLevelName = '事业部';
        
        if (selectedNodes.length > 0) {
            // 按层级分组
            const nodesByLevel = {};
            selectedNodes.forEach(n => {
                if (!nodesByLevel[n.level]) nodesByLevel[n.level] = [];
                nodesByLevel[n.level].push(n);
            });
            
            // 找到最高层级（数字最小的，根节点是0）
            const minLevel = Math.min(...Object.keys(nodesByLevel).map(Number));
            const topLevelNodes = nodesByLevel[minLevel] || [];
            
            if (minLevel === 0) {
                // 选中了根节点（众安保险），显示下一层（事业部）
                targetLevel = 1;
                displayLevelName = '事业部';
            } else if (minLevel === 1) {
                // 选中了事业部层级
                if (topLevelNodes.length === 1) {
                    // 只选了1个事业部，显示二级部门
                    targetLevel = 2;
                    displayLevelName = '二级部门';
                } else {
                    // 选了多个事业部，显示事业部层级
                    targetLevel = 1;
                    displayLevelName = '事业部';
                }
            } else if (minLevel >= 2) {
                // 选中了二级部门或更深，显示下一级
                targetLevel = minLevel + 1;
                displayLevelName = minLevel === 2 ? '三级部门' : '四级部门';
            }
        } else {
            // 没有选中任何部门，检测数据集中有几个事业部
            const businessUnits = this.data.orgNodes.filter(n => n.level === 1);
            console.log('部门分布 - 检测到事业部数量:', businessUnits.length);
            
            if (businessUnits.length === 1) {
                // 只有一个事业部，显示二级部门
                targetLevel = 2;
                displayLevelName = '二级部门';
            } else {
                // 多个事业部，显示事业部层级
                targetLevel = 1;
                displayLevelName = '事业部';
            }
        }
        
        // 统计目标层级的人数
        const stats = {};
        for (const emp of this.data.filteredEmployees) {
            if (!emp.fullOrgPath) continue;
            const parts = emp.fullOrgPath.split('/').filter(p => p && p !== 'undefined');
            
            // 获取目标层级的部门名称
            let deptName;
            if (parts.length > targetLevel) {
                deptName = parts[targetLevel];
            } else {
                deptName = parts[parts.length - 1] || '其他';
            }
            
            if (deptName && deptName !== 'undefined') {
                stats[deptName] = (stats[deptName] || 0) + 1;
            }
        }
        
        // 保存数据用于点击下钻
        this.data.deptChartData = {
            level: targetLevel,
            levelName: displayLevelName,
            stats: stats
        };
        
        if (this.data.charts.dept) this.data.charts.dept.destroy();
        
        // 按人数从多到少排序
        const sortedEntries = Object.entries(stats).sort((a, b) => b[1] - a[1]);
        const labels = sortedEntries.map(e => e[0]);
        const data = sortedEntries.map(e => e[1]);
        const colors = ['#3b82f6', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6', '#ec4899', '#06b6d4', '#84cc16', '#f97316', '#14b8a6'];
        
        this.data.charts.dept = new Chart(ctx, {
            type: 'bar',
            data: {
                labels: labels,
                datasets: [{
                    label: displayLevelName,
                    data: data,
                    backgroundColor: labels.map((_, i) => colors[i % colors.length]),
                    barPercentage: 0.6
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                onClick: (evt, elements) => {
                    if (elements.length > 0) {
                        const index = elements[0].index;
                        const deptName = labels[index];
                        this.drillDownByDept(deptName, targetLevel);
                    }
                },
                onHover: (evt, elements) => {
                    evt.native.target.style.cursor = elements.length > 0 ? 'pointer' : 'default';
                },
                plugins: {
                    legend: { display: false },
                    tooltip: {
                        callbacks: {
                            title: (items) => items[0].label,
                            label: (context) => `${context.raw}人 (点击查看明细)`
                        }
                    }
                },
                scales: {
                    y: { 
                        beginAtZero: true,
                        grace: '10%'  // 顶部留白，确保数字显示完整
                    },
                    x: { 
                        grid: { display: false },
                        ticks: {
                            autoSkip: false,
                            maxRotation: 45,
                            minRotation: 0
                        }
                    }
                }
            },
            plugins: [{
                id: 'deptLabels',
                afterDatasetsDraw: (chart) => {
                    const { ctx, chartArea } = chart;
                    chart.data.datasets.forEach((dataset, i) => {
                        const meta = chart.getDatasetMeta(i);
                        meta.data.forEach((bar, index) => {
                            const value = dataset.data[index];
                            if (value > 0) {
                                // 计算文本位置：在柱子内部，距离顶部10像素
                                const textY = bar.y + 12;
                                // 确保文本在图表区域内
                                if (textY > chartArea.top && textY < chartArea.bottom - 5) {
                                    ctx.fillStyle = '#fff';
                                    ctx.font = 'bold 11px sans-serif';
                                    ctx.textAlign = 'center';
                                    ctx.textBaseline = 'middle';
                                    ctx.fillText(value + '人', bar.x, textY);
                                }
                            }
                        });
                    });
                }
            }]
        });
    },

    // 部门分布下钻
    drillDownByDept(deptName, level) {
        const emps = this.data.filteredEmployees.filter(e => {
            if (!e.fullOrgPath) return false;
            const parts = e.fullOrgPath.split('/').filter(p => p && p !== 'undefined');
            // 匹配逻辑与 renderDeptChart 保持一致：
            // - 如果路径长度足够，检查指定层级
            // - 如果路径长度不足，检查最后一个层级
            if (parts.length > level) {
                return parts[level] === deptName;
            } else {
                return parts[parts.length - 1] === deptName;
            }
        });
        
        const levelNames = ['板块', '事业部', '二级部门', '三级部门', '四级部门'];
        const title = `${deptName} (${levelNames[level]}) 人员明细`;
        const headers = ['工号', '姓名', '部门', '职级', '岗位', '年龄', '性别', '司龄'];
        
        // 职级权重映射
        const levelWeights = {
            'G6': 110, 'M6': 105,
            'G5': 100, 'M5': 95, 'T10': 90,
            'G4': 85, 'M4': 80, 'T9': 75,
            'G3': 70, 'M3': 65, 'T8': 60,
            'G2': 55, 'M2': 50, 'T7': 45,
            'G1': 40, 'M1': 35, 'T6': 30,
            'T5': 25, 'T4': 20, 'T3': 15, 'T2': 10, 'T1': 5
        };
        
        // 排序
        const sortedEmps = emps.sort((a, b) => {
            const levelDiff = (levelWeights[b.jobLevel] || 0) - (levelWeights[a.jobLevel] || 0);
            if (levelDiff !== 0) return levelDiff;
            return (a.fullOrgPath || '').localeCompare(b.fullOrgPath || '');
        });
        
        const data = sortedEmps.map(e => [
            e.id, e.name, e.fullOrgPath || '-', e.jobLevel || '-', e.title || '-',
            e.age || '-', e.gender || '-', e.tenureYears !== null ? e.tenureYears.toFixed(1) + '年' : '-'
        ]);
        
        this.data.currentDrillData = data;
        this.data.currentDrillTitle = title;
        
        document.getElementById('drill-title').textContent = title;
        document.getElementById('drill-total').textContent = `共 ${data.length} 条记录`;
        document.getElementById('drill-table-header').innerHTML = headers.map(h => 
            `<th class="px-3 py-2 text-left text-xs font-medium text-gray-500 uppercase">${h}</th>`
        ).join('');
        document.getElementById('drill-table-body').innerHTML = data.map(row => 
            `<tr class="border-b hover:bg-gray-50">${row.map(c => `<td class="px-3 py-2 text-sm">${c}</td>`).join('')}</tr>`
        ).join('');
        
        document.getElementById('drill-down-modal').classList.add('active');
    },

    renderLevelChart() {
        const ctx = document.getElementById('chart-level')?.getContext('2d');
        if (!ctx) return;
        
        // 统计每个职级的人数
        const levelCounts = {};
        for (const e of this.data.filteredEmployees) {
            const v = e.jobLevel || '未设置';
            levelCounts[v] = (levelCounts[v] || 0) + 1;
        }
        
        // 定义职级层级（从高到低），对等职级合并显示
        // G序列完全等同于M序列: G6=M6=T11(预留), G5=M5=T10, G4=M4=T9, G3=M3=T8, G2=M2=T7, G1=M1=T6
        const levelGroups = [
            { label: 'G6/M6', levels: ['G6', 'M6'], colors: ['#7f1d1d', '#dc2626'] },
            { label: 'G5/M5/T10', levels: ['G5', 'M5', 'T10'], colors: ['#991b1b', '#ef4444', '#b91c1c'] },
            { label: 'G4/M4/T9', levels: ['G4', 'M4', 'T9'], colors: ['#9a3412', '#f97316', '#c2410c'] },
            { label: 'G3/M3/T8', levels: ['G3', 'M3', 'T8'], colors: ['#92400e', '#f59e0b', '#d97706'] },
            { label: 'G2/M2/T7', levels: ['G2', 'M2', 'T7'], colors: ['#3f6212', '#84cc16', '#65a30d'] },
            { label: 'G1/M1/T6', levels: ['G1', 'M1', 'T6'], colors: ['#14532d', '#22c55e', '#16a34a'] },
            { label: 'T5', levels: ['T5'], colors: ['#14b8a6'] },
            { label: 'T4', levels: ['T4'], colors: ['#06b6d4'] },
            { label: 'T3', levels: ['T3'], colors: ['#3b82f6'] },
            { label: 'T2', levels: ['T2'], colors: ['#6366f1'] },
            { label: 'T1', levels: ['T1'], colors: ['#8b5cf6'] }
        ];
        
        // 过滤出有数据的层级
        const activeGroups = levelGroups.filter(g => 
            g.levels.some(l => levelCounts[l] > 0)
        );
        
        // 如果没有任何数据，显示原始职级
        if (activeGroups.length === 0) {
            const sortedLevels = Object.keys(levelCounts)
                .filter(l => levelCounts[l] > 0)
                .sort();
            
            if (this.data.charts.level) this.data.charts.level.destroy();
            this.data.charts.level = new Chart(ctx, {
                type: 'bar',
                data: {
                    labels: sortedLevels,
                    datasets: [{
                        data: sortedLevels.map(l => levelCounts[l]),
                        backgroundColor: '#3b82f6'
                    }]
                },
                options: {
                    indexAxis: 'y',
                    responsive: true,
                    maintainAspectRatio: false,
                    plugins: { legend: { display: false } },
                    scales: { x: { beginAtZero: true } }
                }
            });
            return;
        }
        
        // 为每个对等职级创建数据集（实现一行内堆叠显示）
        const maxLevels = Math.max(...activeGroups.map(g => g.levels.length));
        const datasets = [];
        
        for (let i = 0; i < maxLevels; i++) {
            datasets.push({
                label: `职级${i + 1}`,
                data: activeGroups.map(g => {
                    const level = g.levels[i];
                    return level ? (levelCounts[level] || 0) : 0;
                }),
                backgroundColor: activeGroups.map(g => g.colors[i] || g.colors[0]),
                barPercentage: 0.6
            });
        }
        
        // 保存 activeGroups 用于点击事件
        this.data.levelGroups = activeGroups;
        
        if (this.data.charts.level) this.data.charts.level.destroy();
        this.data.charts.level = new Chart(ctx, {
            type: 'bar',
            data: {
                labels: activeGroups.map(g => g.label),
                datasets: datasets
            },
            options: {
                indexAxis: 'y',
                responsive: true,
                maintainAspectRatio: false,
                onClick: (evt, elements) => {
                    if (elements.length > 0) {
                        const index = elements[0].index;
                        const group = activeGroups[index];
                        this.drillDownByLevelGroup(group);
                    }
                },
                onHover: (evt, elements) => {
                    evt.native.target.style.cursor = elements.length > 0 ? 'pointer' : 'default';
                },
                plugins: {
                    legend: { display: false },
                    tooltip: {
                        callbacks: {
                            title: (items) => {
                                const idx = items[0].dataIndex;
                                return activeGroups[idx].label + ' (点击查看明细)';
                            },
                            label: (context) => {
                                const idx = context.dataIndex;
                                const group = activeGroups[idx];
                                const level = group.levels[context.datasetIndex];
                                if (level && context.raw > 0) {
                                    return `${level}: ${context.raw}人`;
                                }
                                return null;
                            }
                        }
                    }
                },
                scales: {
                    x: {
                        stacked: true,
                        beginAtZero: true,
                        grid: { color: '#e5e7eb' }
                    },
                    y: {
                        stacked: true,
                        grid: { display: false }
                    }
                }
            },
            plugins: [{
                id: 'datalabels',
                afterDatasetsDraw: (chart) => {
                    const { ctx } = chart;
                    const activeGroups = chart.data.labels;
                    
                    chart.data.datasets.forEach((dataset, i) => {
                        const meta = chart.getDatasetMeta(i);
                        meta.data.forEach((bar, index) => {
                            const value = dataset.data[index];
                            if (value > 0) {
                                // 获取该位置对应的职级名称
                                const group = levelGroups.find(g => g.label === activeGroups[index]);
                                const level = group?.levels[i];
                                
                                ctx.fillStyle = '#374151';
                                ctx.font = 'bold 10px sans-serif';
                                ctx.textAlign = 'left';
                                ctx.textBaseline = 'middle';
                                // 在柱子内部或外部显示
                                const text = `${level}:${value}`;
                                const textWidth = ctx.measureText(text).width;
                                
                                if (bar.width > textWidth + 10) {
                                    // 柱子够宽，显示在内部
                                    ctx.fillStyle = '#fff';
                                    ctx.fillText(text, bar.x - bar.width/2, bar.y);
                                } else {
                                    // 柱子不够宽，显示在外部
                                    ctx.fillStyle = '#374151';
                                    ctx.fillText(text, bar.x + 4, bar.y);
                                }
                            }
                        });
                    });
                }
            }]
        });
    },

    // 职级组下钻 - 显示特定职级组的人员明细
    drillDownByLevelGroup(group) {
        const emps = this.data.filteredEmployees;
        const allEmps = this.data.employees; // 从所有员工中查找汇报对象
        
        // 获取该职级组包含的所有职级
        const levelNames = group.levels;
        
        // 职级权重映射（用于排序）
        const levelWeights = {
            'G6': 110, 'M6': 105,
            'G5': 100, 'M5': 95, 'T10': 90,
            'G4': 85, 'M4': 80, 'T9': 75,
            'G3': 70, 'M3': 65, 'T8': 60,
            'G2': 55, 'M2': 50, 'T7': 45,
            'G1': 40, 'M1': 35, 'T6': 30,
            'T5': 25, 'T4': 20, 'T3': 15, 'T2': 10, 'T1': 5
        };
        const getLevelWeight = (level) => levelWeights[level] || 0;
        
        // 筛选并排序人员
        // 1. 职级从高到低 2. 同职级按部门分组
        const filteredEmps = emps
            .filter(e => levelNames.includes(e.jobLevel))
            .sort((a, b) => {
                // 先按职级排序（高到低）
                const levelDiff = getLevelWeight(b.jobLevel) - getLevelWeight(a.jobLevel);
                if (levelDiff !== 0) return levelDiff;
                // 同职级按部门排序
                return (a.fullOrgPath || '').localeCompare(b.fullOrgPath || '');
            });
        
        const title = `${group.label} 人员明细`;
        const headers = ['工号', '姓名', '部门', '职级', '岗位', '汇报对象', '年龄', '性别', '司龄'];
        
        const data = filteredEmps.map(e => {
            // 从所有员工中查找汇报对象
            const manager = allEmps.find(m => m.id === e.managerId);
            return [
                e.id, 
                e.name, 
                e.fullOrgPath || '-', 
                e.jobLevel || '-', 
                e.title || '-',
                manager ? manager.name : (e.managerId ? e.managerId : '-'),
                e.age || '-', 
                e.gender || '-',
                e.tenureYears !== null ? e.tenureYears.toFixed(1) + '年' : '-'
            ];
        });
        
        this.data.currentDrillData = data;
        this.data.currentDrillTitle = title;
        
        document.getElementById('drill-title').textContent = title;
        document.getElementById('drill-total').textContent = `共 ${data.length} 条记录`;
        document.getElementById('drill-table-header').innerHTML = headers.map(h => 
            `<th class="px-3 py-2 text-left text-xs font-medium text-gray-500 uppercase">${h}</th>`
        ).join('');
        document.getElementById('drill-table-body').innerHTML = data.map(row => 
            `<tr class="border-b hover:bg-gray-50">${row.map(c => `<td class="px-3 py-2 text-sm">${c}</td>`).join('')}</tr>`
        ).join('');
        
        document.getElementById('drill-down-modal').classList.add('active');
    },

    renderAgeChart() {
        const ctx = document.getElementById('chart-age')?.getContext('2d');
        if (!ctx) return;
        
        const emps = this.data.filteredEmployees;
        
        // 定义年龄区间（从大到小排序）
        const ageRanges = [
            { label: '40岁以上', min: 40, max: 999 },
            { label: '35-40岁', min: 35, max: 39 },
            { label: '30-35岁', min: 30, max: 34 },
            { label: '25-30岁', min: 25, max: 29 },
            { label: '25岁以下', min: 0, max: 24 }
        ];
        
        // 统计每个区间的人数，并保存人员列表
        const rangeData = ageRanges.map(range => {
            const people = emps.filter(e => e.age !== null && e.age >= range.min && e.age <= range.max);
            return {
                label: range.label,
                count: people.length,
                people: people
            };
        }).filter(r => r.count > 0); // 只显示有数据的区间
        
        // 保存数据用于点击事件
        this.data.ageRangeData = rangeData;
        
        if (this.data.charts.age) this.data.charts.age.destroy();
        this.data.charts.age = new Chart(ctx, {
            type: 'bar',
            data: {
                labels: rangeData.map(r => r.label),
                datasets: [{
                    data: rangeData.map(r => r.count),
                    backgroundColor: '#10b981',
                    barPercentage: 0.6
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                onClick: (evt, elements) => {
                    if (elements.length > 0) {
                        const index = elements[0].index;
                        const range = rangeData[index];
                        this.drillDownByAgeRange(range);
                    }
                },
                onHover: (evt, elements) => {
                    evt.native.target.style.cursor = elements.length > 0 ? 'pointer' : 'default';
                },
                plugins: {
                    legend: { display: false },
                    tooltip: {
                        callbacks: {
                            title: (items) => items[0].label + ' (点击查看明细)'
                        }
                    }
                },
                scales: {
                    y: { beginAtZero: true },
                    x: { grid: { display: false } }
                }
            },
            plugins: [{
                id: 'datalabels',
                afterDatasetsDraw: (chart) => {
                    const { ctx } = chart;
                    chart.data.datasets.forEach((dataset, i) => {
                        const meta = chart.getDatasetMeta(i);
                        meta.data.forEach((bar, index) => {
                            const value = dataset.data[index];
                            if (value > 0) {
                                ctx.fillStyle = '#fff';
                                ctx.font = 'bold 12px sans-serif';
                                ctx.textAlign = 'center';
                                ctx.textBaseline = 'middle';
                                // 数字显示在柱子内部顶部
                                ctx.fillText(value + '人', bar.x, bar.y + 15);
                            }
                        });
                    });
                }
            }]
        });
    },

    // 年龄区间下钻
    drillDownByAgeRange(range) {
        const title = `${range.label} 人员明细`;
        const headers = ['工号', '姓名', '部门', '职级', '岗位', '年龄', '性别', '司龄'];
        
        // 职级权重映射（用于排序）
        const levelWeights = {
            'G6': 110, 'M6': 105,
            'G5': 100, 'M5': 95, 'T10': 90,
            'G4': 85, 'M4': 80, 'T9': 75,
            'G3': 70, 'M3': 65, 'T8': 60,
            'G2': 55, 'M2': 50, 'T7': 45,
            'G1': 40, 'M1': 35, 'T6': 30,
            'T5': 25, 'T4': 20, 'T3': 15, 'T2': 10, 'T1': 5
        };
        const getLevelWeight = (level) => levelWeights[level] || 0;
        
        // 排序：职级第一，部门第二
        const sortedPeople = [...range.people].sort((a, b) => {
            const levelDiff = getLevelWeight(b.jobLevel) - getLevelWeight(a.jobLevel);
            if (levelDiff !== 0) return levelDiff;
            return (a.fullOrgPath || '').localeCompare(b.fullOrgPath || '');
        });
        
        const data = sortedPeople.map(e => [
            e.id, e.name, e.fullOrgPath || '-', e.jobLevel || '-', e.title || '-',
            e.age, e.gender || '-', e.tenureYears !== null ? e.tenureYears.toFixed(1) + '年' : '-'
        ]);
        
        this.data.currentDrillData = data;
        this.data.currentDrillTitle = title;
        
        document.getElementById('drill-title').textContent = title;
        document.getElementById('drill-total').textContent = `共 ${data.length} 条记录`;
        document.getElementById('drill-table-header').innerHTML = headers.map(h => 
            `<th class="px-3 py-2 text-left text-xs font-medium text-gray-500 uppercase">${h}</th>`
        ).join('');
        document.getElementById('drill-table-body').innerHTML = data.map(row => 
            `<tr class="border-b hover:bg-gray-50">${row.map(c => `<td class="px-3 py-2 text-sm">${c}</td>`).join('')}</tr>`
        ).join('');
        
        document.getElementById('drill-down-modal').classList.add('active');
    },

    renderGenderChart() {
        const ctx = document.getElementById('chart-gender')?.getContext('2d');
        if (!ctx) return;
        
        const emps = this.data.filteredEmployees;
        
        // 统计性别
        const genderStats = {
            '男': { count: 0, people: [] },
            '女': { count: 0, people: [] },
            '其他': { count: 0, people: [] }
        };
        
        for (const e of emps) {
            if (e.gender === '男') {
                genderStats['男'].count++;
                genderStats['男'].people.push(e);
            } else if (e.gender === '女') {
                genderStats['女'].count++;
                genderStats['女'].people.push(e);
            } else {
                genderStats['其他'].count++;
                genderStats['其他'].people.push(e);
            }
        }
        
        // 只保留有数据的类别
        const activeGenders = Object.entries(genderStats)
            .filter(([key, val]) => val.count > 0)
            .map(([key, val]) => ({ label: key, ...val }));
        
        // 保存数据用于点击事件
        this.data.genderData = activeGenders;
        
        const colors = {
            '男': '#3b82f6',    // 蓝色
            '女': '#ec4899',    // 粉色
            '其他': '#9ca3af'   // 灰色
        };
        
        if (this.data.charts.gender) this.data.charts.gender.destroy();
        this.data.charts.gender = new Chart(ctx, {
            type: 'pie',
            data: {
                labels: activeGenders.map(g => g.label),
                datasets: [{
                    data: activeGenders.map(g => g.count),
                    backgroundColor: activeGenders.map(g => colors[g.label]),
                    borderWidth: 2,
                    borderColor: '#fff'
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                onClick: (evt, elements) => {
                    if (elements.length > 0) {
                        const index = elements[0].index;
                        const gender = activeGenders[index];
                        this.drillDownByGender(gender);
                    }
                },
                onHover: (evt, elements) => {
                    evt.native.target.style.cursor = elements.length > 0 ? 'pointer' : 'default';
                },
                plugins: {
                    legend: {
                        position: 'right',
                        labels: {
                            boxWidth: 12,
                            font: { size: 11 },
                            generateLabels: (chart) => {
                                const data = chart.data;
                                return data.labels.map((label, i) => ({
                                    text: `${label}: ${data.datasets[0].data[i]}人`,
                                    fillStyle: data.datasets[0].backgroundColor[i],
                                    hidden: false,
                                    index: i
                                }));
                            }
                        }
                    },
                    tooltip: {
                        callbacks: {
                            label: (context) => {
                                const label = context.label;
                                const value = context.raw;
                                const total = context.dataset.data.reduce((a, b) => a + b, 0);
                                const percentage = ((value / total) * 100).toFixed(1);
                                return `${label}: ${value}人 (${percentage}%)`;
                            }
                        }
                    }
                }
            },
            plugins: [{
                id: 'pieLabels',
                afterDatasetsDraw: (chart) => {
                    const { ctx } = chart;
                    const dataset = chart.data.datasets[0];
                    const meta = chart.getDatasetMeta(0);
                    
                    meta.data.forEach((element, index) => {
                        const value = dataset.data[index];
                        if (value > 0) {
                            const label = chart.data.labels[index];
                            const total = dataset.data.reduce((a, b) => a + b, 0);
                            const percentage = ((value / total) * 100).toFixed(0);
                            
                            // 计算标签位置
                            const midAngle = (element.startAngle + element.endAngle) / 2;
                            const x = element.x + Math.cos(midAngle) * (element.outerRadius * 0.7);
                            const y = element.y + Math.sin(midAngle) * (element.outerRadius * 0.7);
                            
                            ctx.save();
                            ctx.fillStyle = '#fff';
                            ctx.font = 'bold 12px sans-serif';
                            ctx.textAlign = 'center';
                            ctx.textBaseline = 'middle';
                            ctx.fillText(`${value}人`, x, y - 6);
                            ctx.font = '10px sans-serif';
                            ctx.fillText(`${percentage}%`, x, y + 8);
                            ctx.restore();
                        }
                    });
                }
            }]
        });
    },

    // 性别下钻
    drillDownByGender(gender) {
        const title = `${gender.label}性 人员明细`;
        const headers = ['工号', '姓名', '部门', '职级', '岗位', '年龄', '司龄'];
        
        // 职级权重映射（用于排序）
        const levelWeights = {
            'G6': 110, 'M6': 105,
            'G5': 100, 'M5': 95, 'T10': 90,
            'G4': 85, 'M4': 80, 'T9': 75,
            'G3': 70, 'M3': 65, 'T8': 60,
            'G2': 55, 'M2': 50, 'T7': 45,
            'G1': 40, 'M1': 35, 'T6': 30,
            'T5': 25, 'T4': 20, 'T3': 15, 'T2': 10, 'T1': 5
        };
        const getLevelWeight = (level) => levelWeights[level] || 0;
        
        // 排序：职级第一，部门第二
        const sortedPeople = [...gender.people].sort((a, b) => {
            const levelDiff = getLevelWeight(b.jobLevel) - getLevelWeight(a.jobLevel);
            if (levelDiff !== 0) return levelDiff;
            return (a.fullOrgPath || '').localeCompare(b.fullOrgPath || '');
        });
        
        const data = sortedPeople.map(e => [
            e.id, e.name, e.fullOrgPath || '-', e.jobLevel || '-', e.title || '-',
            e.age || '-', e.tenureYears !== null ? e.tenureYears.toFixed(1) + '年' : '-'
        ]);
        
        this.data.currentDrillData = data;
        this.data.currentDrillTitle = title;
        
        document.getElementById('drill-title').textContent = title;
        document.getElementById('drill-total').textContent = `共 ${data.length} 条记录`;
        document.getElementById('drill-table-header').innerHTML = headers.map(h => 
            `<th class="px-3 py-2 text-left text-xs font-medium text-gray-500 uppercase">${h}</th>`
        ).join('');
        document.getElementById('drill-table-body').innerHTML = data.map(row => 
            `<tr class="border-b hover:bg-gray-50">${row.map(c => `<td class="px-3 py-2 text-sm">${c}</td>`).join('')}</tr>`
        ).join('');
        
        document.getElementById('drill-down-modal').classList.add('active');
    },

    renderTenureChart() {
        const ctx = document.getElementById('chart-tenure')?.getContext('2d');
        if (!ctx) return;
        
        const emps = this.data.filteredEmployees;
        
        // 定义司龄区间
        const tenureRanges = [
            { label: '10年以上', min: 10, max: 999 },
            { label: '5-10年', min: 5, max: 9.99 },
            { label: '3-5年', min: 3, max: 4.99 },
            { label: '1-3年', min: 1, max: 2.99 },
            { label: '1年以内', min: 0, max: 0.99 }
        ];
        
        // 统计每个区间的人数，并保存人员列表
        const rangeData = tenureRanges.map(range => {
            const people = emps.filter(e => e.tenureYears !== null && e.tenureYears >= range.min && e.tenureYears <= range.max);
            return {
                label: range.label,
                count: people.length,
                people: people
            };
        }).filter(r => r.count > 0); // 只显示有数据的区间
        
        // 保存数据用于点击事件
        this.data.tenureRangeData = rangeData;
        
        if (this.data.charts.tenure) this.data.charts.tenure.destroy();
        this.data.charts.tenure = new Chart(ctx, {
            type: 'bar',
            data: {
                labels: rangeData.map(r => r.label),
                datasets: [{
                    data: rangeData.map(r => r.count),
                    backgroundColor: '#f59e0b',
                    barPercentage: 0.6
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                onClick: (evt, elements) => {
                    if (elements.length > 0) {
                        const index = elements[0].index;
                        const range = rangeData[index];
                        this.drillDownByTenureRange(range);
                    }
                },
                onHover: (evt, elements) => {
                    evt.native.target.style.cursor = elements.length > 0 ? 'pointer' : 'default';
                },
                plugins: {
                    legend: { display: false },
                    tooltip: {
                        callbacks: {
                            title: (items) => items[0].label + ' (点击查看明细)'
                        }
                    }
                },
                scales: {
                    y: { beginAtZero: true },
                    x: { grid: { display: false } }
                }
            },
            plugins: [{
                id: 'datalabels',
                afterDatasetsDraw: (chart) => {
                    const { ctx } = chart;
                    chart.data.datasets.forEach((dataset, i) => {
                        const meta = chart.getDatasetMeta(i);
                        meta.data.forEach((bar, index) => {
                            const value = dataset.data[index];
                            if (value > 0) {
                                ctx.fillStyle = '#fff';
                                ctx.font = 'bold 12px sans-serif';
                                ctx.textAlign = 'center';
                                ctx.textBaseline = 'middle';
                                // 数字显示在柱子内部顶部
                                ctx.fillText(value + '人', bar.x, bar.y + 15);
                            }
                        });
                    });
                }
            }]
        });
    },

    // 司龄区间下钻
    drillDownByTenureRange(range) {
        const title = `${range.label} 人员明细`;
        const headers = ['工号', '姓名', '部门', '职级', '岗位', '司龄', '入本公司时间', '性别'];
        
        // 职级权重映射（用于排序）
        const levelWeights = {
            'G6': 110, 'M6': 105,
            'G5': 100, 'M5': 95, 'T10': 90,
            'G4': 85, 'M4': 80, 'T9': 75,
            'G3': 70, 'M3': 65, 'T8': 60,
            'G2': 55, 'M2': 50, 'T7': 45,
            'G1': 40, 'M1': 35, 'T6': 30,
            'T5': 25, 'T4': 20, 'T3': 15, 'T2': 10, 'T1': 5
        };
        const getLevelWeight = (level) => levelWeights[level] || 0;
        
        // 排序：职级第一，部门第二
        const sortedPeople = [...range.people].sort((a, b) => {
            const levelDiff = getLevelWeight(b.jobLevel) - getLevelWeight(a.jobLevel);
            if (levelDiff !== 0) return levelDiff;
            return (a.fullOrgPath || '').localeCompare(b.fullOrgPath || '');
        });
        
        const data = sortedPeople.map(e => [
            e.id, e.name, e.fullOrgPath || '-', e.jobLevel || '-', e.title || '-',
            e.tenureYears !== null ? e.tenureYears.toFixed(1) + '年' : '-',
            this.formatDate(e.entryDate),
            e.gender || '-'
        ]);
        
        this.data.currentDrillData = data;
        this.data.currentDrillTitle = title;
        
        document.getElementById('drill-title').textContent = title;
        document.getElementById('drill-total').textContent = `共 ${data.length} 条记录`;
        document.getElementById('drill-table-header').innerHTML = headers.map(h => 
            `<th class="px-3 py-2 text-left text-xs font-medium text-gray-500 uppercase">${h}</th>`
        ).join('');
        document.getElementById('drill-table-body').innerHTML = data.map(row => 
            `<tr class="border-b hover:bg-gray-50">${row.map(c => `<td class="px-3 py-2 text-sm">${c}</td>`).join('')}</tr>`
        ).join('');
        
        document.getElementById('drill-down-modal').classList.add('active');
    },

    // ========== 组织架构图 - 卡片视图 ==========
    
    renderOrgTree() {
        const c = document.getElementById('org-tree-container');
        if (!c) return;
        
        if (this.data.orgViewMode === 'card') {
            this.renderOrgCardView(c);
        } else {
            this.renderOrgTreeView(c);
        }
    },

    // 卡片视图 - 一屏展示
    renderOrgCardView(container) {
        let roots = this.data.orgNodes.filter(n => !n.parentId);
        
        if (this.data.filters.orgNodes.size > 0) {
            const allowedIds = new Set(this.data.filters.orgNodes);
            roots = roots.filter(r => allowedIds.has(r.id) || this.hasChildInSet(r, allowedIds));
        }
        
        if (roots.length === 0) {
            container.innerHTML = '<div class="text-gray-500 text-center py-8">暂无组织架构数据</div>';
            return;
        }
        
        // 只显示到二级部门，用卡片展示
        let html = '<div class="flex flex-wrap gap-4">';
        
        for (const root of roots) {
            html += this.renderOrgCard(root);
        }
        
        html += '</div>';
        container.innerHTML = html;
    },

    renderOrgCard(node) {
        const isFiltered = this.data.filters.orgNodes.size > 0;
        const isSelected = this.data.filters.orgNodes.has(node.id);
        
        if (isFiltered && !isSelected && !this.hasChildInSet(node, this.data.filters.orgNodes)) {
            return '';
        }
        
        const mgr = node.managerEmployee;
        const empCount = this.getNodeDirectEmployees(node.id).length;
        
        let html = `
            <div class="bg-white rounded-lg border-2 ${isSelected ? 'border-blue-500' : 'border-gray-200'} p-4 w-64 shadow-sm hover:shadow-md transition-shadow cursor-pointer" 
                 onclick="app.selectOrgNode('${node.id}')">
                <div class="flex items-center justify-between mb-2">
                    <span class="font-semibold text-gray-800">${node.name}</span>
                    <span class="text-xs bg-blue-100 text-blue-700 px-2 py-0.5 rounded-full">${node.totalCount}人</span>
                </div>
                <div class="text-xs text-gray-500 mb-2">${node.levelName}</div>
                <div class="flex items-center gap-2 text-sm text-gray-600">
                    <i class="fas fa-user-tie ${mgr ? 'text-green-500' : 'text-gray-400'}"></i>
                    <span class="truncate">${mgr ? mgr.name : (node.managerName || '暂无负责人')}</span>
                </div>
                ${node.children.length > 0 ? `
                    <div class="mt-3 pt-3 border-t text-xs text-gray-500">
                        下级部门: ${node.children.length}个
                    </div>
                ` : ''}
            </div>
        `;
        
        return html;
    },

    // 树状视图
    renderOrgTreeView(container) {
        let roots = this.data.orgNodes.filter(n => !n.parentId);
        
        if (this.data.filters.orgNodes.size > 0) {
            const allowedIds = new Set(this.data.filters.orgNodes);
            roots = roots.filter(r => allowedIds.has(r.id) || this.hasChildInSet(r, allowedIds));
        }
        
        if (roots.length === 0) {
            container.innerHTML = '<div class="text-gray-500 text-center py-8">暂无组织架构数据</div>';
            return;
        }
        
        const html = roots.map(n => this.renderOrgNode(n)).join('');
        container.innerHTML = html || '<div class="text-gray-500 text-center py-8">没有匹配的组织架构数据</div>';
    },

    hasChildInSet(node, idSet) {
        if (!node.children) return false;
        for (const child of node.children) {
            if (idSet.has(child.id) || this.hasChildInSet(child, idSet)) return true;
        }
        return false;
    },

    renderOrgNode(node) {
        if (!node) return '';
        
        const hasChildren = node.children && node.children.length > 0;
        const isExpanded = this.data.expandedNodes.has(node.id);
        const emps = this.getNodeDirectEmployees(node.id);
        const hasEmps = emps.length > 0;
        const mgr = node.managerEmployee;
        
        const isFiltered = this.data.filters.orgNodes.size > 0;
        const isInFilter = this.data.filters.orgNodes.has(node.id);
        
        if (isFiltered && !isInFilter && !this.hasChildInSet(node, this.data.filters.orgNodes)) {
            return '';
        }
        
        const countDisplay = hasChildren ? `${node.directCount}/${node.totalCount}` : `${node.directCount}`;
        
        let html = `
            <div class="org-node-wrapper" data-node-id="${node.id}">
                <div class="org-node ${this.data.selectedNodeId === node.id ? 'selected' : ''}" data-id="${node.id}">
                    ${hasChildren || hasEmps ? 
                        `<div class="org-toggle" onclick="event.stopPropagation(); app.toggleOrgNode('${node.id}')">
                            <i class="fas fa-chevron-${isExpanded ? 'down' : 'right'}"></i>
                        </div>` : 
                        '<div class="org-toggle" style="visibility:hidden"></div>'
                    }
                    <div class="org-node-content" onclick="app.selectOrgNode('${node.id}')">
                        <div class="flex items-center gap-2">
                            <i class="fas fa-building text-blue-500"></i>
                            <span class="font-semibold">${node.name}</span>
                            <span class="text-xs bg-blue-100 text-blue-700 px-2 py-0.5 rounded-full">${countDisplay}</span>
                            <span class="text-xs text-gray-400">${node.levelName || ''}</span>
                            ${isInFilter ? '<span class="text-xs bg-green-100 text-green-700 px-1 rounded">已选</span>' : ''}
                        </div>
                        <div class="flex items-center gap-2 mt-1 text-xs text-gray-500">
                            <i class="fas fa-user-tie ${mgr ? 'text-green-500' : node.managerName ? 'text-purple-500' : 'text-gray-400'}"></i>
                            <span>
                                ${mgr ? `${mgr.name} ${mgr.jobLevel ? '· ' + mgr.jobLevel : ''}` : 
                                    node.managerName ? `${node.managerName}<span class="external-badge">外部</span>` : 
                                    '<span class="text-orange-500">暂无负责人</span>'}
                            </span>
                        </div>
                    </div>
                </div>
        `;
        
        if (isExpanded) {
            html += `<div class="org-node-children">`;
            
            if (hasChildren) {
                for (const child of node.children) {
                    const childHtml = this.renderOrgNode(child);
                    if (childHtml) html += childHtml;
                }
            }
            
            if (hasEmps) {
                html += `<div class="org-employees">`;
                for (const e of emps) {
                    html += `
                        <div class="org-employee-item" data-emp-id="${e.id}">
                            <div class="org-toggle" style="visibility:hidden"></div>
                            <div class="flex items-center gap-2">
                                <i class="fas fa-user text-gray-400"></i>
                                <span class="font-medium">${e.name}</span>
                                <span class="text-xs text-blue-600">${e.jobLevel || ''}</span>
                                ${e.title ? `<span class="text-xs text-gray-500">${e.title}</span>` : ''}
                            </div>
                        </div>
                    `;
                }
                html += `</div>`;
            }
            html += `</div>`;
        }
        html += `</div>`;
        return html;
    },

    getNodeDirectEmployees(nodeId) {
        return this.data.filteredEmployees.filter(e => e.orgNodeId === nodeId);
    },

    toggleOrgNode(id) {
        if (this.data.expandedNodes.has(id)) {
            this.data.expandedNodes.delete(id);
        } else {
            this.data.expandedNodes.add(id);
        }
        this.renderOrgTree();
    },

    selectOrgNode(id) {
        this.data.selectedNodeId = id;
        this.renderOrgTree();
    },

    expandAll() {
        this.data.orgNodes.forEach(n => this.data.expandedNodes.add(n.id));
        this.renderOrgTree();
    },

    collapseAll() {
        this.data.expandedNodes.clear();
        this.renderOrgTree();
    },

    toggleViewMode() {
        this.data.orgViewMode = this.data.orgViewMode === 'tree' ? 'card' : 'tree';
        this.renderOrgTree();
        
        const btn = document.getElementById('view-mode-btn');
        if (btn) {
            btn.innerHTML = this.data.orgViewMode === 'tree' ? 
                '<i class="fas fa-th-large mr-1"></i>卡片视图' : 
                '<i class="fas fa-sitemap mr-1"></i>树状视图';
        }
    },

    expandAllFilters() {
        // 展开所有部门树节点
        this.data.orgNodes.forEach(n => this.data.filterTreeExpanded.add(n.id));
        this.renderFilterOrgTree();
    },

    collapseAllFilters() {
        // 收起部门树，只保留根节点
        this.data.filterTreeExpanded.clear();
        this.data.orgNodes.filter(n => !n.parentId).forEach(n => this.data.filterTreeExpanded.add(n.id));
        this.renderFilterOrgTree();
    },

    expandAllDept() {
        this.data.orgNodes.forEach(n => this.data.filterTreeExpanded.add(n.id));
        this.renderFilterOrgTree();
    },

    collapseAllDept() {
        this.data.filterTreeExpanded.clear();
        this.data.orgNodes.filter(n => !n.parentId).forEach(n => {
            this.data.filterTreeExpanded.add(n.id);
        });
        this.renderFilterOrgTree();
    },

    clearAllFilters() {
        // 清除所有筛选条件
        this.data.filters.orgNodes.clear();
        this.data.filters.empTypes.clear();
        this.data.filters.jobLevels.clear();
        this.data.filters.jobFamilies.clear();
        this.data.filters.locations.clear();
        this.data.filters.search = '';
        
        // 清空搜索框
        const searchInput = document.getElementById('filter-search');
        if (searchInput) searchInput.value = '';
        
        // 关闭抽屉
        this.closeFilterDrawer();
        
        // 更新UI
        this.applyFilters();
        
        this.showToast('已清除所有筛选条件');
    },

    // 更新清除筛选按钮的显示状态
    updateClearFiltersButton() {
        const btn = document.getElementById('btn-clear-filters');
        if (!btn) return;
        
        const hasFilters = this.data.filters.orgNodes.size > 0 || 
                          this.data.filters.empTypes.size > 0 || 
                          this.data.filters.jobLevels.size > 0 || 
                          this.data.filters.jobFamilies.size > 0 || 
                          this.data.filters.locations.size > 0 || 
                          this.data.filters.search;
        
        btn.style.display = hasFilters ? 'inline-block' : 'none';
    },

    async toggleFullscreen() {
        const section = document.getElementById('org-chart-section');
        const btn = event.target.closest('button');
        if (!section) return;
        
        try {
            if (!this.data.isFullscreen) {
                // 使用真正的全屏API
                if (section.requestFullscreen) {
                    await section.requestFullscreen();
                } else if (section.webkitRequestFullscreen) {
                    await section.webkitRequestFullscreen();
                } else if (section.msRequestFullscreen) {
                    await section.msRequestFullscreen();
                }
                
                // 添加全屏样式
                section.classList.add('is-fullscreen');
                
                this.data.isFullscreen = true;
                if (btn) btn.innerHTML = '<i class="fas fa-compress mr-1"></i>退出全屏';
            } else {
                // 退出全屏
                if (document.fullscreenElement || document.webkitFullscreenElement || document.msFullscreenElement) {
                    if (document.exitFullscreen) {
                        await document.exitFullscreen();
                    } else if (document.webkitExitFullscreen) {
                        await document.webkitExitFullscreen();
                    } else if (document.msExitFullscreen) {
                        await document.msExitFullscreen();
                    }
                }
                
                section.classList.remove('is-fullscreen');
                
                // 清除内联样式
                const editorContainer = document.getElementById('org-editor-container');
                if (editorContainer) {
                    editorContainer.style.maxHeight = '';
                }
                
                this.data.isFullscreen = false;
                if (btn) btn.innerHTML = '<i class="fas fa-expand mr-1"></i>全屏';
            }
        } catch (err) {
            console.error('全屏操作失败:', err);
            // 如果API失败，至少切换CSS类
            if (!this.data.isFullscreen) {
                section.classList.add('is-fullscreen');
                this.data.isFullscreen = true;
                if (btn) btn.innerHTML = '<i class="fas fa-compress mr-1"></i>退出全屏';
            } else {
                section.classList.remove('is-fullscreen');
                this.data.isFullscreen = false;
                if (btn) btn.innerHTML = '<i class="fas fa-expand mr-1"></i>全屏';
            }
        }
    },

    // ========== 下钻功能 ==========
    
    drillDown(type) {
        let data = [], title = '', headers = [];
        const emps = this.data.filteredEmployees;
        
        // 职级权重映射（用于排序）
        const levelWeights = {
            'G6': 110, 'M6': 105,
            'G5': 100, 'M5': 95, 'T10': 90,
            'G4': 85, 'M4': 80, 'T9': 75,
            'G3': 70, 'M3': 65, 'T8': 60,
            'G2': 55, 'M2': 50, 'T7': 45,
            'G1': 40, 'M1': 35, 'T6': 30,
            'T5': 25, 'T4': 20, 'T3': 15, 'T2': 10, 'T1': 5
        };
        const getLevelWeight = (level) => levelWeights[level] || 0;
        
        switch(type) {
            case 'total':
                title = '在册人员明细';
                headers = ['工号', '姓名', '部门', '职级', '职类', '年龄', '性别', '入本公司时间'];
                // 排序：职级第一，部门第二
                const sortedTotalEmps = [...emps].sort((a, b) => {
                    const levelDiff = getLevelWeight(b.jobLevel) - getLevelWeight(a.jobLevel);
                    if (levelDiff !== 0) return levelDiff;
                    return (a.fullOrgPath || '').localeCompare(b.fullOrgPath || '');
                });
                data = sortedTotalEmps.map(e => [
                    e.id, e.name, e.fullOrgPath, e.jobLevel, e.jobFamilyL2 || e.jobFamily || '-', 
                    e.age || '-', e.gender, this.formatDate(e.entryDate)
                ]);
                break;
            case 'span':
                title = '管理者明细';
                headers = ['工号', '姓名', '部门', '职级', '直接下属', '总下属数'];
                
                // 职级权重映射（用于排序）
                const spanLevelWeights = {
                    'G6': 110, 'M6': 105,
                    'G5': 100, 'M5': 95, 'T10': 90,
                    'G4': 85, 'M4': 80, 'T9': 75,
                    'G3': 70, 'M3': 65, 'T8': 60,
                    'G2': 55, 'M2': 50, 'T7': 45,
                    'G1': 40, 'M1': 35, 'T6': 30,
                    'T5': 25, 'T4': 20, 'T3': 15, 'T2': 10, 'T1': 5
                };
                const getSpanLevelWeight = (level) => spanLevelWeights[level] || 0;
                
                // 步骤1：在全量数据中统计每个人的直接下属数
                const allEmps = this.data.employees;
                const allManagerDirectCounts = {};
                for (const emp of allEmps) {
                    if (emp.managerName) {
                        const mgrName = String(emp.managerName).trim();
                        allManagerDirectCounts[mgrName] = (allManagerDirectCounts[mgrName] || 0) + 1;
                    }
                }
                
                // 步骤2：在筛选范围内找出是管理者的人（在全量数据中有下属）
                const managersInScope = [];
                for (const emp of emps) {
                    const count = allManagerDirectCounts[emp.name] || 0;
                    if (count > 0) {
                        managersInScope.push({ ...emp, _directCount: count });
                    }
                }
                
                // 步骤3：递归计算每个管理者的总下属数（在全量数据中递归）
                const getTotalSubordinates = (mgrName, visited = new Set()) => {
                    let total = 0;
                    
                    // 避免循环
                    if (visited.has(mgrName)) return 0;
                    visited.add(mgrName);
                    
                    // 在全量数据中找直接下属
                    for (const emp of allEmps) {
                        if (emp.managerName && String(emp.managerName).trim() === mgrName) {
                            total += 1; // 直接下属
                            // 递归加该下属的下属
                            total += getTotalSubordinates(emp.name, visited);
                        }
                    }
                    return total;
                };
                
                // 步骤4：计算总下属数并组装数据
                const managers = managersInScope.map(mgr => {
                    const totalCount = getTotalSubordinates(mgr.name);
                    return { ...mgr, _totalCount: totalCount };
                });
                
                // 排序：职级第一排序，部门第二排序
                managers.sort((a, b) => {
                    const levelDiff = getSpanLevelWeight(b.jobLevel) - getSpanLevelWeight(a.jobLevel);
                    if (levelDiff !== 0) return levelDiff;
                    return (a.fullOrgPath || '').localeCompare(b.fullOrgPath || '');
                });
                
                data = managers.map(mgr => {
                    return [mgr.id, mgr.name, mgr.fullOrgPath || '-', mgr.jobLevel || '-', mgr._directCount, mgr._totalCount];
                });
                
                // 如果没有找到管理者数据，显示提示
                if (data.length === 0) {
                    headers = ['提示'];
                    data = [['当前筛选条件下没有管理者数据']];
                }
                break;
            case 'dept':
                title = '部门人员明细';
                headers = ['部门', '人数'];
                const depts = {};
                for (const e of emps) {
                    const dept = e.fullOrgPath?.split('/')[1] || '未分配';
                    depts[dept] = (depts[dept] || 0) + 1;
                }
                data = Object.entries(depts).map(([d, c]) => [d, c]);
                break;
            case 'level':
                title = '职级人员明细';
                headers = ['职级', '人数', '占比'];
                const levels = {};
                for (const e of emps) {
                    const v = e.jobLevel || '未设置';
                    levels[v] = (levels[v] || 0) + 1;
                }
                const total = emps.length;
                data = Object.entries(levels).map(([l, c]) => [l, c, ((c/total)*100).toFixed(1) + '%']);
                break;
            case 'age':
            case 'ageDist':
                title = '年龄明细';
                headers = ['工号', '姓名', '部门', '职级', '岗位', '年龄', '性别'];
                // 排序：职级第一，部门第二
                const sortedAgeEmps = emps.filter(e => e.age).sort((a, b) => {
                    const levelDiff = getLevelWeight(b.jobLevel) - getLevelWeight(a.jobLevel);
                    if (levelDiff !== 0) return levelDiff;
                    return (a.fullOrgPath || '').localeCompare(b.fullOrgPath || '');
                });
                data = sortedAgeEmps.map(e => [e.id, e.name, e.fullOrgPath || '-', e.jobLevel || '-', e.title || '-', e.age, e.gender || '-']);
                break;
            case 'gender':
                title = '性别明细';
                headers = ['工号', '姓名', '部门', '职级', '岗位', '性别', '年龄'];
                // 排序：职级第一，部门第二
                const sortedGenderEmps = emps.filter(e => e.gender).sort((a, b) => {
                    const levelDiff = getLevelWeight(b.jobLevel) - getLevelWeight(a.jobLevel);
                    if (levelDiff !== 0) return levelDiff;
                    return (a.fullOrgPath || '').localeCompare(b.fullOrgPath || '');
                });
                data = sortedGenderEmps.map(e => [e.id, e.name, e.fullOrgPath || '-', e.jobLevel || '-', e.title || '-', e.gender, e.age || '-']);
                break;
            case 'anniversary':
                title = '入体系周年提醒 - 近7天';
                headers = ['工号', '姓名', '部门', '职级', '岗位', '入体系时间', '第几周年', '还有几天'];
                const anniversaryReminders = this.data.anniversaryReminders || [];

                data = anniversaryReminders.map(e => [
                    e.id, e.name, e.fullOrgPath || '-', e.jobLevel || '-', e.title || '-',
                    e.joinSystemDateStr || '-',
                    e.anniversaryYear + '周年',
                    e.daysUntil === 0 ? '今天!' : e.daysUntil + '天'
                ]);
                if (data.length === 0) {
                    headers = ['提示'];
                    data = [['近7天内没有员工入体系周年']];
                }
                break;
            case 'tenure':
            case 'tenureDist':
                title = '司龄明细';
                headers = ['工号', '姓名', '部门', '职级', '岗位', '司龄', '入本公司时间', '性别'];
                // 排序：职级第一，部门第二
                const sortedTenureEmps = emps.filter(e => e.tenureYears !== null).sort((a, b) => {
                    const levelDiff = getLevelWeight(b.jobLevel) - getLevelWeight(a.jobLevel);
                    if (levelDiff !== 0) return levelDiff;
                    return (a.fullOrgPath || '').localeCompare(b.fullOrgPath || '');
                });
                data = sortedTenureEmps.map(e => [
                    e.id, e.name, e.fullOrgPath || '-', e.jobLevel || '-', e.title || '-',
                    e.tenureYears.toFixed(1) + '年',
                    this.formatDate(e.entryDate), 
                    e.gender || '-'
                ]);
                break;
        }
        
        this.data.currentDrillData = data;
        this.data.currentDrillTitle = title;
        
        document.getElementById('drill-title').textContent = title;
        document.getElementById('drill-total').textContent = `共 ${data.length} 条记录`;
        document.getElementById('drill-table-header').innerHTML = headers.map(h => 
            `<th class="px-3 py-2 text-left text-xs font-medium text-gray-500 uppercase">${h}</th>`
        ).join('');
        document.getElementById('drill-table-body').innerHTML = data.map(row => 
            `<tr class="border-b hover:bg-gray-50">${row.map(c => `<td class="px-3 py-2 text-sm">${c}</td>`).join('')}</tr>`
        ).join('');
        
        document.getElementById('drill-down-modal').classList.add('active');
    },

    closeDrillDown() {
        document.getElementById('drill-down-modal').classList.remove('active');
    },

    // 图表放大查看
    expandChart(chartType) {
        const modal = document.getElementById('chart-expand-modal');
        const titleEl = document.getElementById('chart-expand-title');
        const canvas = document.getElementById('chart-expand-canvas');
        
        // 获取原图表配置
        let originalChart, newType, newOptions;
        
        if (chartType === 'dept') {
            originalChart = this.data.charts.dept;
            titleEl.textContent = '部门分布（放大视图）';
        } else if (chartType === 'level') {
            originalChart = this.data.charts.level;
            titleEl.textContent = '职级分布（放大视图）';
        } else {
            return;
        }
        
        if (!originalChart) return;
        
        // 显示弹窗
        modal.classList.remove('hidden');
        modal.classList.add('flex');
        
        // 销毁旧的放大图表
        if (this.data.charts.expand) {
            this.data.charts.expand.destroy();
        }
        
        // 创建放大的图表
        const ctx = canvas.getContext('2d');
        
        // 调整canvas大小
        const container = canvas.parentElement;
        canvas.width = container.clientWidth;
        canvas.height = container.clientHeight;
        
        // 复制原图表配置并调整
        const config = {
            type: originalChart.config.type,
            data: JSON.parse(JSON.stringify(originalChart.config.data)),
            options: {
                ...originalChart.config.options,
                responsive: true,
                maintainAspectRatio: false,
                plugins: {
                    ...originalChart.config.options.plugins,
                    legend: {
                        display: true,
                        position: 'right',
                        labels: {
                            boxWidth: 15,
                            padding: 10,
                            font: { size: 12 }
                        }
                    }
                },
                scales: chartType === 'dept' ? {
                    x: {
                        ticks: {
                            autoSkip: false,
                            maxRotation: 45,
                            minRotation: 0,
                            font: { size: 11 }
                        }
                    },
                    y: {
                        ticks: { font: { size: 11 } }
                    }
                } : {}
            }
        };
        
        this.data.charts.expand = new Chart(ctx, config);
    },

    closeExpandChart() {
        const modal = document.getElementById('chart-expand-modal');
        modal.classList.add('hidden');
        modal.classList.remove('flex');
        if (this.data.charts.expand) {
            this.data.charts.expand.destroy();
            this.data.charts.expand = null;
        }
    },

    exportDrillData() {
        const ws = XLSX.utils.aoa_to_sheet([this.data.currentDrillTitle, [], ...this.data.currentDrillData]);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, '明细数据');
        XLSX.writeFile(wb, `${this.data.currentDrillTitle}.xlsx`);
    },

    // ========== 导出 & 重置 ==========
    
    exportData() {
        const orgData = this.data.orgNodes.map(n => ({ 
            组织路径: n.path, 名称: n.name, 层级: n.levelName,
            直接人数: n.directCount, 总人数: n.totalCount,
            负责人工号: n.managerId || '', 负责人姓名: n.managerName || ''
        }));
        
        const empData = this.data.employees.map(e => ({
            工号: e.id, 姓名: e.name, 部门路径: e.fullOrgPath,
            岗位: e.title, 职级: e.jobLevel, 职类: e.jobFamilyL2 || e.jobFamily || '',
            工作地: e.location, 汇报人: e.managerId, 员工类型: e.empType,
            年龄: e.age, 性别: e.gender, 司龄: e.tenureYears !== null ? e.tenureYears.toFixed(1) : ''
        }));
        
        const orgWs = XLSX.utils.json_to_sheet(orgData);
        const empWs = XLSX.utils.json_to_sheet(empData);
        
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, orgWs, '组织架构');
        XLSX.utils.book_append_sheet(wb, empWs, '花名册');
        XLSX.writeFile(wb, '组织架构分析数据.xlsx');
    },

    resetFilters() {
        this.data.filters = { 
            orgNodes: new Set(), empTypes: new Set(), 
            jobLevels: new Set(), jobFamilies: new Set(), 
            locations: new Set(), search: '' 
        };
        const searchInput = document.getElementById('filter-search');
        if (searchInput) searchInput.value = '';
        this.applyFilters();
    },

    resetData() {
        if (confirm('确定清空所有数据？')) {
            this.data = { 
                orgNodes: [], employees: [], filteredEmployees: [], 
                issues: [], expandedNodes: new Set(), filterTreeExpanded: new Set(),
                filters: { orgNodes: new Set(), empTypes: new Set(), jobLevels: new Set(), jobFamilies: new Set(), locations: new Set(), search: '' }, 
                charts: {}, currentDrillData: [], currentDrillTitle: '',
                isFullscreen: false, orgViewMode: 'tree'
            };
            this.showWelcomePage();
            const headerActions = document.getElementById('header-actions');
            if (headerActions) headerActions.style.display = 'none';
        }
    }
};

document.addEventListener('DOMContentLoaded', () => app.init());
