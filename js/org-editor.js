// 组织架构编辑器 - 支持拖拽、批量操作

const OrgEditor = {
    data: {
        employees: [],
        orgNodes: [],
        selectedCards: new Set(),
        isDragging: false,
        dragSource: null,
        isBatchMode: false,
        contextMenuTarget: null,
        viewMode: 'card',
        groupBy: 'org',
        zoom: 1,
        expandedGroups: new Set(),
        showReportingLine: false,
        isFieldPanelOpen: false,
        // 只显示管理者筛选
        showManagersOnly: false,
        // 转至模式 - 横向平铺显示部门
        isHorizontalMode: false,
        // 转至模式下最大显示部门层级（2-4级）
        maxDisplayLevel: 3,
        // 卡片显示字段配置 - 默认显示基本信息和管理幅度
        cardFields: {
            jobLevel: true,    // 职级
            title: true,       // 岗位
            empType: true,     // 员工类型
            gender: false,     // 性别
            age: false,        // 年龄
            tenure: false,     // 司龄
            directSpan: true,  // 直接下级
            totalSpan: true    // 总管理幅度
        }
    },

    // 辅助函数：将弹窗添加到正确的位置（全屏模式下添加到全屏元素内部）
    appendDialog(dialog) {
        const fullscreenElement = document.fullscreenElement || document.webkitFullscreenElement || document.msFullscreenElement;
        if (fullscreenElement) {
            fullscreenElement.appendChild(dialog);
        } else {
            document.body.appendChild(dialog);
        }
    },

    init(employees, orgNodes) {
        this.data.employees = employees;
        this.data.orgNodes = orgNodes;
        
        // 初始化完成
        
        // 默认展开所有分组
        orgNodes.forEach(n => this.data.expandedGroups.add(n.id));
        this.render();
        this.bindEvents();
    },

    render() {
        const container = document.getElementById('org-editor-container');
        if (!container) return;

        // 转至模式优先
        if (this.data.isHorizontalMode) {
            this.renderHorizontal(container);
        } else if (this.data.groupBy === 'org') {
            this.renderByOrg(container);
        } else if (this.data.groupBy === 'manager') {
            this.renderByManager(container);
        }
    },

    // 转至模式 - 事业部横向一排，各自内部嵌套二级部门
    // 事业部(level 1)横向排列，二级部门(level 2)在事业部内部横向排列
    renderHorizontal(container) {
        let filteredEmps = app.data.filteredEmployees || app.data.employees || [];
        
        if (this.data.showManagersOnly) {
            filteredEmps = filteredEmps.filter(emp => this.isManager(emp, filteredEmps));
        }
        
        const maxLevel = this.data.maxDisplayLevel || 3;
        // 获取一级部门（板块）
        const rootNodes = this.data.orgNodes.filter(n => !n.parentId);
        
        let html = '<div class="org-editor">';
        html += this.renderToolbar();
        html += `<div class="hz-wrap-view">`;
        
        for (const root of rootNodes) {
            if (root.level >= maxLevel) continue;
            
            // 获取事业部（level 1）
            const businessUnits = (root.children || []).filter(n => n.level === 1);
            if (businessUnits.length === 0) continue;
            
            html += `<div class="hz-section">`;
            html += `<div class="hz-root-name">${root.name}</div>`;
            
            // 事业部横向一排
            html += `<div class="hz-bu-row">`;
            
            for (const bu of businessUnits) {
                const buEmps = filteredEmps.filter(e => e.orgNodeId === bu.id);
                // 获取二级部门（level 2）
                const level2Depts = maxLevel > 2 ? (bu.children || []).filter(n => n.level === 2) : [];
                
                html += `<div class="hz-bu-cell">`;
                
                // 事业部标题 - 卡片样式
                html += `<div class="hz-bu-header-card">`;
                html += `<span class="hz-bu-header-name">${bu.name}</span>`;
                html += `<span class="hz-bu-header-count">${buEmps.length}人</span>`;
                html += `</div>`;
                
                // 事业部人员区（纵向）
                if (buEmps.length > 0) {
                    html += `<div class="hz-bu-emps">`;
                    for (const emp of this.sortEmpsByLevel(buEmps)) {
                        html += this.renderEmployeeCard(emp);
                    }
                    html += `</div>`;
                }
                
                // 二级部门区（在事业部内部横向排列）
                if (level2Depts.length > 0) {
                    html += `<div class="hz-dept2-row">`;
                    
                    for (const dept2 of level2Depts) {
                        const dept2Emps = filteredEmps.filter(e => e.orgNodeId === dept2.id);
                        const level3Depts = maxLevel > 3 ? (dept2.children || []).filter(n => n.level === 3) : [];
                        
                        if (dept2Emps.length === 0 && level3Depts.length === 0) continue;
                        
                        html += `<div class="hz-dept2-cell">`;
                        html += `<div class="hz-dept2-header-card">`;
                        html += `<span class="hz-dept2-header-name">${dept2.name}</span>`;
                        html += `<span class="hz-dept2-header-count">${dept2Emps.length}人</span>`;
                        html += `</div>`;
                        
                        // 二级部门人员区（纵向）
                        if (dept2Emps.length > 0) {
                            html += `<div class="hz-dept2-emps">`;
                            for (const emp of this.sortEmpsByLevel(dept2Emps)) {
                                html += this.renderEmployeeCard(emp);
                            }
                            html += `</div>`;
                        }
                        
                        // 三级部门区（在二级内部横向排列）
                        if (level3Depts.length > 0) {
                            html += `<div class="hz-dept3-row">`;
                            
                            for (const dept3 of level3Depts) {
                                const dept3Emps = filteredEmps.filter(e => e.orgNodeId === dept3.id);
                                if (dept3Emps.length === 0) continue;
                                
                                html += `<div class="hz-dept3-cell">`;
                                html += `<div class="hz-dept3-header-card">`;
                                html += `<span class="hz-dept3-header-name">${dept3.name}</span>`;
                                html += `<span class="hz-dept3-header-count">${dept3Emps.length}人</span>`;
                                html += `</div>`;
                                html += `<div class="hz-dept3-emps">`;
                                for (const emp of this.sortEmpsByLevel(dept3Emps)) {
                                    html += this.renderEmployeeCard(emp);
                                }
                                html += `</div>`;
                                html += `</div>`;
                            }
                            
                            html += `</div>`;
                        }
                        
                        html += `</div>`; // .hz-dept2-cell
                    }
                    
                    html += `</div>`; // .hz-dept2-row
                }
                
                html += `</div>`; // .hz-bu-cell
            }
            
            html += `</div>`; // .hz-bu-row
            html += `</div>`; // .hz-section
        }
        
        html += '</div></div>';
        container.innerHTML = html;
    },

    // 按职级排序
    sortEmpsByLevel(emps) {
        return emps.sort((a, b) => {
            return this.getLevelWeight(b.jobLevel) - this.getLevelWeight(a.jobLevel);
        });
    },

    // 获取子部门总人数
    getSubDeptCount(node, allEmps) {
        let count = 0;
        if (node.children) {
            for (const child of node.children) {
                count += allEmps.filter(e => e.orgNodeId === child.id).length;
                count += this.getSubDeptCount(child, allEmps);
            }
        }
        return count;
    },

    // 按层级分组部门
    groupDeptsByLevel(emps) {
        const groups = { 0: [], 1: [], 2: [], 3: [], 4: [] };
        
        for (const node of this.data.orgNodes) {
            // 只包含有员工的部门
            const hasEmps = emps.some(e => e.orgNodeId === node.id || this.isInNode(e.orgNodeId, node));
            if (hasEmps) {
                const level = node.level || 0;
                if (!groups[level]) groups[level] = [];
                groups[level].push(node);
            }
        }
        
        return groups;
    },

    // 判断员工是否在某节点下
    isInNode(nodeId, parentNode) {
        if (nodeId === parentNode.id) return true;
        // 检查是否是子部门
        const checkChildren = (node, targetId) => {
            if (node.children) {
                for (const child of node.children) {
                    if (child.id === targetId) return true;
                    if (checkChildren(child, targetId)) return true;
                }
            }
            return false;
        };
        return checkChildren(parentNode, nodeId);
    },

    // 获取层级名称
    getLevelName(level) {
        const names = ['板块', '事业部', '二级部门', '三级部门', '四级部门'];
        return names[level] || '部门';
    },

    // 按部门分组渲染 - 树形层级展示
    renderByOrg(container) {
        let filteredEmps = app.data.filteredEmployees;
        
        // 如果只显示管理者，过滤掉非管理者
        if (this.data.showManagersOnly) {
            filteredEmps = filteredEmps.filter(emp => this.isManager(emp, filteredEmps));
        }
        
        // 构建部门树结构
        const rootNodes = this.data.orgNodes.filter(n => !n.parentId);
        
        let html = '<div class="org-editor">';
        html += this.renderToolbar();
        html += '<div class="org-tree-view">';
        
        // 递归渲染部门树
        for (const root of rootNodes) {
            html += this.renderOrgNodeRecursive(root, filteredEmps, 0);
        }
        
        html += '</div></div>';
        container.innerHTML = html;
    },

    // 判断是否是管理者（有下属）
    isManager(emp, emps) {
        const empNameLower = emp.name ? emp.name.toLowerCase() : '';
        return emps.some(e => {
            const idMatch = e.managerId && e.managerId === emp.id;
            const nameMatch = e.managerName && e.managerName.toLowerCase() === empNameLower;
            return idMatch || nameMatch;
        });
    },

    // 职级排序权重
    getLevelWeight(level) {
        const levelMap = {
            'M5': 100, 'M4': 95, 'M3': 90, 'M2': 85, 'M1': 80,
            'T10': 100, 'T9': 95, 'T8': 90, 'T7': 85, 'T6': 80, 'T5': 75, 'T4': 70, 'T3': 65, 'T2': 60, 'T1': 55,
            'P10': 100, 'P9': 95, 'P8': 90, 'P7': 85, 'P6': 80, 'P5': 75, 'P4': 70, 'P3': 65, 'P2': 60, 'P1': 55
        };
        return levelMap[level] || 0;
    },

    // 获取职级分布简讯 - 显示所有职级，数字带颜色
    getLevelDistribution(emps) {
        const counts = {};
        for (const emp of emps) {
            const level = emp.jobLevel;
            if (level) {
                counts[level] = (counts[level] || 0) + 1;
            }
        }
        
        // 按职级权重排序
        const sortedLevels = Object.keys(counts).sort((a, b) => {
            return this.getLevelWeight(b) - this.getLevelWeight(a);
        });
        
        // 显示所有职级，数字带颜色
        const parts = sortedLevels.map(level => {
            const color = this.getLevelColor(level);
            return `<span class="level-tag">${level}:<span class="level-num" style="color:${color};font-weight:700">${counts[level]}</span></span>`;
        });
        
        return parts.join(' ');
    },

    // 获取正式员工管理幅度
    getFormalSubordinateCount(managerId) {
        return this.data.employees.filter(e => 
            e.managerId === managerId && e.empType === '正式'
        ).length;
    },

    // 递归检查节点是否有员工（包括子部门）
    nodeHasEmployees(node, allEmps) {
        // 当前部门是否有员工
        const hasDirectEmps = allEmps.some(e => e.orgNodeId === node.id);
        if (hasDirectEmps) return true;
        
        // 子部门是否有员工
        if (node.children && node.children.length > 0) {
            for (const child of node.children) {
                if (this.nodeHasEmployees(child, allEmps)) {
                    return true;
                }
            }
        }
        
        return false;
    },

    // 递归渲染部门节点及其子部门
    renderOrgNodeRecursive(node, allEmps, depth) {
        let nodeEmps = allEmps.filter(e => e.orgNodeId === node.id);
        const hasChildren = node.children && node.children.length > 0;
        const isExpanded = this.data.expandedGroups.has(node.id);
        
        // 计算该节点下所有人员（包括子部门）
        const totalCount = this.getTotalCountInNode(node, allEmps);
        
        // 如果当前部门及其子部门都没有员工，不渲染
        if (nodeEmps.length === 0 && totalCount === 0) {
            return '';
        }
        
        // 按职级排序（高到低）
        nodeEmps = nodeEmps.sort((a, b) => {
            const weightA = this.getLevelWeight(a.jobLevel);
            const weightB = this.getLevelWeight(b.jobLevel);
            return weightB - weightA;
        });
        
        let html = `<div class="org-tree-node" style="margin-left: ${depth * 20}px;">`;
        
        // 部门标题栏
        html += `<div class="org-node-header" style="padding-left: ${8 + depth * 4}px;">`;
        html += `<div class="org-node-info">`;
        
        // 展开/收起按钮
        if (hasChildren || nodeEmps.length > 0) {
            html += `<button onclick="OrgEditor.toggleGroup('${node.id}'); event.stopPropagation();" class="expand-btn">`;
            html += `<i class="fas fa-chevron-${isExpanded ? 'down' : 'right'}"></i>`;
            html += `</button>`;
        } else {
            html += `<span class="expand-btn-placeholder"></span>`;
        }
        
        // 部门图标和名称
        const levelColors = ['bg-gray-500', 'bg-blue-500', 'bg-green-500', 'bg-yellow-500', 'bg-purple-500'];
        const levelColor = levelColors[node.level] || 'bg-gray-500';
        
        html += `<div class="dept-badge ${levelColor}">${node.levelName?.charAt(0) || '部'}</div>`;
        html += `<span class="dept-name">${node.name}</span>`;
        
        // 人数统计 - 当前部门人数用蓝色，总人数用灰色括号
        if (nodeEmps.length > 0 || totalCount > 0) {
            html += `<span class="emp-count-box">`;
            html += `<span class="emp-count-direct" title="当前部门人数">${nodeEmps.length}人</span>`;
            if (totalCount > nodeEmps.length) {
                html += `<span class="emp-count-total" title="包含子部门总人数">/ ${totalCount}人</span>`;
            }
            html += `</span>`;
        }
        
        // 职级分布简讯
        if (nodeEmps.length > 0) {
            const levelDist = this.getLevelDistribution(nodeEmps);
            html += `<span class="level-distribution" title="职级分布">${levelDist}</span>`;
        }
        
        // 负责人及管理幅度
        if (node.managerName || node.managerEmployee) {
            const mgr = node.managerEmployee;
            const mgrName = mgr?.name || node.managerName;
            const spanCount = mgr ? this.getFormalSubordinateCount(mgr.id) : 0;
            html += `<span class="dept-manager">`;
            html += `<i class="fas fa-user-tie"></i> ${mgrName}`;
            if (spanCount > 0) {
                html += `<span class="span-badge" title="管理${spanCount}名正式员工">管${spanCount}人</span>`;
            }
            html += `</span>`;
        }
        
        html += `</div>`; // .org-node-info
        
        // 操作按钮
        html += `<div class="org-node-actions">`;
        // 添加人员
        html += `<button onclick="OrgEditor.addEmployee('${node.id}'); event.stopPropagation();" class="btn-icon" title="添加人员"><i class="fas fa-user-plus"></i></button>`;
        // 添加子部门
        html += `<button onclick="OrgEditor.addChildNode('${node.id}'); event.stopPropagation();" class="btn-icon" title="添加子部门"><i class="fas fa-folder-plus"></i></button>`;
        // 重命名
        html += `<button onclick="OrgEditor.renameNode('${node.id}'); event.stopPropagation();" class="btn-icon" title="重命名"><i class="fas fa-edit"></i></button>`;
        // 删除（仅在无子部门时显示）
        if (!hasChildren) {
            html += `<button onclick="OrgEditor.deleteNode('${node.id}'); event.stopPropagation();" class="btn-icon btn-delete" title="删除部门"><i class="fas fa-trash"></i></button>`;
        }
        html += `</div>`;
        
        html += `</div>`; // .org-node-header
        
        // 人员卡片区域（展开时显示）
        if (isExpanded) {
            html += `<div class="org-node-content">`;
            
            // 按汇报关系分组显示
            if (this.data.showReportingLine) {
                html += this.renderByReportingLine(nodeEmps);
            } else {
                // 直接下属人员
                if (nodeEmps.length > 0) {
                    const zoom = this.data.zoom;
                    const minWidth = Math.floor(180 * zoom);
                    const gap = Math.floor(12 * zoom);
                    html += `<div class="employee-grid" style="grid-template-columns:repeat(auto-fill,minmax(${minWidth}px,1fr));gap:${gap}px;">`;
                    for (const emp of nodeEmps) {
                        html += this.renderEmployeeCard(emp);
                    }
                    html += `</div>`;
                }
            }
            
            // 子部门 - 只渲染有员工的分支
            if (hasChildren) {
                for (const child of node.children) {
                    // 递归检查子部门是否有员工
                    if (this.nodeHasEmployees(child, allEmps)) {
                        html += this.renderOrgNodeRecursive(child, allEmps, depth + 1);
                    }
                }
            }
            
            // 空部门提示
            if (nodeEmps.length === 0 && !hasChildren) {
                html += `<div class="empty-dept">暂无人员</div>`;
            }
            
            html += `</div>`;
        }
        
        html += `</div>`;
        return html;
    },

    // 按汇报关系渲染
    renderByReportingLine(emps) {
        // 使用全局员工数据来查找管理者（因为汇报人可能在其他部门）
        const allEmps = app.data.filteredEmployees || emps;
        
        // 找出在当前列表中有下属的人员（在所有员工中查找）
        const managers = [];
        
        for (const emp of emps) {
            // 检查是否有人汇报给这个人（在所有员工中查找）
            const hasSubordinates = allEmps.some(e => {
                const idMatch = e.managerId && e.managerId === emp.id;
                const nameMatch = e.managerName && e.managerName === emp.name;
                return idMatch || nameMatch;
            });
            if (hasSubordinates) {
                managers.push(emp);
            }
        }
        
        // 收集所有已经作为下属被渲染的人（从所有员工中找，避免重复）
        const renderedSubs = new Set();
        for (const mgr of managers) {
            for (const e of allEmps) {
                const idMatch = e.managerId && e.managerId === mgr.id;
                const nameMatch = e.managerName && e.managerName === mgr.name;
                if (idMatch || nameMatch) {
                    renderedSubs.add(e.id);
                }
            }
        }
        
        // 普通员工 = 不是管理者 且 没有被作为下属渲染
        const directEmps = emps.filter(e => {
            const isManager = managers.some(m => m.id === e.id);
            const isSubordinate = renderedSubs.has(e.id);
            return !isManager && !isSubordinate;
        });
        
        // 根据缩放调整样式
        const zoom = this.data.zoom;
        const minWidth = Math.floor(140 * zoom);
        const gap = Math.floor(8 * zoom);
        const paddingLeft = Math.floor(20 * zoom);
        const gridStyle = `grid-template-columns:repeat(auto-fill,minmax(${minWidth}px,1fr));gap:${gap}px;`;
        
        let html = '';
        
        // 渲染管理者及其下属（从所有员工中找下属）
        for (const mgr of managers) {
            const subordinates = allEmps.filter(e => {
                const idMatch = e.managerId && e.managerId === mgr.id;
                const nameMatch = e.managerName && e.managerName === mgr.name;
                return idMatch || nameMatch;
            });
            html += `<div class="reporting-group">`;
            html += `<div class="manager-row">`;
            html += this.renderEmployeeCard(mgr, true);
            html += `<span class="subordinate-count"><i class="fas fa-users"></i> ${subordinates.length}人汇报</span>`;
            html += `</div>`;
            html += `<div class="subordinates" style="${gridStyle};padding-left:${paddingLeft}px;">`;
            for (const sub of subordinates) {
                html += this.renderEmployeeCard(sub);
            }
            html += `</div>`;
            html += `</div>`;
        }
        
        // 渲染普通员工（无下属且不是任何人的下属）
        if (directEmps.length > 0) {
            html += `<div class="direct-employees" style="${gridStyle};">`;
            for (const emp of directEmps) {
                html += this.renderEmployeeCard(emp);
            }
            html += `</div>`;
        }
        
        return html;
    },

    toggleReportingLine() {
        this.data.showReportingLine = !this.data.showReportingLine;
        this.render();
    },

    // 切换只显示管理者
    toggleManagersOnly() {
        this.data.showManagersOnly = !this.data.showManagersOnly;
        this.render();
    },

    // 计算节点下总人数（含子部门）
    getTotalCountInNode(node, allEmps) {
        let count = allEmps.filter(e => e.orgNodeId === node.id).length;
        if (node.children) {
            for (const child of node.children) {
                count += this.getTotalCountInNode(child, allEmps);
            }
        }
        return count;
    },

    // 渲染人员卡片
    renderEmployeeCard(emp, isManager = false) {
        const isSelected = this.data.selectedCards.has(emp.id);
        
        // 职级颜色
        const levelColor = this.getLevelColor(emp.jobLevel);
        const fields = this.data.cardFields;
        
        // 计算管理幅度（大小写不敏感匹配）
        const empNameLower = emp.name ? emp.name.toLowerCase() : '';
        
        // 使用筛选后的员工数据计算管理幅度（联动筛选条件）
        const filteredEmps = app.data.filteredEmployees || this.data.employees;
        
        // 直接下属（在筛选范围内，受员工类型筛选影响）
        const directSubordinates = filteredEmps.filter(e => {
            const idMatch = e.managerId && e.managerId === emp.id;
            const nameMatch = e.managerName && e.managerName.toLowerCase() === empNameLower;
            return idMatch || nameMatch;
        });
        const directCount = directSubordinates.length;
        
        // 递归计算总下属数（在筛选范围内）
        const getTotalSubordinates = (managerName, visited = new Set()) => {
            let total = 0;
            const managerNameLower = managerName ? managerName.toLowerCase() : '';
            if (visited.has(managerNameLower)) return 0;
            visited.add(managerNameLower);
            
            for (const e of filteredEmps) {
                if (e.managerName && e.managerName.toLowerCase() === managerNameLower) {
                    total += 1;
                    total += getTotalSubordinates(e.name, visited);
                }
            }
            return total;
        };
        
        const totalCount = directCount > 0 ? getTotalSubordinates(emp.name) : 0;
        
        // 构建直接下级显示
        let directSpanText = '';
        if (fields.directSpan && directCount > 0) {
            directSpanText = `<span class="card-span" style="color:#059669;font-weight:500;margin-left:4px;font-size:10px;white-space:nowrap;">直${directCount}人</span>`;
        }
        
        // 构建总管理幅度显示
        let totalSpanText = '';
        if (fields.totalSpan && totalCount > 0) {
            totalSpanText = `<span class="card-span" style="color:#047857;font-weight:500;margin-left:4px;font-size:10px;white-space:nowrap;">总${totalCount}人</span>`;
        }
        
        // 构建第二行显示的字段
        let infoParts = [];
        
        if (fields.title && emp.title) {
            infoParts.push(emp.title);
        }
        if (fields.empType && emp.empType) {
            infoParts.push(`<span class="emp-type-tag type-${emp.empType}">${emp.empType}</span>`);
        }
        if (fields.gender && emp.gender) {
            infoParts.push(emp.gender);
        }
        if (fields.age && emp.age) {
            infoParts.push(`<span style="color:#6b7280">${emp.age}岁</span>`);
        }
        if (fields.tenure && emp.tenureYears !== null) {
            infoParts.push(`<span style="color:#8b5cf6">${emp.tenureYears.toFixed(1)}年</span>`);
        }
        
        // 如果没有选择任何额外字段，默认显示岗位或员工类型
        let secondLine = infoParts.join(' · ');
        if (!secondLine) {
            secondLine = emp.title || emp.empType || '';
        }
        
        // 根据缩放调整样式
        const zoom = this.data.zoom;
        const cardStyle = `font-size:${11 * zoom}px;padding:${8 * zoom}px;border-radius:${6 * zoom}px;`;
        const nameStyle = `font-size:${13 * zoom}px;`;
        const levelStyle = `font-size:${10 * zoom}px;padding:${2 * zoom}px ${4 * zoom}px;border-radius:${3 * zoom}px;`;
        
        // 转义 emp.id 以便在 HTML 属性中安全使用
        const safeEmpId = emp.id.replace(/"/g, '&quot;').replace(/'/g, "&#39;");
        
        return `
            <div class="employee-card ${isSelected ? 'selected' : ''} ${isManager ? 'is-manager' : ''}" 
                 data-emp-id="${safeEmpId}"
                 draggable="true"
                 ondragstart="OrgEditor.handleDragStart(event, '${safeEmpId}')"
                 ondragend="OrgEditor.handleDragEnd(event)"
                 oncontextmenu="OrgEditor.showContextMenu(event, '${safeEmpId}')"
                 style="${cardStyle}">
                
                ${this.data.isBatchMode ? `
                    <div class="card-checkbox" onclick="event.stopPropagation()">
                        <input type="checkbox" ${isSelected ? 'checked' : ''} onchange="OrgEditor.toggleSelect('${safeEmpId}')">
                    </div>
                ` : ''}
                
                <!-- 职级标识条 -->
                <div class="level-bar" style="background: ${levelColor || '#e5e7eb'}"></div>
                
                <div class="card-body">
                    <!-- 第一行：姓名 + 职级（如果开启）+ 管理幅度 -->
                    <div class="card-name-row">
                        <span class="card-name" style="${nameStyle}">${emp.name}</span>
                        ${fields.jobLevel && emp.jobLevel ? `<span class="card-level" style="background:${levelColor};color:white;${levelStyle}">${emp.jobLevel}</span>` : ''}
                        ${directSpanText}
                        ${totalSpanText}
                    </div>
                    
                    <!-- 第二行：自定义字段 -->
                    <div class="card-second-line">
                        ${secondLine}
                    </div>
                </div>
            </div>
        `;
    },

    // 获取职级颜色
    getLevelColor(level) {
        if (!level) return null;
        const colors = {
            'M5': '#ef4444', 'M4': '#f97316', 'M3': '#f59e0b', 'M2': '#84cc16', 'M1': '#22c55e',
            'T10': '#ef4444', 'T9': '#f97316', 'T8': '#f59e0b', 'T7': '#84cc16', 'T6': '#22c55e',
            'T5': '#14b8a6', 'T4': '#06b6d4', 'T3': '#3b82f6', 'T2': '#6366f1', 'T1': '#8b5cf6',
            'P10': '#ef4444', 'P9': '#f97316', 'P8': '#f59e0b', 'P7': '#84cc16', 'P6': '#22c55e'
        };
        return colors[level] || '#6b7280';
    },

    // 获取头像颜色
    getAvatarColor(name) {
        const colors = [
            'linear-gradient(135deg, #667eea 0%, #764ba2 100%)',
            'linear-gradient(135deg, #f093fb 0%, #f5576c 100%)',
            'linear-gradient(135deg, #4facfe 0%, #00f2fe 100%)',
            'linear-gradient(135deg, #43e97b 0%, #38f9d7 100%)',
            'linear-gradient(135deg, #fa709a 0%, #fee140 100%)',
            'linear-gradient(135deg, #30cfd0 0%, #330867 100%)',
            'linear-gradient(135deg, #a8edea 0%, #fed6e3 100%)',
            'linear-gradient(135deg, #ff9a9e 0%, #fecfef 100%)'
        ];
        let hash = 0;
        for (let i = 0; i < name.length; i++) {
            hash = name.charCodeAt(i) + ((hash << 5) - hash);
        }
        return colors[Math.abs(hash) % colors.length];
    },

    // 获取短部门路径
    getShortOrgPath(fullPath) {
        if (!fullPath) return '未分配';
        const parts = fullPath.split('/');
        if (parts.length <= 2) return fullPath;
        return parts.slice(-2).join('/');
    },

    // 渲染工具栏
    renderToolbar() {
        const selectedCount = this.data.selectedCards.size;
        return `
            <div class="org-toolbar">
                <div class="toolbar-left">
                    <button onclick="OrgEditor.toggleBatchMode()" class="btn ${this.data.isBatchMode ? 'active' : ''}">
                        <i class="fas fa-check-square"></i> 批量 ${selectedCount > 0 ? '(' + selectedCount + ')' : ''}
                    </button>
                    ${selectedCount > 0 ? `
                        <button onclick="OrgEditor.batchMove()" class="btn btn-primary">
                            <i class="fas fa-arrows-alt"></i> 移动
                        </button>
                        <button onclick="OrgEditor.clearSelection()" class="btn">
                            <i class="fas fa-times"></i> 清除
                        </button>
                    ` : ''}
                    <button onclick="OrgEditor.toggleReportingLine()" class="btn ${this.data.showReportingLine ? 'active' : ''}" title="显示/隐藏汇报关系">
                        <i class="fas fa-sitemap"></i> 汇报线
                    </button>
                    <button onclick="OrgEditor.toggleManagersOnly()" class="btn ${this.data.showManagersOnly ? 'active' : ''}" title="只显示有下属的管理者">
                        <i class="fas fa-user-tie"></i> 管理者
                    </button>
                    <div class="field-selector">
                        <button onclick="OrgEditor.toggleFieldPanel()" class="btn ${this.hasActiveFields() ? 'active' : ''}">
                            <i class="fas fa-eye"></i> 显示字段
                        </button>
                        <div id="field-panel" class="field-panel" style="display:${this.data.isFieldPanelOpen ? 'block' : 'none'};">
                            ${this.renderFieldOptions()}
                        </div>
                    </div>
                </div>
                <div class="toolbar-right">
                    <div class="zoom-control">
                        <button onclick="OrgEditor.zoomOut()" class="btn btn-sm"><i class="fas fa-minus"></i></button>
                        <span class="zoom-level">${Math.round(this.data.zoom * 100)}%</span>
                        <button onclick="OrgEditor.zoomIn()" class="btn btn-sm"><i class="fas fa-plus"></i></button>
                        <button onclick="OrgEditor.resetZoom()" class="btn btn-sm" title="重置缩放"><i class="fas fa-compress"></i></button>
                    </div>
                    <button onclick="OrgEditor.expandAll()" class="btn"><i class="fas fa-expand-arrows-alt"></i> 展开</button>
                    <button onclick="OrgEditor.collapseAll()" class="btn"><i class="fas fa-compress-arrows-alt"></i> 收起</button>
                </div>
            </div>
        `;
    },

    // 检查是否有额外字段被激活
    hasActiveFields() {
        const fields = this.data.cardFields;
        return fields.gender || fields.age || fields.tenure || fields.directSpan || fields.totalSpan;
    },

    // 渲染字段选项
    renderFieldOptions() {
        const fields = [
            { key: 'jobLevel', label: '职级', checked: this.data.cardFields.jobLevel },
            { key: 'title', label: '岗位', checked: this.data.cardFields.title },
            { key: 'empType', label: '员工类型', checked: this.data.cardFields.empType },
            { key: 'gender', label: '性别', checked: this.data.cardFields.gender },
            { key: 'age', label: '年龄', checked: this.data.cardFields.age },
            { key: 'tenure', label: '司龄', checked: this.data.cardFields.tenure },
            { key: 'directSpan', label: '直接下级', checked: this.data.cardFields.directSpan },
            { key: 'totalSpan', label: '总管理幅度', checked: this.data.cardFields.totalSpan }
        ];
        
        return `
            <div class="field-options">
                ${fields.map(f => `
                    <label class="field-option">
                        <input type="checkbox" ${f.checked ? 'checked' : ''} onclick="event.stopPropagation();" onchange="OrgEditor.toggleField('${f.key}')">
                        <span>${f.label}</span>
                    </label>
                `).join('')}
            </div>
        `;
    },

    toggleFieldPanel() {
        this.data.isFieldPanelOpen = !this.data.isFieldPanelOpen;
        const panel = document.getElementById('field-panel');
        if (panel) {
            panel.style.display = this.data.isFieldPanelOpen ? 'block' : 'none';
        }
    },

    toggleField(fieldKey) {
        this.data.cardFields[fieldKey] = !this.data.cardFields[fieldKey];
        this.data.isFieldPanelOpen = true;
        setTimeout(() => {
            this.render();
            const panel = document.getElementById('field-panel');
            if (panel) panel.style.display = 'block';
        }, 0);
    },

    // 按汇报人分组
    renderByManager(container) {
        let filteredEmps = app.data.filteredEmployees;
        
        // 如果只显示管理者，过滤掉非管理者
        if (this.data.showManagersOnly) {
            filteredEmps = filteredEmps.filter(emp => this.isManager(emp, filteredEmps));
        }
        
        // 按汇报人分组
        const groups = {};
        for (const emp of filteredEmps) {
            const managerId = emp.managerId || '无汇报人';
            if (!groups[managerId]) {
                const manager = this.data.employees.find(e => e.id === managerId);
                groups[managerId] = {
                    name: manager ? `${manager.name} (${manager.jobLevel || ''})` : '无汇报人',
                    employees: [],
                    manager: manager
                };
            }
            groups[managerId].employees.push(emp);
        }

        let html = '<div class="org-editor">';
        html += this.renderToolbar();
        html += '<div class="org-tree-view">';
        
        for (const [managerId, group] of Object.entries(groups)) {
            html += `<div class="org-group">`;
            html += `<div class="group-header">`;
            html += `<span class="group-name"><i class="fas fa-user-tie text-blue-500"></i> ${group.name}</span>`;
            html += `<span class="group-count">${group.employees.length}人</span>`;
            html += `</div>`;
            html += `<div class="group-content">`;
            const zoom = this.data.zoom;
            const minWidth = Math.floor(180 * zoom);
            const gap = Math.floor(12 * zoom);
            html += `<div class="employee-grid" style="grid-template-columns:repeat(auto-fill,minmax(${minWidth}px,1fr));gap:${gap}px;">`;
            for (const emp of group.employees) {
                html += this.renderEmployeeCard(emp);
            }
            html += `</div></div></div>`;
        }
        
        html += '</div></div>';
        container.innerHTML = html;
    },

    // 事件绑定
    bindEvents() {
        document.addEventListener('keydown', (e) => {
            if (e.key === 'Escape') {
                this.clearSelection();
                this.hideContextMenu();
            }
            if ((e.ctrlKey || e.metaKey) && e.key === 'a') {
                e.preventDefault();
                this.selectAll();
            }
        });

        // 卡片点击事件委托
        document.addEventListener('click', (e) => {
            const card = e.target.closest('.employee-card');
            if (card) {
                const empId = card.dataset.empId;
                if (empId) {
                    this.handleCardClickDelegated(e, empId);
                    return;
                }
            }
            if (!e.target.closest('.org-toolbar') && !e.target.closest('.context-menu') && !e.target.closest('.modal-overlay')) {
                this.clearSelection();
            }
            this.hideContextMenu();
        });
        
        // 双击事件委托 - 编辑员工
        document.addEventListener('dblclick', (e) => {
            const card = e.target.closest('.employee-card');
            if (card) {
                const empId = card.dataset.empId;
                if (empId) {
                    e.preventDefault();
                    e.stopPropagation();
                    this.editEmployee(empId);
                }
            }
        });
    },
    
    // 处理卡片点击
    handleCardClickDelegated(event, empId) {
        event.preventDefault();
        event.stopPropagation();
        
        if (this.data.isBatchMode) {
            this.toggleSelect(empId);
            this.render();
        } else {
            if (event.shiftKey && this.data.selectedCards.size > 0) {
                this.rangeSelect(empId);
                this.render();
            } else if (event.ctrlKey || event.metaKey) {
                this.toggleSelect(empId);
                this.render();
            } else {
                // 普通点击 - 显示详情
                this.showEmployeeDetail(empId);
            }
        }
    },

    // 卡片点击（HTML 行内调用）
    handleCardClick(event, empId) {
        // 转发到委托处理函数
        this.handleCardClickDelegated(event, empId);
    },

    toggleSelect(empId) {
        if (this.data.selectedCards.has(empId)) {
            this.data.selectedCards.delete(empId);
        } else {
            this.data.selectedCards.add(empId);
        }
        this.render();
    },

    rangeSelect(endEmpId) {
        const allEmps = app.data.filteredEmployees;
        const selectedArray = Array.from(this.data.selectedCards);
        const lastSelected = selectedArray[selectedArray.length - 1];
        
        const lastIndex = allEmps.findIndex(e => e.id === lastSelected);
        const endIndex = allEmps.findIndex(e => e.id === endEmpId);
        
        const start = Math.min(lastIndex, endIndex);
        const end = Math.max(lastIndex, endIndex);
        
        for (let i = start; i <= end; i++) {
            this.data.selectedCards.add(allEmps[i].id);
        }
    },

    clearSelection() {
        this.data.selectedCards.clear();
        this.render();
    },

    selectAll() {
        app.data.filteredEmployees.forEach(e => this.data.selectedCards.add(e.id));
        this.render();
    },

    toggleBatchMode() {
        this.data.isBatchMode = !this.data.isBatchMode;
        if (!this.data.isBatchMode) {
            this.clearSelection();
        }
        this.render();
    },

    // 切换转至模式（横向平铺）
    toggleHorizontalMode() {
        this.data.isHorizontalMode = !this.data.isHorizontalMode;
        this.render();
    },

    // 切换显示层级（2-4级）
    toggleDisplayLevel() {
        const levels = [2, 3, 4];
        const currentIndex = levels.indexOf(this.data.maxDisplayLevel);
        const nextIndex = (currentIndex + 1) % levels.length;
        this.data.maxDisplayLevel = levels[nextIndex];
        
        // 更新按钮
        const btn = document.getElementById('level-toggle-btn');
        if (btn) {
            const labels = {2: '显示至2级', 3: '显示至3级', 4: '显示至4级'};
            btn.innerHTML = `<i class="fas fa-layer-group mr-1"></i>${labels[this.data.maxDisplayLevel]}`;
        }
        
        if (this.data.isHorizontalMode) {
            this.render();
        }
    },

    // 展开/收起分组
    toggleGroup(nodeId) {
        if (this.data.expandedGroups.has(nodeId)) {
            this.data.expandedGroups.delete(nodeId);
        } else {
            this.data.expandedGroups.add(nodeId);
        }
        this.render();
    },

    expandAll() {
        this.data.orgNodes.forEach(n => this.data.expandedGroups.add(n.id));
        this.render();
    },

    collapseAll() {
        this.data.expandedGroups.clear();
        this.render();
    },

    // 拖拽
    handleDragStart(event, empId) {
        this.data.isDragging = true;
        this.data.dragSource = empId;
        
        if (!this.data.selectedCards.has(empId)) {
            this.clearSelection();
            this.toggleSelect(empId);
        }
        
        event.dataTransfer.effectAllowed = 'move';
        event.dataTransfer.setData('text/plain', JSON.stringify({
            empIds: Array.from(this.data.selectedCards)
        }));
        
        event.target.classList.add('dragging');
    },

    handleDragEnd(event) {
        this.data.isDragging = false;
        document.querySelectorAll('.employee-card').forEach(card => {
            card.classList.remove('dragging');
        });
        document.querySelectorAll('.org-node-content').forEach(el => {
            el.classList.remove('drag-over');
        });
    },

    // 右键菜单
    showContextMenu(event, empId) {
        event.preventDefault();
        this.data.contextMenuTarget = empId;
        
        if (!this.data.selectedCards.has(empId)) {
            this.clearSelection();
            this.toggleSelect(empId);
        }
        
        // 移除旧菜单
        this.hideContextMenu();
        
        const menu = document.createElement('div');
        menu.className = 'context-menu';
        menu.style.cssText = `position:fixed;left:${event.clientX}px;top:${event.clientY}px;z-index:10001;`;
        menu.innerHTML = `
            <div class="menu-item" onclick="OrgEditor.editEmployee('${empId}')">
                <i class="fas fa-edit"></i> 编辑信息
            </div>
            <div class="menu-item" onclick="OrgEditor.changeOrg('${empId}')">
                <i class="fas fa-building"></i> 调整部门
            </div>
            <div class="menu-item" onclick="OrgEditor.changeManager('${empId}')">
                <i class="fas fa-user-tie"></i> 调整汇报人
            </div>
            <div class="menu-divider"></div>
            <div class="menu-item" onclick="OrgEditor.showEmployeeDetail('${empId}')">
                <i class="fas fa-info-circle"></i> 查看详情
            </div>
            <div class="menu-item menu-item-danger" onclick="OrgEditor.deleteEmployee('${empId}')">
                <i class="fas fa-trash"></i> 删除人员
            </div>
        `;
        
        this.appendDialog(menu);
        
        const closeMenu = (e) => {
            if (!menu.contains(e.target)) {
                this.hideContextMenu();
            }
        };
        setTimeout(() => document.addEventListener('click', closeMenu), 0);
    },

    hideContextMenu() {
        const menu = document.querySelector('.context-menu');
        if (menu) menu.remove();
    },

    // 批量移动
    batchMove() {
        if (this.data.selectedCards.size === 0) return;
        this.showOrgSelectDialog(Array.from(this.data.selectedCards));
    },

    showOrgSelectDialog(empIds) {
        const options = this.data.orgNodes.map(n => 
            `<option value="${n.id}">${'　'.repeat(n.level)}${n.level > 0 ? '└─ ' : ''}${n.name}</option>`
        ).join('');
        
        const dialog = document.createElement('div');
        dialog.className = 'modal-overlay';
        dialog.innerHTML = `
            <div class="modal-content">
                <h3>移动到部门</h3>
                <p style="color:#666;font-size:13px;margin:8px 0;">已选择 ${empIds.length} 人</p>
                <select id="target-org-select" class="select" style="width:100%;min-height:200px;" size="10">
                    ${options}
                </select>
                <div class="modal-actions">
                    <button onclick="this.closest('.modal-overlay').remove()" class="btn">取消</button>
                    <button onclick="OrgEditor.confirmBatchMove('${empIds.join(',')}', document.getElementById('target-org-select').value)" class="btn btn-primary">确定</button>
                </div>
            </div>
        `;
        this.appendDialog(dialog);
    },

    confirmBatchMove(empIdsStr, targetOrgId) {
        const empIds = empIdsStr.split(',');
        const targetNode = this.data.orgNodes.find(n => n.id === targetOrgId);
        if (!targetNode) return;
        
        for (const empId of empIds) {
            const emp = this.data.employees.find(e => e.id === empId);
            if (emp) {
                emp.orgNodeId = targetOrgId;
                emp.fullOrgPath = targetNode.path;
            }
        }
        
        app.calculateOrgStats();
        app.applyFilters();
        this.clearSelection();
        this.showToast(`已移动 ${empIds.length} 人到 ${targetNode.name}`);
        
        const dialog = document.querySelector('.modal-overlay');
        if (dialog) dialog.remove();
    },

    // 编辑员工
    editEmployee(empId) {
        const emp = this.data.employees.find(e => e.id === empId);
        if (!emp) return;
        
        this.hideContextMenu();
        
        // 计算管理幅度 - 基于全量数据（与明细表保持一致）
        const allEmps = this.data.employees;
        const empNameLower = emp.name ? emp.name.toLowerCase() : '';
        
        // 直接下属（在全量数据中）
        const directSubordinates = allEmps.filter(e => {
            const idMatch = e.managerId && e.managerId === emp.id;
            const nameMatch = e.managerName && e.managerName.toLowerCase() === empNameLower;
            return idMatch || nameMatch;
        });
        const directCount = directSubordinates.length;
        
        // 递归计算总下属数（在全量数据中）
        const getTotalSubordinates = (managerName, visited = new Set()) => {
            let total = 0;
            const managerNameLower = managerName ? managerName.toLowerCase() : '';
            if (visited.has(managerNameLower)) return 0;
            visited.add(managerNameLower);
            
            for (const e of allEmps) {
                if (e.managerName && e.managerName.toLowerCase() === managerNameLower) {
                    total += 1;
                    total += getTotalSubordinates(e.name, visited);
                }
            }
            return total;
        };
        
        const totalCount = directCount > 0 ? getTotalSubordinates(emp.name) : 0;
        
        // 格式化入职日期
        let entryDateStr = '-';
        if (emp.entryDate) {
            const d = new Date(emp.entryDate);
            entryDateStr = `${d.getFullYear()}/${String(d.getMonth()+1).padStart(2,'0')}/${String(d.getDate()).padStart(2,'0')}`;
        }
        
        // 获取所有上级（汇报链）
        const getAllManagers = () => {
            const managers = [];
            let currentMgr = emp.managerName;
            const visited = new Set();
            while (currentMgr && !visited.has(currentMgr)) {
                visited.add(currentMgr);
                managers.push(currentMgr);
                const mgr = this.data.employees.find(e => e.name === currentMgr);
                currentMgr = mgr ? mgr.managerName : null;
            }
            return managers;
        };
        const allManagers = getAllManagers();
        
        const dialog = document.createElement('div');
        dialog.className = 'modal-overlay';
        dialog.innerHTML = `
            <div class="modal-content" style="max-width: 600px; max-height: 80vh; overflow-y: auto;">
                <h3 style="margin-bottom: 20px;">编辑员工信息</h3>
                
                <!-- 基本信息区域 - 可编辑 -->
                <div style="background: #f8fafc; padding: 16px; border-radius: 8px; margin-bottom: 16px;">
                    <h4 style="font-size: 13px; color: #64748b; margin-bottom: 12px; text-transform: uppercase; letter-spacing: 0.5px;">基本信息（可编辑）</h4>
                    <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 12px;">
                        <div class="form-group">
                            <label>工号 <span style="color: #999;">(只读)</span></label>
                            <input type="text" value="${emp.id}" class="input" readonly style="background: #f1f5f9; color: #64748b;">
                        </div>
                        <div class="form-group">
                            <label>姓名</label>
                            <input type="text" id="edit-name" value="${emp.name}" class="input">
                        </div>
                        <div class="form-group">
                            <label>职级</label>
                            <input type="text" id="edit-level" value="${emp.jobLevel || ''}" class="input">
                        </div>
                        <div class="form-group">
                            <label>岗位</label>
                            <input type="text" id="edit-title" value="${emp.title || ''}" class="input">
                        </div>
                        <div class="form-group">
                            <label>员工类型</label>
                            <select id="edit-type" class="select" style="width:100%;">
                                <option value="正式员工" ${emp.empType?.includes('正式') ? 'selected' : ''}>正式员工</option>
                                <option value="试用员工" ${emp.empType?.includes('试用') ? 'selected' : ''}>试用员工</option>
                                <option value="实习生" ${emp.empType === '实习生' ? 'selected' : ''}>实习生</option>
                                <option value="外包" ${emp.empType === '外包' ? 'selected' : ''}>外包</option>
                            </select>
                        </div>
                        <div class="form-group">
                            <label>性别</label>
                            <select id="edit-gender" class="select" style="width:100%;">
                                <option value="">请选择</option>
                                <option value="男" ${emp.gender === '男' ? 'selected' : ''}>男</option>
                                <option value="女" ${emp.gender === '女' ? 'selected' : ''}>女</option>
                            </select>
                        </div>
                        <div class="form-group">
                            <label>年龄</label>
                            <input type="number" id="edit-age" value="${emp.age || ''}" class="input">
                        </div>
                        <div class="form-group">
                            <label>司龄（年）</label>
                            <input type="number" id="edit-tenure" value="${emp.tenureYears || ''}" step="0.1" class="input">
                        </div>
                        <div class="form-group">
                            <label>工作地</label>
                            <input type="text" id="edit-location" value="${emp.location || ''}" class="input">
                        </div>
                        <div class="form-group">
                            <label>部门</label>
                            <input type="text" value="${emp.fullOrgPath || ''}" class="input" readonly style="background: #f1f5f9; color: #64748b;">
                        </div>
                    </div>
                </div>
                
                <!-- 汇报关系区域 -->
                <div style="background: #f0f9ff; padding: 16px; border-radius: 8px; margin-bottom: 16px;">
                    <h4 style="font-size: 13px; color: #0369a1; margin-bottom: 12px; text-transform: uppercase; letter-spacing: 0.5px;">汇报关系</h4>
                    <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 12px;">
                        <div class="form-group">
                            <label>直接汇报人</label>
                            <input type="text" id="edit-manager" value="${emp.managerName || ''}" class="input" placeholder="输入姓名">
                        </div>
                        <div class="form-group">
                            <label>汇报链（所有上级）</label>
                            <input type="text" value="${allManagers.length > 0 ? allManagers.join(' > ') : '无'}" class="input" readonly style="background: #f1f5f9; color: #64748b;">
                        </div>
                    </div>
                </div>
                
                <!-- 管理幅度区域 - 只读（计算得出） -->
                <div style="background: #f0fdf4; padding: 16px; border-radius: 8px; margin-bottom: 16px;">
                    <h4 style="font-size: 13px; color: #15803d; margin-bottom: 12px; text-transform: uppercase; letter-spacing: 0.5px;">管理幅度（自动计算）</h4>
                    <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 12px;">
                        <div class="form-group">
                            <label>直接下级人数</label>
                            <input type="text" value="${directCount}人" class="input" readonly style="background: #f1f5f9; color: #15803d; font-weight: 600;">
                        </div>
                        <div class="form-group">
                            <label>总管理幅度</label>
                            <input type="text" value="${totalCount}人" class="input" readonly style="background: #f1f5f9; color: #15803d; font-weight: 600;">
                        </div>
                    </div>
                </div>
                
                <!-- 其他信息区域 - 只读 -->
                <div style="background: #f3f4f6; padding: 16px; border-radius: 8px; margin-bottom: 16px;">
                    <h4 style="font-size: 13px; color: #4b5563; margin-bottom: 12px; text-transform: uppercase; letter-spacing: 0.5px;">其他信息</h4>
                    <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 12px;">
                        <div class="form-group">
                            <label>入职日期</label>
                            <input type="text" value="${entryDateStr}" class="input" readonly style="background: #e5e7eb; color: #6b7280;">
                        </div>
                        <div class="form-group">
                            <label>职类</label>
                            <input type="text" value="${emp.jobFamily || '-'}" class="input" readonly style="background: #e5e7eb; color: #6b7280;">
                        </div>
                        <div class="form-group">
                            <label>一级职类</label>
                            <input type="text" value="${emp.jobFamilyL1 || '-'}" class="input" readonly style="background: #e5e7eb; color: #6b7280;">
                        </div>
                        <div class="form-group">
                            <label>二级职类</label>
                            <input type="text" value="${emp.jobFamilyL2 || '-'}" class="input" readonly style="background: #e5e7eb; color: #6b7280;">
                        </div>
                    </div>
                </div>
                
                <div class="modal-actions">
                    <button onclick="this.closest('.modal-overlay').remove()" class="btn">取消</button>
                    <button onclick="OrgEditor.saveEmployee('${empId}')" class="btn btn-primary">保存</button>
                </div>
            </div>
        `;
        this.appendDialog(dialog);
    },

    saveEmployee(empId) {
        const emp = this.data.employees.find(e => e.id === empId);
        if (emp) {
            emp.name = document.getElementById('edit-name').value;
            emp.jobLevel = document.getElementById('edit-level').value;
            emp.title = document.getElementById('edit-title').value;
            emp.empType = document.getElementById('edit-type').value;
            emp.gender = document.getElementById('edit-gender').value;
            emp.age = parseInt(document.getElementById('edit-age').value) || null;
            emp.tenureYears = parseFloat(document.getElementById('edit-tenure').value) || null;
            emp.location = document.getElementById('edit-location').value;
            emp.managerName = document.getElementById('edit-manager').value || null;
        }
        
        const dialog = document.querySelector('.modal-overlay');
        if (dialog) dialog.remove();
        
        app.applyFilters();
        this.showToast('保存成功');
    },

    changeOrg(empId) {
        this.hideContextMenu();
        this.showOrgSelectDialog([empId]);
    },

    changeManager(empId) {
        this.hideContextMenu();
        // 实现调整汇报人逻辑
        this.showToast('调整汇报人功能开发中...');
    },

    showEmployeeDetail(empId) {
        this.hideContextMenu();
        const emp = this.data.employees.find(e => e.id === empId);
        if (!emp) return;
        
        const dialog = document.createElement('div');
        dialog.className = 'modal-overlay';
        dialog.innerHTML = `
            <div class="modal-content" style="max-width:500px;">
                <h3>员工详情</h3>
                <div style="display:grid;grid-template-columns:100px 1fr;gap:12px;font-size:14px;margin:16px 0;">
                    <div style="color:#666;">姓名</div><div>${emp.name}</div>
                    <div style="color:#666;">工号</div><div>${emp.id}</div>
                    <div style="color:#666;">职级</div><div>${emp.jobLevel || '-'}</div>
                    <div style="color:#666;">岗位</div><div>${emp.title || '-'}</div>
                    <div style="color:#666;">部门</div><div>${emp.fullOrgPath || '-'}</div>
                    <div style="color:#666;">员工类型</div><div>${emp.empType || '-'}</div>
                    <div style="color:#666;">性别</div><div>${emp.gender || '-'}</div>
                    <div style="color:#666;">年龄</div><div>${emp.age || '-'}</div>
                    <div style="color:#666;">司龄</div><div>${emp.tenureYears ? emp.tenureYears.toFixed(1) + '年' : '-'}</div>
                    <div style="color:#666;">工作地</div><div>${emp.location || '-'}</div>
                </div>
                <div class="modal-actions">
                    <button onclick="this.closest('.modal-overlay').remove()" class="btn btn-primary">关闭</button>
                </div>
            </div>
        `;
        this.appendDialog(dialog);
    },

    // 添加人员
    addEmployee(nodeId) {
        const node = this.data.orgNodes.find(n => n.id === nodeId);
        if (!node) return;
        
        const dialog = document.createElement('div');
        dialog.className = 'modal-overlay';
        dialog.innerHTML = `
            <div class="modal-content" style="max-width: 400px;">
                <div class="modal-header">
                    <h3>添加人员到 ${node.name}</h3>
                    <button class="btn-close" onclick="this.closest('.modal-overlay').remove()">&times;</button>
                </div>
                <div class="modal-body">
                    <div class="form-group">
                        <label>工号</label>
                        <input type="text" id="new-emp-id" class="form-control" placeholder="请输入工号">
                    </div>
                    <div class="form-group">
                        <label>姓名</label>
                        <input type="text" id="new-emp-name" class="form-control" placeholder="请输入姓名">
                    </div>
                    <div class="form-group">
                        <label>职级</label>
                        <select id="new-emp-level" class="form-control">
                            <option value="">请选择</option>
                            <option value="T1">T1</option>
                            <option value="T2">T2</option>
                            <option value="T3">T3</option>
                            <option value="T4">T4</option>
                            <option value="T5">T5</option>
                            <option value="T6">T6</option>
                            <option value="T7">T7</option>
                            <option value="T8">T8</option>
                            <option value="T9">T9</option>
                            <option value="T10">T10</option>
                            <option value="M1">M1</option>
                            <option value="M2">M2</option>
                            <option value="M3">M3</option>
                            <option value="M4">M4</option>
                            <option value="M5">M5</option>
                        </select>
                    </div>
                    <div class="form-group">
                        <label>岗位</label>
                        <input type="text" id="new-emp-title" class="form-control" placeholder="请输入岗位">
                    </div>
                </div>
                <div class="modal-footer">
                    <button class="btn" onclick="this.closest('.modal-overlay').remove()">取消</button>
                    <button class="btn btn-primary" id="btn-save-emp">保存</button>
                </div>
            </div>
        `;
        
        this.appendDialog(dialog);
        
        // 保存按钮事件
        dialog.querySelector('#btn-save-emp').onclick = () => {
            const id = dialog.querySelector('#new-emp-id').value.trim();
            const name = dialog.querySelector('#new-emp-name').value.trim();
            const level = dialog.querySelector('#new-emp-level').value;
            const title = dialog.querySelector('#new-emp-title').value.trim();
            
            if (!id || !name) {
                alert('工号和姓名不能为空');
                return;
            }
            
            // 检查工号是否已存在
            if (this.data.employees.find(e => e.id === id)) {
                alert('该工号已存在');
                return;
            }
            
            // 创建新员工
            const newEmp = {
                id: id,
                name: name,
                jobLevel: level,
                title: title,
                fullOrgPath: node.path,
                orgNodeId: node.id,
                empType: '正式员工',
                managerId: null,
                managerName: null,
                gender: '',
                age: null,
                tenureYears: null,
                entryDate: null
            };
            
            this.data.employees.push(newEmp);
            app.data.filteredEmployees = [...this.data.employees];
            
            // 重新计算部门统计
            app.calculateOrgStats();
            
            this.render();
            app.applyFilters();
            
            dialog.remove();
            this.showToast(`成功添加人员：${name}`);
        };
    },

    // 删除人员
    deleteEmployee(empId) {
        const emp = this.data.employees.find(e => e.id === empId);
        if (!emp) return;
        
        if (!confirm(`确定要删除 ${emp.name} 吗？`)) return;
        
        // 删除该员工
        this.data.employees = this.data.employees.filter(e => e.id !== empId);
        
        // 将该员工的下属改为无汇报人
        this.data.employees.forEach(e => {
            if (e.managerId === empId || e.managerName === emp.name) {
                e.managerId = null;
                e.managerName = null;
            }
        });
        
        app.data.filteredEmployees = [...this.data.employees];
        
        // 重新计算部门统计
        app.calculateOrgStats();
        
        this.render();
        app.applyFilters();
        
        this.showToast(`已删除：${emp.name}`);
    },

    // 添加子部门
    addChildNode(parentNodeId) {
        const parentNode = this.data.orgNodes.find(n => n.id === parentNodeId);
        if (!parentNode) return;
        
        const dialog = document.createElement('div');
        dialog.className = 'modal-overlay';
        dialog.innerHTML = `
            <div class="modal-content" style="max-width: 400px;">
                <div class="modal-header">
                    <h3>在 ${parentNode.name} 下添加子部门</h3>
                    <button class="btn-close" onclick="this.closest('.modal-overlay').remove()">&times;</button>
                </div>
                <div class="modal-body">
                    <div class="form-group">
                        <label>部门名称</label>
                        <input type="text" id="new-node-name" class="form-control" placeholder="请输入部门名称">
                    </div>
                </div>
                <div class="modal-footer">
                    <button class="btn" onclick="this.closest('.modal-overlay').remove()">取消</button>
                    <button class="btn btn-primary" id="btn-save-node">保存</button>
                </div>
            </div>
        `;
        
        this.appendDialog(dialog);
        
        dialog.querySelector('#btn-save-node').onclick = () => {
            const name = dialog.querySelector('#new-node-name').value.trim();
            if (!name) {
                alert('部门名称不能为空');
                return;
            }
            
            // 生成新节点ID
            const newId = parentNode.path + '/' + name;
            
            // 检查是否已存在
            if (this.data.orgNodes.find(n => n.id === newId)) {
                alert('该部门已存在');
                return;
            }
            
            // 创建新节点
            const newNode = {
                id: newId,
                name: name,
                path: newId,
                parentId: parentNode.id,
                level: parentNode.level + 1,
                levelName: ['板块', '事业部', '二级部门', '三级部门', '四级部门'][parentNode.level + 1] || '部门',
                children: [],
                directCount: 0,
                totalCount: 0
            };
            
            this.data.orgNodes.push(newNode);
            parentNode.children = parentNode.children || [];
            parentNode.children.push(newNode);
            
            // 默认展开父节点
            this.data.expandedGroups.add(parentNode.id);
            
            this.render();
            
            dialog.remove();
            this.showToast(`成功添加部门：${name}`);
        };
    },

    // 删除部门
    deleteNode(nodeId) {
        const node = this.data.orgNodes.find(n => n.id === nodeId);
        if (!node) return;
        
        // 检查是否有子部门
        if (node.children && node.children.length > 0) {
            alert('该部门下有子部门，请先删除子部门');
            return;
        }
        
        // 检查是否有人
        const hasEmployees = this.data.employees.some(e => e.orgNodeId === nodeId);
        if (hasEmployees) {
            alert('该部门下还有人员，请先调整人员部门');
            return;
        }
        
        if (!confirm(`确定要删除部门 ${node.name} 吗？`)) return;
        
        // 从父节点的children中移除
        if (node.parentId) {
            const parent = this.data.orgNodes.find(n => n.id === node.parentId);
            if (parent && parent.children) {
                parent.children = parent.children.filter(c => c.id !== nodeId);
            }
        }
        
        // 删除节点
        this.data.orgNodes = this.data.orgNodes.filter(n => n.id !== nodeId);
        
        this.render();
        this.showToast(`已删除部门：${node.name}`);
    },

    // 重命名部门
    renameNode(nodeId) {
        const node = this.data.orgNodes.find(n => n.id === nodeId);
        if (!node) return;
        
        const dialog = document.createElement('div');
        dialog.className = 'modal-overlay';
        dialog.innerHTML = `
            <div class="modal-content" style="max-width: 400px;">
                <div class="modal-header">
                    <h3>重命名部门</h3>
                    <button class="btn-close" onclick="this.closest('.modal-overlay').remove()">&times;</button>
                </div>
                <div class="modal-body">
                    <div class="form-group">
                        <label>部门名称</label>
                        <input type="text" id="rename-node-name" class="form-control" value="${node.name}">
                    </div>
                </div>
                <div class="modal-footer">
                    <button class="btn" onclick="this.closest('.modal-overlay').remove()">取消</button>
                    <button class="btn btn-primary" id="btn-rename-node">保存</button>
                </div>
            </div>
        `;
        
        this.appendDialog(dialog);
        
        dialog.querySelector('#btn-rename-node').onclick = () => {
            const newName = dialog.querySelector('#rename-node-name').value.trim();
            if (!newName) {
                alert('部门名称不能为空');
                return;
            }
            
            if (newName === node.name) {
                dialog.remove();
                return;
            }
            
            // 更新节点名称
            node.name = newName;
            
            // 更新路径中的人员
            this.data.employees.forEach(e => {
                if (e.fullOrgPath && e.fullOrgPath.startsWith(node.path)) {
                    e.fullOrgPath = e.fullOrgPath.replace(node.path, node.parentId + '/' + newName);
                }
                if (e.orgNodeId === node.id) {
                    e.orgNodeId = node.parentId + '/' + newName;
                }
            });
            
            // 更新节点路径（简化处理，实际应该递归更新）
            const oldPath = node.path;
            node.path = node.parentId + '/' + newName;
            node.id = node.path;
            
            this.render();
            
            dialog.remove();
            this.showToast(`已重命名为：${newName}`);
        };
    },

    // 缩放控制 - 图形大小缩放（卡片、字体、间距一起变化）
    zoomIn() {
        this.data.zoom = Math.min(this.data.zoom + 0.15, 1.5);
        this.render();
    },

    zoomOut() {
        this.data.zoom = Math.max(this.data.zoom - 0.15, 0.5);
        this.render();
    },

    resetZoom() {
        this.data.zoom = 1;
        this.render();
    },

    showToast(message) {
        const toast = document.createElement('div');
        toast.className = 'toast';
        toast.textContent = message;
        document.body.appendChild(toast);
        setTimeout(() => toast.remove(), 3000);
    }
};

window.OrgEditor = OrgEditor;
