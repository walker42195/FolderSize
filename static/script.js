// Mappstorleksvisare - JavaScript funktionalitet

class FolderSizeApp {
    constructor() {
        this.currentSort = { column: null, ascending: true };
        this.currentData = [];
        this.scanInterval = null;
        
        this.initializeElements();
        this.bindEvents();
        this.loadDrives();
    }

    initializeElements() {
        // DOM elements
        this.driveSelect = document.getElementById('driveSelect');
        this.customPathBtn = document.getElementById('customPathBtn');
        this.customPath = document.getElementById('customPath');
        this.scanBtn = document.getElementById('scanBtn');
        this.searchBox = document.getElementById('searchBox');
        this.exportCsvBtn = document.getElementById('exportCsvBtn');
        this.exportExcelBtn = document.getElementById('exportExcelBtn');
        this.chartBtn = document.getElementById('chartBtn');
        this.progressContainer = document.getElementById('progressContainer');
        this.progressFill = document.getElementById('progressFill');
        this.progressText = document.getElementById('progressText');
        this.statusText = document.getElementById('statusText');
        this.totalSize = document.getElementById('totalSize');
        this.treeContent = document.getElementById('treeContent');
        
        // Modaler
        this.chartModal = document.getElementById('chartModal');
        this.pathModal = document.getElementById('pathModal');
        this.pathInput = document.getElementById('pathInput');
        this.pathOkBtn = document.getElementById('pathOkBtn');
        this.pathCancelBtn = document.getElementById('pathCancelBtn');
        this.chartImage = document.getElementById('chartImage');
        
        // Kontextmeny
        this.contextMenu = document.getElementById('contextMenu');
        this.openInExplorer = document.getElementById('openInExplorer');
        this.copyPath = document.getElementById('copyPath');
        
        this.currentContextItem = null;
    }

    bindEvents() {
        // Drivval
        this.driveSelect.addEventListener('change', () => {
            this.scanBtn.disabled = !this.driveSelect.value;
        });

        // Anpassad sökväg
        this.customPathBtn.addEventListener('click', () => {
            this.pathModal.style.display = 'block';
        });

        // Skanna knapp
        this.scanBtn.addEventListener('click', () => {
            this.startScan();
        });

        // Sökfunktion
        let searchTimeout;
        this.searchBox.addEventListener('input', () => {
            clearTimeout(searchTimeout);
            searchTimeout = setTimeout(() => {
                this.filterTree();
            }, 300);
        });

        // Export knappar
        this.exportCsvBtn.addEventListener('click', () => {
            this.exportData('csv');
        });

        this.exportExcelBtn.addEventListener('click', () => {
            this.exportData('excel');
        });

        // Diagram knapp
        this.chartBtn.addEventListener('click', () => {
            this.showChart();
        });

        // Modal events
        this.bindModalEvents();

        // Sortering
        this.bindSortEvents();

        // Kontextmeny
        this.bindContextMenuEvents();

        // Klicka utanför för att stänga kontextmeny
        document.addEventListener('click', () => {
            this.contextMenu.style.display = 'none';
        });
    }

    bindModalEvents() {
        // Stäng modaler
        document.querySelectorAll('.close').forEach(closeBtn => {
            closeBtn.addEventListener('click', (e) => {
                e.target.closest('.modal').style.display = 'none';
            });
        });

        // Klicka utanför modal för att stänga
        window.addEventListener('click', (e) => {
            if (e.target.classList.contains('modal')) {
                e.target.style.display = 'none';
            }
        });

        // Path modal
        this.pathOkBtn.addEventListener('click', () => {
            const path = this.pathInput.value.trim();
            if (path) {
                // Lägg till option till select
                const option = new Option(path, path);
                this.driveSelect.add(option);
                this.driveSelect.value = path;
                this.scanBtn.disabled = false;
                this.pathModal.style.display = 'none';
                this.pathInput.value = '';
            }
        });

        this.pathCancelBtn.addEventListener('click', () => {
            this.pathModal.style.display = 'none';
            this.pathInput.value = '';
        });

        // Enter i path input
        this.pathInput.addEventListener('keypress', (e) => {
            if (e.key === 'Enter') {
                this.pathOkBtn.click();
            }
        });
    }

    bindSortEvents() {
        document.querySelectorAll('.tree-header span[data-sort]').forEach(header => {
            header.addEventListener('click', () => {
                this.sortData(header.dataset.sort);
            });
        });
    }

    bindContextMenuEvents() {
        this.openInExplorer.addEventListener('click', () => {
            if (this.currentContextItem) {
                // För webbläsare kan vi bara kopiera sökvägen
                this.copyToClipboard(this.currentContextItem.path);
                this.showMessage('Sökväg kopierad till urklipp!');
            }
            this.contextMenu.style.display = 'none';
        });

        this.copyPath.addEventListener('click', () => {
            if (this.currentContextItem) {
                this.copyToClipboard(this.currentContextItem.path);
                this.showMessage('Sökväg kopierad till urklipp!');
            }
            this.contextMenu.style.display = 'none';
        });
    }

    async loadDrives() {
        try {
            const response = await fetch('/api/drives');
            const drives = await response.json();
            
            this.driveSelect.innerHTML = '<option value="">Välj enhet...</option>';
            drives.forEach(drive => {
                const option = new Option(drive.name, drive.path);
                this.driveSelect.add(option);
            });
        } catch (error) {
            console.error('Kunde inte ladda enheter:', error);
            this.showMessage('Kunde inte ladda enheter', 'error');
        }
    }

    async startScan() {
        const path = this.driveSelect.value;
        if (!path) return;

        try {
            // Starta skanning
            const response = await fetch('/api/scan', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ path: path })
            });

            if (!response.ok) {
                throw new Error('Kunde inte starta skanning');
            }

            // Visa progress
            this.progressContainer.style.display = 'block';
            this.scanBtn.disabled = true;
            this.statusText.textContent = 'Skannar...';

            // Övervaka progress
            this.scanInterval = setInterval(() => {
                this.checkProgress();
            }, 1000);

        } catch (error) {
            console.error('Fel vid skanning:', error);
            this.showMessage('Kunde inte starta skanning', 'error');
        }
    }

    async checkProgress() {
        try {
            const response = await fetch('/api/progress');
            const progress = await response.json();

            this.progressText.textContent = `Skannar: ${progress.current_path || ''}`;

            if (progress.status === 'completed') {
                clearInterval(this.scanInterval);
                this.progressContainer.style.display = 'none';
                this.scanBtn.disabled = false;
                this.loadFolderData();
            } else if (progress.status === 'error') {
                clearInterval(this.scanInterval);
                this.progressContainer.style.display = 'none';
                this.scanBtn.disabled = false;
                this.showMessage('Fel vid skanning: ' + (progress.error || 'Okänt fel'), 'error');
            }
        } catch (error) {
            console.error('Kunde inte kontrollera progress:', error);
        }
    }

    async loadFolderData() {
        const path = this.driveSelect.value;
        try {
            const response = await fetch(`/api/folder/${encodeURIComponent(path)}`);
            const data = await response.json();

            if (data.error) {
                this.showMessage(data.error, 'error');
                return;
            }

            this.currentData = [data];
            this.renderTree([data]);
            this.updateStatus();
            this.enableExportButtons();

        } catch (error) {
            console.error('Kunde inte ladda mappdata:', error);
            this.showMessage('Kunde inte ladda mappdata', 'error');
        }
    }

    renderTree(data, container = this.treeContent, level = 0) {
        if (level === 0) {
            container.innerHTML = '';
        }

        data.forEach(item => {
            const itemDiv = document.createElement('div');
            itemDiv.className = `tree-item ${item.is_warning ? 'warning' : ''}`;
            itemDiv.style.paddingLeft = `${15 + (level * 20)}px`;

            const hasChildren = item.children && item.children.length > 0;
            const canExpand = item.is_folder && (hasChildren || item.lazy_load);

            itemDiv.innerHTML = `
                <div class="item-name">
                    ${canExpand ? `<button class="expand-btn" data-path="${item.path}">▶</button>` : '<span style="width: 16px;"></span>'}
                    <i class="fas ${item.is_folder ? 'fa-folder folder-icon' : 'fa-file file-icon'}"></i>
                    <span>${item.name}</span>
                </div>
                <div class="item-size">${item.size_formatted}</div>
                <div class="item-files">${item.file_count || ''}</div>
                <div class="item-actions">
                    <button class="action-btn" title="Mer info">
                        <i class="fas fa-info-circle"></i>
                    </button>
                </div>
            `;

            // Bind events
            const expandBtn = itemDiv.querySelector('.expand-btn');
            if (expandBtn) {
                expandBtn.addEventListener('click', (e) => {
                    e.stopPropagation();
                    this.toggleExpand(expandBtn, item, itemDiv);
                });
            }

            // Kontextmeny
            itemDiv.addEventListener('contextmenu', (e) => {
                e.preventDefault();
                this.showContextMenu(e, item);
            });

            container.appendChild(itemDiv);

            // Rendera barn om expanderade
            if (hasChildren && item.expanded) {
                this.renderTree(item.children, container, level + 1);
            }
        });
    }

    async toggleExpand(btn, item, itemDiv) {
        if (item.expanded) {
            // Kollapsa
            item.expanded = false;
            btn.textContent = '▶';
            btn.classList.remove('expanded');
            this.removeChildrenFromDOM(itemDiv);
        } else {
            // Expandera
            btn.textContent = '▼';
            btn.classList.add('expanded');
            btn.style.opacity = '0.5';

            try {
                if (item.lazy_load) {
                    // Ladda barn från server
                    const response = await fetch('/api/expand', {
                        method: 'POST',
                        headers: { 'Content-Type': 'application/json' },
                        body: JSON.stringify({ path: item.path })
                    });

                    const data = await response.json();
                    if (data.children) {
                        item.children = data.children;
                        item.lazy_load = false;
                    }
                }

                item.expanded = true;
                this.insertChildrenInDOM(itemDiv, item.children);

            } catch (error) {
                console.error('Kunde inte expandera mapp:', error);
                this.showMessage('Kunde inte läsa mapp', 'error');
                btn.textContent = '▶';
                btn.classList.remove('expanded');
            } finally {
                btn.style.opacity = '1';
            }
        }
    }

    removeChildrenFromDOM(parentDiv) {
        let nextSibling = parentDiv.nextElementSibling;
        while (nextSibling && nextSibling.style.paddingLeft > parentDiv.style.paddingLeft) {
            const toRemove = nextSibling;
            nextSibling = nextSibling.nextElementSibling;
            toRemove.remove();
        }
    }

    insertChildrenInDOM(parentDiv, children) {
        const level = (parseInt(parentDiv.style.paddingLeft) - 15) / 20 + 1;
        const tempContainer = document.createElement('div');
        this.renderTree(children, tempContainer, level);

        // Infoga efter parent
        let insertAfter = parentDiv;
        while (tempContainer.firstChild) {
            insertAfter.insertAdjacentElement('afterend', tempContainer.firstChild);
            insertAfter = insertAfter.nextElementSibling;
        }
    }

    sortData(column) {
        if (this.currentSort.column === column) {
            this.currentSort.ascending = !this.currentSort.ascending;
        } else {
            this.currentSort.column = column;
            this.currentSort.ascending = true;
        }

        // Uppdatera UI för sortering
        this.updateSortHeaders();

        // Sortera data
        this.sortTreeData(this.currentData);
        this.renderTree(this.currentData);
    }

    updateSortHeaders() {
        document.querySelectorAll('.tree-header .sort-icon').forEach(icon => {
            icon.className = 'fas fa-sort sort-icon';
        });

        const activeHeader = document.querySelector(`[data-sort="${this.currentSort.column}"] .sort-icon`);
        if (activeHeader) {
            activeHeader.className = `fas fa-sort-${this.currentSort.ascending ? 'up' : 'down'} sort-icon`;
        }
    }

    sortTreeData(data) {
        data.forEach(item => {
            if (item.children && item.children.length > 0) {
                this.sortTreeData(item.children);
            }
        });

        data.sort((a, b) => {
            let aVal, bVal;

            switch (this.currentSort.column) {
                case 'name':
                    aVal = a.name.toLowerCase();
                    bVal = b.name.toLowerCase();
                    break;
                case 'size':
                    aVal = a.size || 0;
                    bVal = b.size || 0;
                    break;
                case 'files':
                    aVal = a.file_count || 0;
                    bVal = b.file_count || 0;
                    break;
                default:
                    return 0;
            }

            let result;
            if (typeof aVal === 'string') {
                result = aVal.localeCompare(bVal);
            } else {
                result = aVal - bVal;
            }

            return this.currentSort.ascending ? result : -result;
        });
    }

    filterTree() {
        const query = this.searchBox.value.toLowerCase();
        if (!query) {
            this.renderTree(this.currentData);
            return;
        }

        const filteredData = this.filterTreeData(this.currentData, query);
        this.renderTree(filteredData);
    }

    filterTreeData(data, query) {
        return data.map(item => {
            const matchesName = item.name.toLowerCase().includes(query);
            const filteredChildren = item.children ? this.filterTreeData(item.children, query) : [];
            const hasMatchingChildren = filteredChildren.length > 0;

            if (matchesName || hasMatchingChildren) {
                return {
                    ...item,
                    children: filteredChildren,
                    expanded: hasMatchingChildren
                };
            }
            return null;
        }).filter(item => item !== null);
    }

    showContextMenu(event, item) {
        this.currentContextItem = item;
        this.contextMenu.style.display = 'block';
        this.contextMenu.style.left = event.pageX + 'px';
        this.contextMenu.style.top = event.pageY + 'px';
    }

    async exportData(format) {
        const exportData = this.flattenTreeData(this.currentData);
        
        try {
            const response = await fetch(`/api/export/${format}`, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ data: exportData })
            });

            if (response.ok) {
                const blob = await response.blob();
                const url = window.URL.createObjectURL(blob);
                const a = document.createElement('a');
                a.href = url;
                a.download = `foldersize.${format === 'excel' ? 'xlsx' : 'csv'}`;
                a.click();
                window.URL.revokeObjectURL(url);
                this.showMessage(`${format.toUpperCase()} fil nedladdad!`);
            } else {
                throw new Error('Export misslyckades');
            }
        } catch (error) {
            console.error('Export fel:', error);
            this.showMessage('Kunde inte exportera data', 'error');
        }
    }

    flattenTreeData(data, result = []) {
        data.forEach(item => {
            result.push({
                name: item.name,
                path: item.path,
                size: item.size,
                size_formatted: item.size_formatted,
                file_count: item.file_count,
                is_folder: item.is_folder
            });

            if (item.children && item.children.length > 0) {
                this.flattenTreeData(item.children, result);
            }
        });
        return result;
    }

    async showChart() {
        const chartData = this.flattenTreeData(this.currentData);
        
        try {
            const response = await fetch('/api/chart', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ data: chartData })
            });

            const data = await response.json();
            if (data.image) {
                this.chartImage.src = data.image;
                this.chartModal.style.display = 'block';
            } else {
                throw new Error(data.error || 'Kunde inte skapa diagram');
            }
        } catch (error) {
            console.error('Diagram fel:', error);
            this.showMessage('Kunde inte skapa diagram', 'error');
        }
    }

    updateStatus() {
        if (this.currentData.length > 0) {
            const totalSize = this.calculateTotalSize(this.currentData);
            this.totalSize.textContent = this.formatSize(totalSize);
            this.statusText.textContent = `Mappanalys slutförd`;
        }
    }

    calculateTotalSize(data) {
        return data.reduce((total, item) => {
            let itemTotal = item.size || 0;
            if (item.children) {
                itemTotal += this.calculateTotalSize(item.children);
            }
            return total + itemTotal;
        }, 0);
    }

    formatSize(bytes) {
        const units = ['B', 'KB', 'MB', 'GB', 'TB'];
        let size = bytes;
        let unitIndex = 0;

        while (size >= 1024 && unitIndex < units.length - 1) {
            size /= 1024;
            unitIndex++;
        }

        return `${size.toFixed(1)} ${units[unitIndex]}`;
    }

    enableExportButtons() {
        this.exportCsvBtn.disabled = false;
        this.exportExcelBtn.disabled = false;
        this.chartBtn.disabled = false;
    }

    copyToClipboard(text) {
        if (navigator.clipboard) {
            navigator.clipboard.writeText(text);
        } else {
            // Fallback för äldre webbläsare
            const textarea = document.createElement('textarea');
            textarea.value = text;
            document.body.appendChild(textarea);
            textarea.select();
            document.execCommand('copy');
            document.body.removeChild(textarea);
        }
    }

    showMessage(message, type = 'info') {
        // Skapa ett enkelt toast meddelande
        const toast = document.createElement('div');
        toast.className = `toast toast-${type}`;
        toast.textContent = message;
        toast.style.cssText = `
            position: fixed;
            top: 20px;
            right: 20px;
            padding: 12px 20px;
            background: ${type === 'error' ? '#e74c3c' : '#27ae60'};
            color: white;
            border-radius: 6px;
            z-index: 10000;
            animation: slideIn 0.3s ease;
        `;

        document.body.appendChild(toast);

        setTimeout(() => {
            toast.style.animation = 'slideOut 0.3s ease';
            setTimeout(() => {
                document.body.removeChild(toast);
            }, 300);
        }, 3000);
    }
}

// Starta applikationen när DOM är redo
document.addEventListener('DOMContentLoaded', () => {
    new FolderSizeApp();
});

// CSS för toast animations
const style = document.createElement('style');
style.textContent = `
    @keyframes slideIn {
        from { transform: translateX(100%); opacity: 0; }
        to { transform: translateX(0); opacity: 1; }
    }
    @keyframes slideOut {
        from { transform: translateX(0); opacity: 1; }
        to { transform: translateX(100%); opacity: 0; }
    }
`;
document.head.appendChild(style);