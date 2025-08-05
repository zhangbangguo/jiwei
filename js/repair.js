// 维修登记页面脚本
document.addEventListener('DOMContentLoaded', function() {
    // 获取DOM元素
    const registerForm = document.getElementById('register-form');
    const searchInput = document.getElementById('search-input');
    const searchBtn = document.getElementById('search-btn');
    const exportBtn = document.getElementById('export-btn');
    const recordsTable = document.getElementById('records-table').querySelector('tbody');
    const editModal = new bootstrap.Modal(document.getElementById('editModal'));
    const editForm = document.getElementById('edit-form');
    const saveEditBtn = document.getElementById('save-edit');
    
    // 从localStorage加载维修记录（确保与预约记录分开存储）
    const REPAIR_STORAGE_KEY = 'repairRecords_v2';
    let repairRecords = JSON.parse(localStorage.getItem(REPAIR_STORAGE_KEY)) || [];
    
    // 初始化页面时显示所有记录
    displayRecords(repairRecords);
    
    // 提交维修登记表单
    registerForm.addEventListener('submit', function(e) {
        e.preventDefault();
        
        // 表单验证
        if (!validateForm(registerForm)) {
            return;
        }
        
        // 显示加载动画
        showLoading();
        
        // 获取表单数据
        const newRecord = {
            name: document.getElementById('name').value,
            studentId: document.getElementById('student-id').value,
            college: document.getElementById('college').value,
            majorClass: document.getElementById('major-class').value,
            phone: document.getElementById('phone').value,
            deviceModel: document.getElementById('device-model').value,
            warranty: document.getElementById('warranty').value,
            repairType: document.getElementById('repair-type').value,
            issue: document.getElementById('issue').value,
            timestamp: new Date().toISOString()
        };
        
        // 添加到记录数组
        repairRecords.push(newRecord);
        
        // 保存到localStorage（使用独立的存储键）
        localStorage.setItem(REPAIR_STORAGE_KEY, JSON.stringify(repairRecords));
        
        // 更新表格显示
        displayRecords(repairRecords);
        
        // 重置表单
        registerForm.reset();
        
        // 显示成功消息
        showSuccessMessage(registerForm, '维修登记提交成功！');
        
        // 隐藏加载动画
        setTimeout(hideLoading, 500);
    });
    
    // 搜索功能
    searchBtn.addEventListener('click', function() {
        const searchTerm = searchInput.value.toLowerCase();
        
        // 显示加载动画
        showLoading();
        
        if (searchTerm.trim() === '') {
            displayRecords(repairRecords);
            setTimeout(hideLoading, 300);
            return;
        }
        
        const filteredRecords = repairRecords.filter(record => 
            record.name.toLowerCase().includes(searchTerm) || 
            record.studentId.toLowerCase().includes(searchTerm) ||
            record.college.toLowerCase().includes(searchTerm)
        );
        
        displayRecords(filteredRecords);
        
        // 隐藏加载动画
        setTimeout(hideLoading, 300);
    });
    
    // 导出Excel功能
    exportBtn.addEventListener('click', function() {
        // 显示加载动画
        showLoading();
        
        try {
            // 创建一个新的工作簿
            const wb = XLSX.utils.book_new();
            
            // 获取所有记录数据（包括第一次填入的信息）
            const records = JSON.parse(localStorage.getItem(REPAIR_STORAGE_KEY)) || [];
            
            if (records.length === 0) {
                alert('没有可导出的记录！');
                hideLoading();
                return;
            }
            
            // 准备导出数据 - 确保所有字段都有值
            const exportData = records.map(record => ({
                姓名: record.name || '',
                学号: record.studentId || '',
                学院: record.college || '',
                专业班级: record.majorClass || '',
                联系电话: record.phone || '',
                设备型号: record.deviceModel || '',
                维修项目: record.repairType || '',
                是否在保: record.warranty || '',
                问题描述: record.issue || '',
                维修时间: formatDateTime(record.timestamp) || ''
            }));
            
            // 添加表头行
            const headers = ['姓名', '学号', '学院', '专业班级', '联系电话', '设备型号', '维修项目', '是否在保', '问题描述', '维修时间'];
            
            // 转换为Excel工作表 - 先创建空表，然后添加表头和数据
            const ws = XLSX.utils.aoa_to_sheet([headers]);
            
            // 添加数据行
            XLSX.utils.sheet_add_json(ws, exportData, {
                skipHeader: true,
                origin: 'A2'
            });
            
            // 添加大标题
            XLSX.utils.sheet_add_aoa(ws, [
                ['电信院青协计算机维护服务队维修统计']
            ], { origin: 'A1' });
            
            // 合并大标题单元格
            if(!ws['!merges']) ws['!merges'] = [];
            // 先清除可能存在的旧合并
            ws['!merges'] = [];
            // 添加标题合并 (从A1到J1)
            ws['!merges'].push({s:{r:0, c:0}, e:{r:0, c:9}});
            
            // 调整列宽 - 根据内容类型设置不同宽度
            const colWidths = [10, 15, 15, 15, 15, 20, 12, 10, 30, 20]; // 各列宽度
            
            if(!ws['!cols']) ws['!cols'] = [];
            // 清除旧的列宽设置
            ws['!cols'] = [];
            // 设置新的列宽
            colWidths.forEach(width => {
                ws['!cols'].push({wch: width});
            });
            
            // 将工作表添加到工作簿
            XLSX.utils.book_append_sheet(wb, ws, "维修记录");
            
            // 生成当前日期作为文件名的一部分
            const now = new Date();
            const dateStr = now.getFullYear() + 
                           ('0' + (now.getMonth() + 1)).slice(-2) + 
                           ('0' + now.getDate()).slice(-2);
            
            // 导出Excel文件
            XLSX.writeFile(wb, `维修记录统计_${dateStr}.xlsx`);
            
            // 显示成功消息
            alert('导出成功！');
        } catch (error) {
            console.error('导出Excel时发生错误:', error);
            alert('导出失败，请稍后重试！');
        } finally {
            // 隐藏加载动画
            setTimeout(hideLoading, 300);
        }
    });
    
    // 保存编辑
    saveEditBtn.addEventListener('click', function() {
        // 表单验证
        if (!validateForm(editForm)) {
            return;
        }
        
        // 显示加载动画
        showLoading();
        
        const index = document.getElementById('edit-index').value;
        
        // 更新记录
        repairRecords[index] = {
            name: document.getElementById('edit-name').value,
            studentId: document.getElementById('edit-student-id').value,
            college: document.getElementById('edit-college').value,
            majorClass: document.getElementById('edit-major-class').value,
            phone: document.getElementById('edit-phone').value,
            deviceModel: document.getElementById('edit-device-model').value,
            warranty: document.getElementById('edit-warranty').value,
            repairType: document.getElementById('edit-repair-type').value,
            issue: document.getElementById('edit-issue').value,
            timestamp: repairRecords[index].timestamp
        };
        
        // 保存到localStorage（使用独立的存储键）
        localStorage.setItem(REPAIR_STORAGE_KEY, JSON.stringify(repairRecords));
        
        // 更新表格显示
        displayRecords(repairRecords);
        
        // 关闭模态框
        editModal.hide();
        
        // 隐藏加载动画
        setTimeout(hideLoading, 300);
    });
    
    // 显示记录函数
    function displayRecords(records) {
        // 清空表格
        recordsTable.innerHTML = '';
        
        if (records.length === 0) {
            const row = document.createElement('tr');
            const cell = document.createElement('td');
            cell.colSpan = 7;
            cell.className = 'text-center';
            cell.textContent = '暂无记录';
            row.appendChild(cell);
            recordsTable.appendChild(row);
            return;
        }
        
        // 添加记录到表格
        records.forEach((record, index) => {
            const row = document.createElement('tr');
            
            // 确保所有列都正确显示
            const name = document.createElement('td');
            name.innerHTML = `<strong>${record.name}</strong>`;
            
            const studentId = document.createElement('td');
            studentId.textContent = record.studentId;
            
            const college = document.createElement('td');
            college.textContent = record.college;
            
            const deviceModel = document.createElement('td');
            deviceModel.textContent = record.deviceModel;
            
            const repairType = document.createElement('td');
            repairType.innerHTML = `<span class="badge bg-info text-dark">${record.repairType}</span>`;
            
            const timestamp = document.createElement('td');
            timestamp.textContent = formatDateTime(record.timestamp);
            
            const actions = document.createElement('td');
            actions.className = 'text-center';
            actions.innerHTML = `
                <button class="btn btn-sm btn-primary edit-btn" data-index="${index}">
                    <i class="bi bi-pencil"></i> 编辑
                </button>
                <button class="btn btn-sm btn-danger delete-btn" data-index="${index}">
                    <i class="bi bi-trash"></i> 删除
                </button>
            `;
            
            // 将所有单元格添加到行中
            row.appendChild(name);
            row.appendChild(studentId);
            row.appendChild(college);
            row.appendChild(deviceModel);
            row.appendChild(repairType);
            row.appendChild(timestamp);
            row.appendChild(actions);
            
            recordsTable.appendChild(row);
        });
        
        // 添加编辑按钮事件监听
        document.querySelectorAll('.edit-btn').forEach(btn => {
            btn.addEventListener('click', function() {
                const index = this.getAttribute('data-index');
                const record = repairRecords[index];
                
                // 填充编辑表单
                document.getElementById('edit-index').value = index;
                document.getElementById('edit-name').value = record.name;
                document.getElementById('edit-student-id').value = record.studentId;
                document.getElementById('edit-college').value = record.college;
                document.getElementById('edit-major-class').value = record.majorClass;
                document.getElementById('edit-phone').value = record.phone;
                document.getElementById('edit-device-model').value = record.deviceModel;
                document.getElementById('edit-warranty').value = record.warranty;
                document.getElementById('edit-repair-type').value = record.repairType;
                document.getElementById('edit-issue').value = record.issue;
                
                // 显示模态框
                editModal.show();
            });
        });
        
        // 添加删除按钮事件监听
        document.querySelectorAll('.delete-btn').forEach(btn => {
            btn.addEventListener('click', function() {
                const index = this.getAttribute('data-index');
                
                confirmDelete(() => {
                    // 显示加载动画
                    showLoading();
                    
                    // 删除记录
                    repairRecords.splice(index, 1);
                    
                    // 保存到localStorage（使用独立的存储键）
                    localStorage.setItem(REPAIR_STORAGE_KEY, JSON.stringify(repairRecords));
                    
                    // 更新表格显示
                    displayRecords(repairRecords);
                    
                    // 显示删除成功消息
                    const alertDiv = document.createElement('div');
                    alertDiv.className = 'alert alert-success alert-dismissible fade show mt-3';
                    alertDiv.setAttribute('role', 'alert');
                    alertDiv.innerHTML = `
                        <strong>成功!</strong> 维修记录已删除。
                        <button type="button" class="btn-close" data-bs-dismiss="alert" aria-label="Close"></button>
                    `;
                    document.querySelector('#records .card-body').prepend(alertDiv);
                    
                    // 3秒后自动关闭提示
                    setTimeout(() => {
                        const bsAlert = new bootstrap.Alert(alertDiv);
                        bsAlert.close();
                    }, 3000);
                    
                    // 隐藏加载动画
                    setTimeout(hideLoading, 300);
                });
            });
        });
    }
});