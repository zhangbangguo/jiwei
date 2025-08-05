// 维修预约页面脚本
document.addEventListener('DOMContentLoaded', function() {
    // 获取DOM元素
    const appointmentForm = document.getElementById('appointment-form');
    const typeOnsite = document.getElementById('type-onsite');
    const typeOffline = document.getElementById('type-offline');
    const dormSection = document.getElementById('dorm-section');
    const searchInput = document.getElementById('appointment-search-input');
    const searchBtn = document.getElementById('appointment-search-btn');
    const exportBtn = document.getElementById('appointment-export-btn');
    const recordsTable = document.getElementById('appointment-records-table').querySelector('tbody');
    const editModal = new bootstrap.Modal(document.getElementById('editAppointmentModal'));
    const editForm = document.getElementById('edit-appointment-form');
    const saveEditBtn = document.getElementById('save-appointment-edit');
    const editTypeOnsite = document.getElementById('edit-type-onsite');
    const editTypeOffline = document.getElementById('edit-type-offline');
    const editDormSection = document.getElementById('edit-dorm-section');
    
    // 从localStorage加载预约记录（确保与维修记录分开存储）
    const APPOINTMENT_STORAGE_KEY = 'appointmentRecords_v2';
    let appointmentRecords = JSON.parse(localStorage.getItem(APPOINTMENT_STORAGE_KEY)) || [];
    
    // 初始化页面时显示所有记录
    displayRecords(appointmentRecords);
    
    // 根据预约类型显示/隐藏宿舍号字段
    typeOnsite.addEventListener('change', function() {
        if (this.checked) {
            dormSection.style.display = 'flex';
            document.getElementById('appointment-dorm').required = true;
        }
    });
    
    typeOffline.addEventListener('change', function() {
        if (this.checked) {
            dormSection.style.display = 'none';
            document.getElementById('appointment-dorm').required = false;
            document.getElementById('appointment-dorm').value = '';
        }
    });
    
    // 编辑模态框中的预约类型切换
    editTypeOnsite.addEventListener('change', function() {
        if (this.checked) {
            editDormSection.style.display = 'flex';
            document.getElementById('edit-appointment-dorm').required = true;
        }
    });
    
    editTypeOffline.addEventListener('change', function() {
        if (this.checked) {
            editDormSection.style.display = 'none';
            document.getElementById('edit-appointment-dorm').required = false;
            document.getElementById('edit-appointment-dorm').value = '';
        }
    });
    
    // 提交预约表单
    appointmentForm.addEventListener('submit', function(e) {
        e.preventDefault();
        
        // 表单验证
        if (!validateForm(appointmentForm)) {
            return;
        }
        
        // 获取表单数据
        const appointmentType = typeOnsite.checked ? 'onsite' : 'offline';
        
        const newRecord = {
            name: document.getElementById('appointment-name').value,
            studentId: document.getElementById('appointment-student-id').value,
            college: document.getElementById('appointment-college').value,
            majorClass: document.getElementById('appointment-major-class').value,
            phone: document.getElementById('appointment-phone').value,
            device: document.getElementById('appointment-device').value,
            dorm: appointmentType === 'onsite' ? document.getElementById('appointment-dorm').value : '',
            date: document.getElementById('appointment-date').value,
            warranty: document.getElementById('appointment-warranty').value,
            repairType: document.getElementById('appointment-repair-type').value,
            issue: document.getElementById('appointment-issue').value,
            appointmentType: appointmentType,
            timestamp: new Date().toISOString()
        };
        
        // 添加到记录数组
        appointmentRecords.push(newRecord);
        
        // 保存到localStorage（使用独立的存储键）
        localStorage.setItem(APPOINTMENT_STORAGE_KEY, JSON.stringify(appointmentRecords));
        
        // 更新表格显示
        displayRecords(appointmentRecords);
        
        // 重置表单
        appointmentForm.reset();
        typeOnsite.checked = true;
        dormSection.style.display = 'flex';
        
        // 显示成功消息
        showSuccessMessage(appointmentForm, '维修预约提交成功！');
    });
    
    // 搜索功能
    searchBtn.addEventListener('click', function() {
        const searchTerm = searchInput.value.toLowerCase();
        
        if (searchTerm.trim() === '') {
            displayRecords(appointmentRecords);
            return;
        }
        
        const filteredRecords = appointmentRecords.filter(record => 
            record.name.toLowerCase().includes(searchTerm) || 
            record.studentId.toLowerCase().includes(searchTerm) ||
            record.college.toLowerCase().includes(searchTerm)
        );
        
        displayRecords(filteredRecords);
    });
    
    // 导出Excel功能
    exportBtn.addEventListener('click', function() {
        // 创建一个新的工作簿
        const wb = XLSX.utils.book_new();
        
        // 获取所有记录数据（包括第一次填入的信息）
        const records = JSON.parse(localStorage.getItem(APPOINTMENT_STORAGE_KEY)) || [];
        
        // 准备导出数据
        const exportData = records.map(record => ({
            姓名: record.name,
            学号: record.studentId,
            学院: record.college,
            专业班级: record.majorClass,
            联系电话: record.phone,
            设备型号: record.device,
            维修项目: record.repairType,
            是否上门维修: record.appointmentType === 'onsite' ? '是' : '否',
            宿舍号: record.dorm || '-',
            预约日期: record.date,
            是否在保: record.warranty,
            问题描述: record.issue,
            提交时间: formatDateTime(record.timestamp)
        }));
        
        // 转换为Excel工作表
        const ws = XLSX.utils.json_to_sheet(exportData);
        
        // 添加列标题
        XLSX.utils.sheet_add_aoa(ws, [
            ['电信院青协计算机维护服务队预约统计']
        ], { origin: 'A1' });
        
        // 合并大标题单元格
        if(!ws['!merges']) ws['!merges'] = [];
        ws['!merges'].push({s:{r:0, c:0}, e:{r:0, c:7}});
        
        // 调整列宽
        if(!ws['!cols']) ws['!cols'] = [];
        for(let i = 0; i < 8; i++) {
            ws['!cols'].push({wch: 15});
        }
        
        // 将工作表添加到工作簿
        XLSX.utils.book_append_sheet(wb, ws, "预约记录");
        
        // 导出Excel文件
        XLSX.writeFile(wb, '预约记录统计.xlsx');
    });
    
    // 保存编辑
    saveEditBtn.addEventListener('click', function() {
        // 表单验证
        if (!validateForm(editForm)) {
            return;
        }
        
        const index = document.getElementById('edit-appointment-index').value;
        const appointmentType = editTypeOnsite.checked ? 'onsite' : 'offline';
        
        // 更新记录
        appointmentRecords[index] = {
            name: document.getElementById('edit-appointment-name').value,
            studentId: document.getElementById('edit-appointment-student-id').value,
            college: document.getElementById('edit-appointment-college').value,
            majorClass: document.getElementById('edit-appointment-major-class').value,
            phone: document.getElementById('edit-appointment-phone').value,
            device: document.getElementById('edit-appointment-device').value,
            dorm: appointmentType === 'onsite' ? document.getElementById('edit-appointment-dorm').value : '',
            date: document.getElementById('edit-appointment-date').value,
            warranty: document.getElementById('edit-appointment-warranty').value,
            repairType: document.getElementById('edit-appointment-repair-type').value,
            issue: document.getElementById('edit-appointment-issue').value,
            appointmentType: appointmentType,
            timestamp: appointmentRecords[index].timestamp
        };
        
        // 保存到localStorage（使用独立的存储键）
        localStorage.setItem(APPOINTMENT_STORAGE_KEY, JSON.stringify(appointmentRecords));
        
        // 更新表格显示
        displayRecords(appointmentRecords);
        
        // 关闭模态框
        editModal.hide();
    });
    
    // 显示记录函数
    function displayRecords(records) {
        // 清空表格
        recordsTable.innerHTML = '';
        
        if (records.length === 0) {
            const row = document.createElement('tr');
            row.innerHTML = '<td colspan="8" class="text-center">暂无记录</td>';
            recordsTable.appendChild(row);
            return;
        }
        
        // 添加记录到表格
        records.forEach((record, index) => {
            const row = document.createElement('tr');
            
            row.innerHTML = `
                <td><strong>${record.name}</strong></td>
                <td>${record.studentId}</td>
                <td>${record.college}</td>
                <td>${record.device}</td>
                <td><span class="badge bg-info text-dark">${record.repairType}</span></td>
                <td><span class="badge ${record.appointmentType === 'onsite' ? 'bg-success' : 'bg-warning text-dark'}">${record.appointmentType === 'onsite' ? '是' : '否'}</span></td>
                <td>${record.dorm || '-'}</td>
                <td>${formatDateTime(record.timestamp)}</td>
                <td class="text-center">
                    <button class="btn btn-sm btn-primary edit-btn" data-index="${index}">
                        <i class="bi bi-pencil"></i> 编辑
                    </button>
                    <button class="btn btn-sm btn-danger delete-btn" data-index="${index}">
                        <i class="bi bi-trash"></i> 删除
                    </button>
                </td>
            `;
            
            recordsTable.appendChild(row);
        });
        
        // 添加编辑按钮事件监听
        document.querySelectorAll('.edit-btn').forEach(btn => {
            btn.addEventListener('click', function() {
                const index = this.getAttribute('data-index');
                const record = appointmentRecords[index];
                
                // 填充编辑表单
                document.getElementById('edit-appointment-index').value = index;
                document.getElementById('edit-appointment-name').value = record.name;
                document.getElementById('edit-appointment-student-id').value = record.studentId;
                document.getElementById('edit-appointment-college').value = record.college;
                document.getElementById('edit-appointment-major-class').value = record.majorClass;
                document.getElementById('edit-appointment-phone').value = record.phone;
                document.getElementById('edit-appointment-device').value = record.device;
                document.getElementById('edit-appointment-date').value = record.date;
                document.getElementById('edit-appointment-warranty').value = record.warranty;
                document.getElementById('edit-appointment-repair-type').value = record.repairType;
                document.getElementById('edit-appointment-issue').value = record.issue;
                
                // 设置预约类型
                if (record.appointmentType === 'onsite') {
                    editTypeOnsite.checked = true;
                    editDormSection.style.display = 'flex';
                    document.getElementById('edit-appointment-dorm').value = record.dorm;
                    document.getElementById('edit-appointment-dorm').required = true;
                } else {
                    editTypeOffline.checked = true;
                    editDormSection.style.display = 'none';
                    document.getElementById('edit-appointment-dorm').required = false;
                }
                
                // 显示模态框
                editModal.show();
            });
        });
        
        // 添加删除按钮事件监听
        document.querySelectorAll('.delete-btn').forEach(btn => {
            btn.addEventListener('click', function() {
                const index = this.getAttribute('data-index');
                
                confirmDelete(() => {
                    // 删除记录
                    appointmentRecords.splice(index, 1);
                    
                    // 保存到localStorage（使用独立的存储键）
                    localStorage.setItem(APPOINTMENT_STORAGE_KEY, JSON.stringify(appointmentRecords));
                    
                    // 更新表格显示
                    displayRecords(appointmentRecords);
                    
                    // 显示删除成功消息
                    const alertDiv = document.createElement('div');
                    alertDiv.className = 'alert alert-success alert-dismissible fade show mt-3';
                    alertDiv.setAttribute('role', 'alert');
                    alertDiv.innerHTML = `
                        <strong>成功!</strong> 预约记录已删除。
                        <button type="button" class="btn-close" data-bs-dismiss="alert" aria-label="Close"></button>
                    `;
                    document.querySelector('#appointment-records .card-body').prepend(alertDiv);
                    
                    // 3秒后自动关闭提示
                    setTimeout(() => {
                        const bsAlert = new bootstrap.Alert(alertDiv);
                        bsAlert.close();
                    }, 3000);
                });
            });
        });
    }
});