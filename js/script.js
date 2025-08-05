// 通用函数库
document.addEventListener('DOMContentLoaded', function() {
    // 格式化日期时间
    window.formatDateTime = function(dateString) {
        const date = new Date(dateString);
        return date.toLocaleString('zh-CN', {
            year: 'numeric',
            month: '2-digit',
            day: '2-digit',
            hour: '2-digit',
            minute: '2-digit'
        });
    };
    
    // 格式化日期
    window.formatDate = function(dateString) {
        const date = new Date(dateString);
        return date.toLocaleDateString('zh-CN', {
            year: 'numeric',
            month: '2-digit',
            day: '2-digit'
        });
    };
    
    // 导出表格为Excel的辅助函数
    window.formatExcelData = function(table, title, sheetName) {
        // 创建一个新的工作簿
        const wb = XLSX.utils.book_new();
        
        // 获取表格数据
        const ws = XLSX.utils.table_to_sheet(table);
        
        // 添加大标题
        XLSX.utils.sheet_add_aoa(ws, [[title]], { origin: 'A1' });
        
        // 合并单元格作为标题
        if(!ws['!merges']) ws['!merges'] = [];
        ws['!merges'].push({s:{r:0, c:0}, e:{r:0, c:6}});
        
        // 调整标题样式
        if(!ws['!cols']) ws['!cols'] = [];
        for(let i = 0; i < 7; i++) {
            ws['!cols'].push({wch: 15});
        }
        
        // 将工作表添加到工作簿
        XLSX.utils.book_append_sheet(wb, ws, sheetName);
        
        return wb;
    };
    
    // 显示成功消息
    window.showSuccessMessage = function(formElement, message) {
        const successMsg = document.createElement('div');
        successMsg.className = 'success-message';
        successMsg.textContent = message;
        formElement.appendChild(successMsg);
        
        // 3秒后自动消失
        setTimeout(() => {
            successMsg.remove();
        }, 3000);
    };
    
    // 确认删除
    window.confirmDelete = function(callback) {
        if (confirm('确定要删除这条记录吗？此操作不可撤销。')) {
            callback();
        }
    };
    
    // 表单验证
    window.validateForm = function(formElement) {
        let isValid = true;
        const inputs = formElement.querySelectorAll('input[required], select[required], textarea[required]');
        
        inputs.forEach(input => {
            if (!input.value.trim()) {
                input.classList.add('is-invalid');
                isValid = false;
                
                // 添加验证反馈
                let feedback = input.nextElementSibling;
                if (!feedback || !feedback.classList.contains('invalid-feedback')) {
                    feedback = document.createElement('div');
                    feedback.className = 'invalid-feedback';
                    feedback.textContent = '此字段为必填项';
                    input.parentNode.insertBefore(feedback, input.nextElementSibling);
                }
                feedback.style.display = 'block';
            } else {
                input.classList.remove('is-invalid');
                const feedback = input.nextElementSibling;
                if (feedback && feedback.classList.contains('invalid-feedback')) {
                    feedback.style.display = 'none';
                }
            }
        });
        
        return isValid;
    };
    
    // 添加输入事件监听器，移除验证错误
    document.addEventListener('input', function(e) {
        if (e.target.classList.contains('is-invalid')) {
            e.target.classList.remove('is-invalid');
            const feedback = e.target.nextElementSibling;
            if (feedback && feedback.classList.contains('invalid-feedback')) {
                feedback.style.display = 'none';
            }
        }
    });
});