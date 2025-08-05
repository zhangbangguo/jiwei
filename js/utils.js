/**
 * 通用工具函数库
 * 包含加载动画、表单验证等通用功能
 */

// 加载动画控制
const loadingContainer = document.getElementById('loading-container');

// 显示加载动画
function showLoading() {
    if (loadingContainer) {
        loadingContainer.classList.add('show');
    }
}

// 隐藏加载动画
function hideLoading() {
    if (loadingContainer) {
        loadingContainer.classList.remove('show');
        
        // 添加淡入动画到主要内容
        document.querySelectorAll('.card').forEach(card => {
            if (!card.classList.contains('fade-in')) {
                card.classList.add('fade-in');
            }
        });
    }
}

// 页面加载完成后隐藏加载动画
window.addEventListener('load', function() {
    // 模拟加载过程，实际应用中可以根据实际加载情况调整
    setTimeout(hideLoading, 500);
});

// 显示成功消息
function showSuccessMessage(form, message) {
    // 移除旧的成功消息
    const oldMessage = form.querySelector('.success-message');
    if (oldMessage) {
        oldMessage.remove();
    }
    
    // 创建新的成功消息
    const successMessage = document.createElement('div');
    successMessage.className = 'success-message';
    successMessage.textContent = message;
    
    // 添加到表单后面
    form.after(successMessage);
    
    // 3秒后自动移除
    setTimeout(() => {
        successMessage.remove();
    }, 3000);
}

// 确认删除对话框
function confirmDelete(callback) {
    if (confirm('确定要删除这条记录吗？此操作不可恢复。')) {
        // 显示加载动画
        showLoading();
        
        // 模拟删除操作的延迟
        setTimeout(() => {
            callback();
            hideLoading();
        }, 300);
    }
}

// 表单验证函数
function validateForm(form) {
    let isValid = true;
    
    // 获取所有必填字段
    const requiredFields = form.querySelectorAll('[required]');
    
    // 移除所有现有的验证反馈
    form.querySelectorAll('.is-invalid').forEach(field => {
        field.classList.remove('is-invalid');
    });
    
    form.querySelectorAll('.invalid-feedback').forEach(feedback => {
        feedback.remove();
    });
    
    // 验证每个必填字段
    requiredFields.forEach(field => {
        if (!field.value.trim()) {
            isValid = false;
            
            // 添加无效类
            field.classList.add('is-invalid');
            
            // 创建反馈信息
            const feedback = document.createElement('div');
            feedback.className = 'invalid-feedback';
            feedback.textContent = '此字段不能为空';
            
            // 添加反馈到字段后面
            field.after(feedback);
        }
    });
    
    return isValid;
}

// 格式化日期时间
function formatDateTime(timestamp) {
    const date = new Date(timestamp);
    return date.toLocaleString('zh-CN', {
        year: 'numeric',
        month: '2-digit',
        day: '2-digit',
        hour: '2-digit',
        minute: '2-digit'
    });
}

// 格式化日期
function formatDate(dateString) {
    const date = new Date(dateString);
    return date.toLocaleDateString('zh-CN', {
        year: 'numeric',
        month: '2-digit',
        day: '2-digit'
    });
}

// 导出公共函数
window.showLoading = showLoading;
window.hideLoading = hideLoading;
window.showSuccessMessage = showSuccessMessage;
window.confirmDelete = confirmDelete;
window.validateForm = validateForm;
window.formatDateTime = formatDateTime;
window.formatDate = formatDate;