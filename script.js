document.addEventListener('DOMContentLoaded', function() {
    // 维修登记表单提交
    const registerForm = document.getElementById('register-form');
    if (registerForm) {
        registerForm.addEventListener('submit', function(e) {
            e.preventDefault();
            
            const name = document.getElementById('name').value;
            const studentId = document.getElementById('student-id').value;
            const device = document.getElementById('device').value;
            const issue = document.getElementById('issue').value;
            
            // 存储数据到localStorage
            const registerData = {
                name: name,
                studentId: studentId,
                device: device,
                issue: issue,
                timestamp: new Date().toISOString()
            };
            
            let registers = JSON.parse(localStorage.getItem('registers')) || [];
            registers.push(registerData);
            localStorage.setItem('registers', JSON.stringify(registers));
            
            alert('维修登记已提交！');
            registerForm.reset();
        });
    }
    
    // 维修预约表单提交
    const appointmentForm = document.getElementById('appointment-form');
    if (appointmentForm) {
        appointmentForm.addEventListener('submit', function(e) {
            e.preventDefault();
            
            const name = document.getElementById('appointment-name').value;
            const studentId = document.getElementById('appointment-student-id').value;
            const device = document.getElementById('appointment-device').value;
            const date = document.getElementById('appointment-date').value;
            const issue = document.getElementById('appointment-issue').value;
            
            // 验证必填字段
            if (!name || !studentId || !device || !date || !issue) {
                alert('请填写所有必填字段！');
                return;
            }
            
            // 检查预约时间冲突
            let appointments = JSON.parse(localStorage.getItem('appointments')) || [];
            const hasConflict = appointments.some(appt => 
                appt.date === date && appt.studentId === studentId
            );
            
            if (hasConflict) {
                alert('您在该日期已有预约记录！');
                return;
            }
            
            // 存储数据到localStorage
            const appointmentData = {
                name: name,
                studentId: studentId,
                device: device,
                date: date,
                issue: issue,
                timestamp: new Date().toISOString()
            };
            
            appointments.push(appointmentData);
            localStorage.setItem('appointments', JSON.stringify(appointments));
            
            // 显示成功消息
            const successMsg = document.createElement('div');
            successMsg.className = 'success-message';
            successMsg.textContent = '维修预约已成功提交！';
            appointmentForm.appendChild(successMsg);
            
            // 3秒后自动消失
            setTimeout(() => {
                successMsg.remove();
            }, 3000);
            
            appointmentForm.reset();
        });
    }
});