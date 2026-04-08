// 退休计算工具 - 核心逻辑
document.addEventListener('DOMContentLoaded', function() {
    // 常量定义
    const POLICY_START_DATE = new Date('2025-01-01'); // 政策开始日期
    const MIN_YEARS_START_DATE = new Date('2030-01-01'); // 最低缴费年限调整开始日期
    const ORIGINAL_RETIREMENT_AGE = {
        male: 60,
        female55: 55,
        female50: 50
    };
    const TARGET_RETIREMENT_AGE = {
        male: 63,
        female55: 58,
        female50: 55
    };
    const DELAY_RATE = {
        male: 0.25, // 每4个月延迟1个月，即每年延迟0.25年
        female55: 0.25,
        female50: 0.5 // 每2个月延迟1个月，即每年延迟0.5年
    };
    const MIN_YEARS_INITIAL = 15; // 初始最低缴费年限
    const MIN_YEARS_TARGET = 20; // 目标最低缴费年限
    const MIN_YEARS_INCREASE_PER_YEAR = 0.5; // 每年增加0.5年

    // 标签页切换
    const tabBtns = document.querySelectorAll('.tab-btn');
    const tabContents = document.querySelectorAll('.tab-content');
    
    tabBtns.forEach(btn => {
        btn.addEventListener('click', () => {
            const tabId = btn.getAttribute('data-tab');
            
            // 更新按钮状态
            tabBtns.forEach(b => b.classList.remove('active'));
            btn.classList.add('active');
            
            // 更新内容显示
            tabContents.forEach(content => {
                content.classList.remove('active');
                if (content.id === `${tabId}-tab`) {
                    content.classList.add('active');
                }
            });
            
            // 如果是批量计算标签，生成模板下载链接
            if (tabId === 'batch') {
                generateTemplate();
            }
        });
    });

    // 显示/隐藏女职工类别选择
    const genderRadios = document.querySelectorAll('input[name="gender"]');
    const femaleCategoryGroup = document.getElementById('female-category-group');
    
    genderRadios.forEach(radio => {
        radio.addEventListener('change', function() {
            if (this.value === 'female') {
                femaleCategoryGroup.style.display = 'block';
            } else {
                femaleCategoryGroup.style.display = 'none';
            }
        });
    });

    // 初始化：隐藏女职工类别选择（默认选择男职工）
    femaleCategoryGroup.style.display = 'none';

    // 单人测算表单提交
    const singleForm = document.getElementById('single-form');
    const resultContainer = document.getElementById('result-container');
    
    singleForm.addEventListener('submit', function(e) {
        e.preventDefault();
        
        // 获取表单数据
        const formData = {
            birthdate: document.getElementById('birthdate').value,
            gender: document.querySelector('input[name="gender"]:checked').value,
            femaleCategory: document.querySelector('input[name="femaleCategory"]:checked')?.value || '55',
            workdate: document.getElementById('workdate').value,
            elastic: parseInt(document.getElementById('elastic').value)
        };
        
        // 验证数据
        if (!formData.birthdate || !formData.workdate) {
            alert('请填写完整的出生日期和参加工作日期');
            return;
        }
        
        // 计算退休信息
        const result = calculateRetirement(formData);
        
        // 显示结果
        displaySingleResult(result);
        resultContainer.classList.remove('hidden');
        
        // 滚动到结果区域
        resultContainer.scrollIntoView({ behavior: 'smooth' });
    });

    // 清空重置按钮
    document.getElementById('reset-form').addEventListener('click', function() {
        singleForm.reset();
        resultContainer.classList.add('hidden');
        femaleCategoryGroup.style.display = 'none';
        document.querySelector('input[name="gender"][value="male"]').checked = true;
    });

    // 批量计算模板下载
    function generateTemplate() {
        const template = [
            ['姓名', '出生日期', '性别', '女职工类别', '参加工作日期', '弹性退休选择'],
            ['张三', '1985-03-15', '男', '', '2005-07-01', '0'],
            ['李四', '1990-08-22', '女', '55', '2012-09-15', '-1'],
            ['王五', '1995-12-10', '女', '50', '2018-06-01', '2'],
            ['', '', '', '', '', ''],
            ['填写说明：', '', '', '', '', ''],
            ['1. "女职工类别"：女职工填写"50"或"55"，男职工留空', '', '', '', '', ''],
            ['2. "弹性退休选择"：填写数字，如-2（提前2年）、0（不提前不延迟）、3（延迟3年）', '', '', '', '', ''],
            ['3. "参加工作日期"：默认为开始缴纳社保日期，具体请以实际缴纳社保期限为准', '', '', '', '', ''],
            ['4. 日期格式：YYYY-MM-DD，如1990-05-15', '', '', '', '', '']
        ];
        
        const ws = XLSX.utils.aoa_to_sheet(template);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, '员工信息模板');
        
        // 生成下载链接
        const downloadLink = document.getElementById('download-template');
        downloadLink.href = URL.createObjectURL(new Blob([XLSX.write(wb, { type: 'array', bookType: 'xlsx' })], 
            { type: 'application/octet-stream' }));
        downloadLink.download = '退休测算批量模板.xlsx';
    }

    // 批量计算
    document.getElementById('calculate-batch').addEventListener('click', async function() {
        const fileInput = document.getElementById('file-input');
        const file = fileInput.files[0];
        
        if (!file) {
            alert('请先选择Excel文件');
            return;
        }
        
        try {
            const data = await readExcelFile(file);
            const results = processBatchData(data);
            displayBatchResults(results);
        } catch (error) {
            alert('文件读取失败：' + error.message);
        }
    });

    // 清空批量计算结果
    document.getElementById('clear-batch').addEventListener('click', function() {
        document.getElementById('batch-result').classList.add('hidden');
        document.getElementById('file-input').value = '';
    });

    // 下载Excel报告
    document.getElementById('download-excel').addEventListener('click', function() {
        const table = document.getElementById('batch-result-table');
        const ws = XLSX.utils.table_to_sheet(table);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, '退休测算结果');
        
        // 添加说明工作表
        const instructions = [
            ['退休测算结果报告 - 生成时间：' + new Date().toLocaleString()],
            [''],
            ['政策说明：'],
            ['1. 延迟退休：自2025年1月1日起实施渐进式延迟退休'],
            ['2. 最低缴费年限：自2030年1月1日起从15年逐步提高至20年'],
            ['3. 弹性退休：职工可自愿选择提前或延迟退休，最长不超过3年'],
            [''],
            ['字段说明：'],
            ['退休年龄：根据政策计算的法定退休年龄'],
            ['退休日期：考虑弹性退休后的实际退休日期'],
            ['最低缴费年限：根据退休年份确定的最低缴费年限要求'],
            ['实际缴费年限：从参加工作到退休的实际缴费时间'],
            ['补缴建议：如果实际缴费年限不足，建议的补缴方案']
        ];
        const ws2 = XLSX.utils.aoa_to_sheet(instructions);
        XLSX.utils.book_append_sheet(wb, ws2, '报告说明');
        
        XLSX.writeFile(wb, '退休测算批量报告.xlsx');
    });

    // ==================== 核心计算函数 ====================

    /**
     * 计算退休信息
     * @param {Object} data - 员工信息
     * @returns {Object} 计算结果
     */
    function calculateRetirement(data) {
        const birthDate = new Date(data.birthdate);
        const workDate = new Date(data.workdate);
        
        // 1. 确定原退休年龄和目标退休年龄
        let originalAge, targetAge, delayRate;
        
        if (data.gender === 'male') {
            originalAge = ORIGINAL_RETIREMENT_AGE.male;
            targetAge = TARGET_RETIREMENT_AGE.male;
            delayRate = DELAY_RATE.male;
        } else {
            const category = parseInt(data.femaleCategory);
            if (category === 55) {
                originalAge = ORIGINAL_RETIREMENT_AGE.female55;
                targetAge = TARGET_RETIREMENT_AGE.female55;
                delayRate = DELAY_RATE.female55;
            } else {
                originalAge = ORIGINAL_RETIREMENT_AGE.female50;
                targetAge = TARGET_RETIREMENT_AGE.female50;
                delayRate = DELAY_RATE.female50;
            }
        }
        
        // 2. 计算原退休日期
        const originalRetirementDate = new Date(birthDate);
        originalRetirementDate.setFullYear(originalRetirementDate.getFullYear() + originalAge);
        
        // 3. 计算延迟后的退休年龄和日期
        let finalRetirementAge, finalRetirementDate;
        
        if (originalRetirementDate < POLICY_START_DATE) {
            // 政策开始前已退休
            finalRetirementAge = originalAge;
            finalRetirementDate = originalRetirementDate;
        } else {
            // 计算延迟月数
            const monthsFromPolicyStart = monthDiff(POLICY_START_DATE, originalRetirementDate);
            
            // 确定延迟周期（月）
            const delayCycleMonths = delayRate === 0.25 ? 4 : 2; // 0.25表示每4个月延迟1个月
            const delayMonths = Math.floor(monthsFromPolicyStart / delayCycleMonths);
            
            // 计算延迟后的退休年龄
            finalRetirementAge = originalAge + (delayMonths / 12);
            
            // 检查是否超过目标退休年龄
            if (finalRetirementAge > targetAge) {
                finalRetirementAge = targetAge;
            }
            
            // 计算新的退休日期
            finalRetirementDate = new Date(birthDate);
            finalRetirementDate.setFullYear(birthDate.getFullYear() + Math.floor(finalRetirementAge));
            // 添加月份部分
            const monthsPart = (finalRetirementAge - Math.floor(finalRetirementAge)) * 12;
            finalRetirementDate.setMonth(birthDate.getMonth() + monthsPart);
        }
        
        // 4. 应用弹性退休
        let actualRetirementAge = finalRetirementAge + data.elastic;
        
        // 检查弹性提前退休是否低于原法定退休年龄下限
        if (data.elastic < 0) {
            const minAllowedAge = originalAge; // 原法定退休年龄
            if (actualRetirementAge < minAllowedAge) {
                // 如果提前后年龄低于原法定退休年龄，调整到原法定退休年龄
                actualRetirementAge = minAllowedAge;
                data.elastic = minAllowedAge - finalRetirementAge; // 调整弹性值
            }
        }
        
        let actualRetirementDate = new Date(finalRetirementDate);
        actualRetirementDate.setFullYear(actualRetirementDate.getFullYear() + data.elastic);
        
        // 5. 计算最低缴费年限要求
        const minYearsRequired = calculateMinYearsRequired(actualRetirementDate);
        
        // 6. 计算实际缴费年限
        const actualYears = calculateActualYears(workDate, actualRetirementDate);
        
        // 7. 计算补缴建议
        const supplementAdvice = calculateSupplementAdvice(actualYears, minYearsRequired);
        
        return {
            originalAge,
            finalRetirementAge: roundToTwo(finalRetirementAge),
            finalRetirementDate: formatDate(finalRetirementDate),
            actualRetirementAge: roundToTwo(actualRetirementAge),
            actualRetirementDate: formatDate(actualRetirementDate),
            minYearsRequired: roundToTwo(minYearsRequired),
            actualYears: roundToTwo(actualYears),
            supplementAdvice,
            targetAge,
            delayRate
        };
    }

    /**
     * 计算最低缴费年限要求
     * @param {Date} retirementDate - 退休日期
     * @returns {number} 最低缴费年限（年）
     */
    function calculateMinYearsRequired(retirementDate) {
        if (retirementDate < MIN_YEARS_START_DATE) {
            return MIN_YEARS_INITIAL;
        }
        
        // 计算从2030年到退休年份的年数
        const yearsFromStart = retirementDate.getFullYear() - MIN_YEARS_START_DATE.getFullYear();
        
        // 考虑月份：如果退休月份在1月之前，减去1年
        const monthsAdjust = retirementDate.getMonth() < MIN_YEARS_START_DATE.getMonth() ? -1 : 0;
        const effectiveYears = Math.max(0, yearsFromStart + monthsAdjust);
        
        // 计算增加的年数
        const increase = effectiveYears * MIN_YEARS_INCREASE_PER_YEAR;
        const totalYears = MIN_YEARS_INITIAL + increase;
        
        // 不超过目标值
        return Math.min(totalYears, MIN_YEARS_TARGET);
    }

    /**
     * 计算实际缴费年限
     * @param {Date} workDate - 参加工作日期
     * @param {Date} retirementDate - 退休日期
     * @returns {number} 实际缴费年限（年）
     */
    function calculateActualYears(workDate, retirementDate) {
        const months = monthDiff(workDate, retirementDate);
        return months / 12;
    }

    /**
     * 计算补缴建议
     * @param {number} actualYears - 实际缴费年限
     * @param {number} minYearsRequired - 最低要求年限
     * @returns {string} 补缴建议
     */
    function calculateSupplementAdvice(actualYears, minYearsRequired) {
        const diff = minYearsRequired - actualYears;
        
        if (diff <= 0) {
            return '无需补缴，已满足最低缴费年限要求';
        } else if (diff <= 5) {
            return `需补缴 ${roundToTwo(diff)} 年（${Math.ceil(diff * 12)} 个月），建议一次性补缴`;
        } else {
            return `需补缴 ${roundToTwo(diff)} 年（${Math.ceil(diff * 12)} 个月），建议延长缴费至满 ${roundToTwo(minYearsRequired)} 年`;
        }
    }

    /**
     * 计算两个日期之间的月数差
     * @param {Date} date1 - 开始日期
     * @param {Date} date2 - 结束日期
     * @returns {number} 月数差
     */
    function monthDiff(date1, date2) {
        const years = date2.getFullYear() - date1.getFullYear();
        const months = date2.getMonth() - date1.getMonth();
        return years * 12 + months;
    }

    /**
     * 四舍五入保留两位小数
     */
    function roundToTwo(num) {
        return Math.round(num * 100) / 100;
    }

    /**
     * 格式化日期为 YYYY年MM月DD日
     */
    function formatDate(date) {
        return `${date.getFullYear()}年${(date.getMonth() + 1).toString().padStart(2, '0')}月${date.getDate().toString().padStart(2, '0')}日`;
    }

    // ==================== 批量处理函数 ====================

    /**
     * 读取Excel文件
     */
    function readExcelFile(file) {
        return new Promise((resolve, reject) => {
            const reader = new FileReader();
            
            reader.onload = function(e) {
                try {
                    const data = new Uint8Array(e.target.result);
                    const workbook = XLSX.read(data, { type: 'array' });
                    const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                    const jsonData = XLSX.utils.sheet_to_json(firstSheet, { header: 1 });
                    
                    resolve(jsonData);
                } catch (error) {
                    reject(error);
                }
            };
            
            reader.onerror = reject;
            reader.readAsArrayBuffer(file);
        });
    }

    /**
     * 处理批量数据
     */
    function processBatchData(data) {
        const results = [];
        const errors = [];
        
        // 跳过表头行
        for (let i = 1; i < data.length; i++) {
            const row = data[i];
            if (!row || row.length < 5) continue;
            
            try {
                // 解析行数据
                const name = row[0] || `员工${i}`;
                const birthdate = row[1];
                const gender = row[2];
                const femaleCategory = row[3];
                const workdate = row[4];
                const elastic = parseInt(row[5]) || 0;
                
                // 验证必要字段
                if (!birthdate || !gender || !workdate) {
                    errors.push({ row: i + 1, name, error: '缺少必要字段' });
                    continue;
                }
                
                // 构建计算数据
                const calcData = {
                    birthdate,
                    gender: gender === '男' ? 'male' : 'female',
                    femaleCategory: femaleCategory ? femaleCategory.toString() : '55',
                    workdate,
                    elastic
                };
                
                // 计算退休信息
                const result = calculateRetirement(calcData);
                
                results.push({
                    name,
                    ...result,
                    rowIndex: i + 1
                });
                
            } catch (error) {
                errors.push({ row: i + 1, name: row[0] || `员工${i}`, error: error.message });
            }
        }
        
        return { results, errors };
    }

    /**
     * 显示批量计算结果
     */
    function displayBatchResults(batchResult) {
        const { results, errors } = batchResult;
        const batchResultDiv = document.getElementById('batch-result');
        const tableBody = document.querySelector('#batch-result-table tbody');
        
        // 更新统计信息
        document.getElementById('batch-count').textContent = results.length + errors.length;
        document.getElementById('batch-success').textContent = results.length;
        document.getElementById('batch-error').textContent = errors.length;
        
        // 清空表格
        tableBody.innerHTML = '';
        
        // 添加结果行
        results.forEach(result => {
            const row = document.createElement('tr');
            
            row.innerHTML = `
                <td>${result.name}</td>
                <td>${result.finalRetirementAge} 岁</td>
                <td>${result.actualRetirementDate}</td>
                <td>${result.minYearsRequired} 年</td>
                <td>${result.actualYears} 年</td>
                <td>${result.supplementAdvice}</td>
            `;
            
            tableBody.appendChild(row);
        });
        
        // 显示结果区域
        batchResultDiv.classList.remove('hidden');
        
        // 如果有错误，显示错误信息
        if (errors.length > 0) {
            alert(`处理完成，但有 ${errors.length} 条记录处理失败，请查看详细信息`);
            
            // 可以添加错误下载功能
            const errorBtn = document.getElementById('download-errors');
            errorBtn.onclick = () => downloadErrorReport(errors);
            errorBtn.style.display = 'block';
        } else {
            document.getElementById('download-errors').style.display = 'none';
        }
        
        // 滚动到结果区域
        batchResultDiv.scrollIntoView({ behavior: 'smooth' });
    }

    /**
     * 下载错误报告
     */
    function downloadErrorReport(errors) {
        const errorData = [['行号', '姓名', '错误信息']];
        
        errors.forEach(error => {
            errorData.push([error.row, error.name, error.error]);
        });
        
        const ws = XLSX.utils.aoa_to_sheet(errorData);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, '错误报告');
        XLSX.writeFile(wb, '退休测算错误报告.xlsx');
    }

    /**
     * 显示单人测算结果
     */
    function displaySingleResult(result) {
        document.getElementById('result-retirement-age').textContent = `${result.finalRetirementAge} 岁`;
        document.getElementById('result-retirement-date').textContent = result.finalRetirementDate;
        document.getElementById('result-actual-age').textContent = `${result.actualRetirementAge} 岁`;
        document.getElementById('result-actual-date').textContent = result.actualRetirementDate;
        document.getElementById('result-min-years').textContent = `${result.minYearsRequired} 年`;
        document.getElementById('result-actual-years').textContent = `${result.actualYears} 年`;
        document.getElementById('result-supplement').textContent = result.supplementAdvice;
    }

    // 初始化：生成模板下载链接
    generateTemplate();
});