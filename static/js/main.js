// 報品格式轉換系統 JavaScript v2.0

let currentTaskId = null;
let bookData = null;
let selectedPublisher = null;
let selectedChannel = null;

// 初始化
document.addEventListener('DOMContentLoaded', function() {
    loadPublishers();
    loadChannels();
    initializeFileInputs();
    initializeForm();
    initializeSelects();
});

// 載入出版社列表
async function loadPublishers() {
    try {
        const response = await fetch('/api/publishers');
        const result = await response.json();
        
        if (result.success) {
            const select = document.getElementById('publisher-select');
            result.publishers.forEach(pub => {
                const option = document.createElement('option');
                option.value = pub.code;
                option.textContent = pub.name;
                option.dataset.description = pub.description;
                option.dataset.requiresWord = pub.requires_word || false;
                select.appendChild(option);
            });
        }
    } catch (error) {
        console.error('載入出版社列表失敗:', error);
    }
}

// 載入通路列表
async function loadChannels() {
    try {
        const response = await fetch('/api/channels');
        const result = await response.json();
        
        if (result.success) {
            const select = document.getElementById('channel-select');
            result.channels.forEach(ch => {
                const option = document.createElement('option');
                option.value = ch.code;
                option.textContent = ch.name + (ch.available ? '' : ' (範本缺失)');
                option.dataset.description = ch.description;
                option.disabled = !ch.available;
                select.appendChild(option);
            });
        }
    } catch (error) {
        console.error('載入通路列表失敗:', error);
    }
}

// 初始化下拉選單
function initializeSelects() {
    const publisherSelect = document.getElementById('publisher-select');
    const channelSelect = document.getElementById('channel-select');
    const excelUploadBox = document.querySelector('.upload-box:nth-child(1)');
    const wordUploadBox = document.querySelector('.upload-box:nth-child(2)');
    
    publisherSelect.addEventListener('change', function() {
        selectedPublisher = this.value;
        const description = this.options[this.selectedIndex].dataset.description;
        document.getElementById('publisher-description').textContent = description || '';
        
        // 旗標：需要Excel+Word，其他：只需要Word
        if (selectedPublisher === 'flagship') {
            excelUploadBox.style.display = 'block';
            wordUploadBox.style.display = 'block';
            document.getElementById('excel-file').required = true;
            document.getElementById('word-file').required = true;
        } else if (selectedPublisher) {
            excelUploadBox.style.display = 'none';
            wordUploadBox.style.display = 'block';
            document.getElementById('excel-file').required = false;
            document.getElementById('word-file').required = true;
            // 清除Excel文件選擇
            document.getElementById('excel-file').value = '';
            document.getElementById('excel-file-name').textContent = '';
            document.getElementById('excel-file-name').style.display = 'none';
        } else {
            excelUploadBox.style.display = 'block';
            wordUploadBox.style.display = 'block';
        }
    });
    
    channelSelect.addEventListener('change', function() {
        selectedChannel = this.value;
        const description = this.options[this.selectedIndex].dataset.description;
        document.getElementById('channel-description').textContent = description || '';
    });
    
    // 預設隱藏Excel上傳框，只顯示Word上傳框
    excelUploadBox.style.display = 'none';
    wordUploadBox.style.display = 'block';
    document.getElementById('excel-file').required = false;
    document.getElementById('word-file').required = true;
}

// 初始化檔案輸入
function initializeFileInputs() {
    const excelInput = document.getElementById('excel-file');
    const wordInput = document.getElementById('word-file');

    excelInput.addEventListener('change', function(e) {
        displayFileName(e.target, 'excel-file-name');
    });

    wordInput.addEventListener('change', function(e) {
        displayFileName(e.target, 'word-file-name');
    });
}

// 顯示檔案名稱
function displayFileName(input, displayId) {
    const display = document.getElementById(displayId);
    if (input.files.length > 0) {
        display.textContent = input.files[0].name;
        display.style.display = 'block';
    } else {
        display.textContent = '';
        display.style.display = 'none';
    }
}

// 初始化表單
function initializeForm() {
    const form = document.getElementById('upload-form');
    form.addEventListener('submit', handleUpload);

    const convertBtn = document.getElementById('convert-btn');
    convertBtn.addEventListener('click', handleConvert);
}

// 處理檔案上傳
async function handleUpload(e) {
    e.preventDefault();

    // 驗證選擇
    if (!selectedPublisher) {
        showError('請選擇出版社');
        return;
    }
    
    if (!selectedChannel) {
        showError('請選擇通路');
        return;
    }

    const excelFile = document.getElementById('excel-file').files[0];
    const wordFile = document.getElementById('word-file').files[0];

    // 旗標需要Excel+Word，其他出版社只需要Word
    if (selectedPublisher === 'flagship') {
        if (!excelFile) {
            showError('請選擇 Excel 檔案');
            return;
        }
        if (!wordFile) {
            showError('請選擇 Word 檔案');
            return;
        }
    } else {
        if (!wordFile) {
            showError('請選擇 Word 檔案');
            return;
        }
    }

    const formData = new FormData();
    formData.append('publisher', selectedPublisher);
    formData.append('channel', selectedChannel);
    if (excelFile) {
        formData.append('excel_file', excelFile);
    }
    if (wordFile) {
        formData.append('word_file', wordFile);
    }

    showLoading('上傳檔案中...');

    try {
        // 上傳檔案
        const uploadResponse = await fetch('/api/upload', {
            method: 'POST',
            body: formData
        });

        const uploadResult = await uploadResponse.json();

        if (!uploadResponse.ok) {
            throw new Error(uploadResult.error || '上傳失敗');
        }

        currentTaskId = uploadResult.task_id;

        // 解析檔案
        showLoading('解析檔案中...');
        const parseResponse = await fetch(`/api/parse/${currentTaskId}?publisher=${selectedPublisher}`);
        const parseResult = await parseResponse.json();

        if (!parseResponse.ok) {
            throw new Error(parseResult.error || '解析失敗');
        }

        bookData = parseResult.data;

        // 顯示預覽
        hideLoading();
        showPreview(bookData);

    } catch (error) {
        hideLoading();
        showError(error.message);
        console.error('錯誤:', error);
    }
}

// 顯示資料預覽
function showPreview(data) {
    // 切換到預覽區段
    document.getElementById('upload-section').classList.add('hidden');
    document.getElementById('preview-section').classList.remove('hidden');
    
    // 更新步驟指示器
    document.getElementById('step1-indicator').classList.remove('active');
    document.getElementById('step2-indicator').classList.add('active');

    // 顯示資料
    const container = document.getElementById('publisher-data');
    container.innerHTML = '';

    const importantFields = ['book_title', 'author', 'isbn', 'price', 'publish_date', 'pages', 'binding', 'size', 'color', 'supplier'];
    const fieldLabels = {
        'book_title': '書名',
        'author': '作者',
        'isbn': 'ISBN',
        'price': '定價',
        'publish_date': '出版日期',
        'pages': '頁數',
        'binding': '裝訂',
        'size': '尺寸',
        'color': '色彩',
        'supplier': '供應廠商'
    };
    
    importantFields.forEach(field => {
        if (data[field]) {
            const item = document.createElement('div');
            item.className = 'data-item';
            item.innerHTML = `
                <div class="data-label">${fieldLabels[field] || field}:</div>
                <div class="data-value">${data[field]}</div>
            `;
            container.appendChild(item);
        }
    });

    // 顯示其他欄位
    Object.keys(data).forEach(key => {
        if (!importantFields.includes(key) && key !== '_raw_data' && key !== 'description' && key !== 'full_content') {
            const item = document.createElement('div');
            item.className = 'data-item';
            item.innerHTML = `
                <div class="data-label">${key}:</div>
                <div class="data-value">${data[key]}</div>
            `;
            container.appendChild(item);
        }
    });
}

// 處理轉換
async function handleConvert() {
    if (!currentTaskId || !bookData) {
        showError('沒有可轉換的資料');
        return;
    }
    
    if (!selectedChannel) {
        showError('請選擇通路');
        return;
    }

    showLoading(`轉換為${selectedChannel}格式中...`);

    try {
        const response = await fetch(`/api/convert/${currentTaskId}`, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json'
            },
            body: JSON.stringify({ 
                data: bookData,
                channel: selectedChannel
            })
        });

        const result = await response.json();

        if (!response.ok) {
            throw new Error(result.error || '轉換失敗');
        }

        hideLoading();
        showResult(result);

    } catch (error) {
        hideLoading();
        showError(error.message);
        console.error('錯誤:', error);
    }
}

// 顯示結果
function showResult(result) {
    // 切換到結果區段
    document.getElementById('preview-section').classList.add('hidden');
    document.getElementById('result-section').classList.remove('hidden');
    
    // 更新步驟指示器
    document.getElementById('step2-indicator').classList.remove('active');
    document.getElementById('step3-indicator').classList.add('active');

    // 更新成功訊息，顯示選擇的通路名稱
    const channelSelect = document.getElementById('channel-select');
    const channelName = channelSelect.options[channelSelect.selectedIndex].textContent;
    document.getElementById('success-message').textContent = `您的檔案已成功轉換為${channelName}格式`;

    // 設定下載按鈕
    const downloadBtn = document.getElementById('download-btn');
    downloadBtn.onclick = function() {
        window.location.href = result.download_url;
    };
}

// 返回上一步
function goBack() {
    document.getElementById('preview-section').classList.add('hidden');
    document.getElementById('upload-section').classList.remove('hidden');
    
    document.getElementById('step2-indicator').classList.remove('active');
    document.getElementById('step1-indicator').classList.add('active');
}

// 重置表單
function resetForm() {
    // 清空表單
    document.getElementById('upload-form').reset();
    document.getElementById('excel-file-name').textContent = '';
    document.getElementById('word-file-name').textContent = '';
    document.getElementById('publisher-description').textContent = '';
    document.getElementById('channel-description').textContent = '';
    
    // 重置變數
    currentTaskId = null;
    bookData = null;
    selectedPublisher = null;
    selectedChannel = null;
    
    // 返回第一步
    document.getElementById('result-section').classList.add('hidden');
    document.getElementById('upload-section').classList.remove('hidden');
    
    document.getElementById('step3-indicator').classList.remove('active');
    document.getElementById('step1-indicator').classList.add('active');
}

// 顯示載入中
function showLoading(message = '處理中，請稍候...') {
    const loading = document.getElementById('loading');
    const loadingText = document.getElementById('loading-text');
    loadingText.textContent = message;
    loading.classList.remove('hidden');
}

// 隱藏載入中
function hideLoading() {
    const loading = document.getElementById('loading');
    loading.classList.add('hidden');
}

// 顯示錯誤
function showError(message) {
    const alert = document.getElementById('error-alert');
    const messageElement = document.getElementById('error-message');
    messageElement.textContent = message;
    alert.classList.remove('hidden');
    
    // 5秒後自動關閉
    setTimeout(() => {
        closeError();
    }, 5000);
}

// 關閉錯誤提示
function closeError() {
    const alert = document.getElementById('error-alert');
    alert.classList.add('hidden');
}

// 拖放功能（增強）
document.querySelectorAll('.upload-box').forEach(box => {
    box.addEventListener('dragover', (e) => {
        e.preventDefault();
        box.style.borderColor = 'var(--primary-color)';
        box.style.background = '#e8f5e9';
    });

    box.addEventListener('dragleave', (e) => {
        e.preventDefault();
        box.style.borderColor = '';
        box.style.background = '';
    });

    box.addEventListener('drop', (e) => {
        e.preventDefault();
        box.style.borderColor = '';
        box.style.background = '';

        const input = box.querySelector('input[type="file"]');
        const files = e.dataTransfer.files;
        
        if (files.length > 0) {
            input.files = files;
            const event = new Event('change');
            input.dispatchEvent(event);
        }
    });
});
