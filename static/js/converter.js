// DOM Elements
const uploadArea = document.getElementById('uploadArea');
const fileInput = document.getElementById('fileInput');
const fileInfo = document.getElementById('fileInfo');
const fileIcon = document.getElementById('fileIcon');
const fileName = document.getElementById('fileName');
const fileSize = document.getElementById('fileSize');
const fileType = document.getElementById('fileType');
const removeBtn = document.getElementById('removeBtn');
const formatSelector = document.getElementById('formatSelector');
const formatSelect = document.getElementById('formatSelect');
const convertBtn = document.getElementById('convertBtn');
const progressContainer = document.getElementById('progressContainer');
const progressFill = document.getElementById('progressFill');
const progressText = document.getElementById('progressText');
const statusMessage = document.getElementById('statusMessage');

// State
let selectedFile = null;
let isConverting = false;

// File type icons
const fileIcons = {
    pdf: '📕',
    docx: '📘',
    doc: '📘',
    txt: '📄',
    html: '🌐',
    xlsx: '📊',
    xls: '📊',
    csv: '📈',
    json: '📋',
    jpg: '🖼️',
    jpeg: '🖼️',
    png: '🖼️',
    webp: '🖼️',
    bmp: '🖼️'
};

// Maximum file size (50MB)
const MAX_FILE_SIZE = 50 * 1024 * 1024;

// Event Listeners
uploadArea.addEventListener('click', () => fileInput.click());

uploadArea.addEventListener('dragover', handleDragOver);
uploadArea.addEventListener('dragleave', handleDragLeave);
uploadArea.addEventListener('drop', handleDrop);

fileInput.addEventListener('change', (e) => {
    const file = e.target.files[0];
    if (file) handleFile(file);
});

removeBtn.addEventListener('click', resetUpload);

formatSelect.addEventListener('change', () => {
    convertBtn.style.display = formatSelect.value ? 'flex' : 'none';
});

convertBtn.addEventListener('click', convertFile);

// Drag and Drop Handlers
function handleDragOver(e) {
    e.preventDefault();
    uploadArea.classList.add('drag-over');
}

function handleDragLeave(e) {
    e.preventDefault();
    uploadArea.classList.remove('drag-over');
}

function handleDrop(e) {
    e.preventDefault();
    uploadArea.classList.remove('drag-over');

    const file = e.dataTransfer.files[0];
    if (file) handleFile(file);
}

// File Handling
function handleFile(file) {
    // Reset previous state
    hideStatus();

    // Validate file size
    if (file.size > MAX_FILE_SIZE) {
        showStatus('File too large! Maximum size is 50MB.', 'error');
        return;
    }

    // Validate file size (not zero)
    if (file.size === 0) {
        showStatus('File is empty! Please select a valid file.', 'error');
        return;
    }

    selectedFile = file;

    // Update UI
    uploadArea.style.display = 'none';
    fileInfo.style.display = 'flex';

    // Get file extension
    const ext = getFileExtension(file.name);

    // Set file icon
    fileIcon.textContent = fileIcons[ext] || '📄';

    // Set file details
    fileName.textContent = file.name;
    fileSize.textContent = formatFileSize(file.size);
    fileType.textContent = ext.toUpperCase();

    // Detect available formats
    detectFormats(file);
}

function getFileExtension(filename) {
    return filename.split('.').pop().toLowerCase();
}

function formatFileSize(bytes) {
    if (bytes === 0) return '0 B';
    if (bytes < 1024) return bytes + ' B';
    if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(2) + ' KB';
    return (bytes / (1024 * 1024)).toFixed(2) + ' MB';
}

// Detect Available Formats
async function detectFormats(file) {
    const formData = new FormData();
    formData.append('file', file);

    try {
        const response = await fetch('/detect', {
            method: 'POST',
            body: formData
        });

        if (!response.ok) {
            throw new Error('Failed to detect file formats');
        }

        const data = await response.json();

        if (data.error) {
            showStatus(data.error, 'error');
            return;
        }

        // Populate format dropdown
        formatSelect.innerHTML = '<option value="">Select format...</option>';

        data.formats.forEach(format => {
            const option = document.createElement('option');
            option.value = format;
            option.textContent = format.toUpperCase();
            formatSelect.appendChild(option);
        });

        // Show format selector
        formatSelector.style.display = 'block';

    } catch (error) {
        console.error('Detection error:', error);
        showStatus('Failed to detect available formats. Please try again.', 'error');
    }
}

// Convert File
async function convertFile() {
    const targetFormat = formatSelect.value;

    if (!targetFormat || !selectedFile || isConverting) {
        return;
    }

    // Validate file size again before conversion
    if (selectedFile.size > MAX_FILE_SIZE) {
        showStatus('File too large! Maximum size is 50MB.', 'error');
        return;
    }

    isConverting = true;
    convertBtn.disabled = true;
    hideStatus();

    // Show progress
    progressContainer.style.display = 'block';
    progressFill.style.width = '0%';
    progressText.textContent = 'Preparing conversion...';

    // Animate progress
    animateProgress();

    const formData = new FormData();
    formData.append('file', selectedFile);
    formData.append('format', targetFormat);

    try {
        progressText.textContent = 'Converting file...';

        const response = await fetch('/convert', {
            method: 'POST',
            body: formData
        });

        if (!response.ok) {
            // Try to get error message
            const contentType = response.headers.get('content-type');
            if (contentType && contentType.includes('application/json')) {
                const errorData = await response.json();
                throw new Error(errorData.error || 'Conversion failed');
            } else {
                throw new Error(`Server error: ${response.status} ${response.statusText}`);
            }
        }

        const blob = await response.blob();

        if (blob.size === 0) {
            throw new Error('Conversion produced an empty file');
        }

        progressFill.style.width = '100%';
        progressText.textContent = 'Download ready!';

        // Download file
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = generateOutputFilename(selectedFile.name, targetFormat);
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);

        // Show success message
        setTimeout(() => {
            progressContainer.style.display = 'none';
            showStatus('✅ Conversion successful! File downloaded.', 'success');
        }, 500);

    } catch (error) {
        console.error('Conversion error:', error);
        progressContainer.style.display = 'none';

        // Format error message
        let errorMsg = error.message;

        // Handle multi-line errors
        if (errorMsg.includes('\n')) {
            showStatus('Conversion failed. See details below.', 'error');
            setTimeout(() => {
                alert(errorMsg);
            }, 100);
        } else {
            showStatus(`❌ ${errorMsg}`, 'error');
        }

    } finally {
        isConverting = false;
        convertBtn.disabled = false;
    }
}

// Progress Animation
function animateProgress() {
    let progress = 0;
    const interval = setInterval(() => {
        if (progress < 90) {
            progress += Math.random() * 15;
            if (progress > 90) progress = 90;
            progressFill.style.width = progress + '%';
        } else {
            clearInterval(interval);
        }
    }, 200);
}

// Generate Output Filename
function generateOutputFilename(originalName, targetFormat) {
    const nameWithoutExt = originalName.substring(0, originalName.lastIndexOf('.')) || originalName;
    return `${nameWithoutExt}.${targetFormat}`;
}

// Status Message
function showStatus(message, type) {
    statusMessage.textContent = message;
    statusMessage.className = `status-message ${type} show`;

    // Auto-hide success messages after 5 seconds
    if (type === 'success') {
        setTimeout(() => {
            hideStatus();
        }, 5000);
    }
}

function hideStatus() {
    statusMessage.textContent = '';
    statusMessage.className = 'status-message';
}

// Reset Upload
function resetUpload() {
    selectedFile = null;
    fileInput.value = '';

    // Reset UI
    uploadArea.style.display = 'block';
    fileInfo.style.display = 'none';
    formatSelector.style.display = 'none';
    convertBtn.style.display = 'none';
    progressContainer.style.display = 'none';

    // Clear selections
    formatSelect.innerHTML = '<option value="">Select format...</option>';

    // Hide status
    hideStatus();

    // Reset button state
    convertBtn.disabled = false;
    isConverting = false;
}

// Prevent default drag and drop on document
document.addEventListener('dragover', (e) => {
    e.preventDefault();
});

document.addEventListener('drop', (e) => {
    e.preventDefault();
});

// Handle file input keyboard access
fileInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ' ') {
        e.preventDefault();
        fileInput.click();
    }
});

// Log initialization
console.log('File Converter initialized successfully');