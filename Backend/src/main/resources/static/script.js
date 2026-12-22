const API_URL = "/api/pdf";

// Tool data for dynamic page loading
const toolData = {
    'merge': {
        title: 'Merge PDF files',
        description: 'Combine PDFs in the order you want with the easiest PDF merger available.',
        buttonText: 'Select PDF files',
        processText: 'Merge PDF',
        handler: mergePdf
    },
    'split': {
        title: 'Split PDF',
        description: 'Separate one page or a whole set for easy conversion into independent PDF files.',
        buttonText: 'Select PDF file',
        processText: 'Split PDF',
        handler: splitPdf
    },
    'compress': {
        title: 'Compress PDF',
        description: 'Reduce file size while optimizing for maximal PDF quality.',
        buttonText: 'Select PDF file',
        processText: 'Compress PDF',
        handler: compressPdf
    },
    'jpg-to-pdf': {
        title: 'JPG to PDF',
        description: 'Convert JPG images to PDF in seconds. Easily adjust orientation and margins.',
        buttonText: 'Select Images',
        processText: 'Convert to PDF',
        handler: uploadJpgToPdf
    },
    'summarize': {
        title: 'Summarize PDF',
        description: 'Get instant summaries and insights from your PDF documents using AI.',
        buttonText: 'Select PDF file',
        processText: 'Summarize',
        handler: summarizePdf
    },
    'pdf-to-word': { title: 'PDF to Word', description: 'Easily convert your PDF files into easy to edit DOC and DOCX documents.', buttonText: 'Select PDF file', processText: 'Convert to Word', handler: pdfToWord },
    'pdf-to-ppt': { title: 'PDF to PowerPoint', description: 'Turn your PDF files into easy to edit PPT and PPTX slideshows.', buttonText: 'Select PDF file', processText: 'Convert to PPT', handler: pdfToPpt },
    'pdf-to-excel': { title: 'PDF to Excel', description: 'Pull data straight from PDFs into Excel spreadsheets in a few short seconds.', buttonText: 'Select PDF file', processText: 'Convert to Excel', handler: pdfToExcel },
    'word-to-pdf': { title: 'Word to PDF', description: 'Make DOC and DOCX files easy to read by converting them to PDF.', buttonText: 'Select Word files', processText: 'Convert to PDF', handler: wordToPdf },
    'excel-to-pdf': { title: 'Excel to PDF', description: 'Make EXCEL spreadsheets easy to read by converting them to PDF.', buttonText: 'Select Excel files', processText: 'Convert to PDF', handler: excelToPdf },
    'edit': { title: 'Edit PDF', description: 'Add text, images, shapes or freehand annotations to a PDF document.', buttonText: 'Select PDF file', processText: 'Edit PDF', handler: openEditWorkspace },
    'pdf-to-jpg': { title: 'PDF to JPG', description: 'Extract all images from a PDF or convert each page to a JPG image.', buttonText: 'Select PDF file', processText: 'Convert to JPG', handler: pdfToJpg },
    'html-to-pdf': { title: 'HTML to PDF', description: 'Convert web pages or HTML files into high-quality PDF documents.', buttonText: 'Add HTML', processText: 'Convert to PDF', handler: openHtmlUrlModal },
    'translate': {
        title: 'Translate PDF',
        description: 'Translate your PDF documents into over 100 languages instantly.',
        buttonText: 'Select PDF file',
        processText: 'Translate',
        handler: translatePdf
    },
    'compress-image': {
        title: 'Compress Image',
        description: 'Reduce the size of your images while maintaining high quality.',
        buttonText: 'Select Image',
        processText: 'Compress Image',
        handler: compressImage
    }
};

const languages = [
    "Afrikaans", "Albanian", "Amharic", "Arabic", "Armenian", "Azerbaijani", "Basque", "Belarusian", "Bengali", "Bosnian",
    "Bulgarian", "Catalan", "Cebuano", "Chichewa", "Chinese (Simplified)", "Chinese (Traditional)", "Corsican", "Croatian", "Czech", "Danish",
    "Dutch", "English", "Esperanto", "Estonian", "Filipino", "Finnish", "French", "Frisian", "Galician", "Georgian",
    "German", "Greek", "Gujarati", "Haitian Creole", "Hausa", "Hawaiian", "Hebrew", "Hindi", "Hmong", "Hungarian",
    "Icelandic", "Igbo", "Indonesian", "Irish", "Italian", "Japanese", "Javanese", "Kannada", "Kazakh", "Khmer",
    "Kinyarwanda", "Korean", "Kurdish (Kurmanji)", "Kyrgyz", "Lao", "Latin", "Latvian", "Lithuanian", "Luxembourgish", "Macedonian",
    "Malagasy", "Malay", "Malayalam", "Maltese", "Maori", "Marathi", "Mongolian", "Myanmar (Burmese)", "Nepali", "Norwegian",
    "Odia (Oriya)", "Pashto", "Persian", "Polish", "Portuguese", "Punjabi", "Romanian", "Russian", "Samoan", "Scots Gaelic",
    "Serbian", "Sesotho", "Shona", "Sindhi", "Sinhala", "Slovak", "Slovenian", "Somali", "Spanish", "Sundanese",
    "Swahili", "Swedish", "Tajik", "Tamil", "Tatar", "Telugu", "Thai", "Turkish", "Turkmen", "Ukrainian",
    "Urdu", "Uyghur", "Uzbek", "Vietnamese", "Welsh", "Xhosa", "Yiddish", "Yoruba", "Zulu"
];

let currentTool = null;
let uploadedFiles = [];
let previewObjectUrls = [];
let processedBlob = null;
let processedFilename = null;
let fabricCanvas = null;
let pdfDoc = null;
let currentPageNum = 1;
let pageEdits = {}; // Store edits per page {pageNum: objectsJSON}

const PDFJS_WORKER_SRC = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
if (typeof pdfjsLib !== 'undefined' && pdfjsLib.GlobalWorkerOptions) {
    pdfjsLib.GlobalWorkerOptions.workerSrc = PDFJS_WORKER_SRC;
}

function escapeHtml(str) {
    return String(str || '').replace(/[&<>"']/g, ch => ({
        '&': '&amp;',
        '<': '&lt;',
        '>': '&gt;',
        '"': '&quot;',
        "'": '&#39;'
    }[ch]));
}

function formatFileSize(bytes) {
    if (!bytes && bytes !== 0) return '';
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function clearPreviewObjectUrls() {
    previewObjectUrls.forEach(url => {
        try { URL.revokeObjectURL(url); } catch (e) {}
    });
    previewObjectUrls = [];
}

function removeUploadedFile(index) {
    uploadedFiles.splice(index, 1);
    renderFileList();
}

// Force Image Compressor card if missing (Another Method)
document.addEventListener('DOMContentLoaded', () => {
    const mainGrid = document.querySelector('main.container');
    if (mainGrid && !document.getElementById('imgCompressCard')) {
        console.log("DocGenius: Injecting missing Image Compressor card...");
        const cardHtml = `
            <a href="tool.html?type=compress-image" class="card" id="imgCompressCard" style="border: 2px solid var(--primary-red); position: relative; overflow: visible;">
                <div style="position: absolute; top: -10px; right: -10px; background: var(--primary-red); color: white; padding: 4px 10px; border-radius: 20px; font-size: 10px; font-weight: 800; z-index: 10; box-shadow: 0 4px 10px rgba(229,50,45,0.4);">NEW</div>
                <div class="card-icon"><i class="fas fa-file-image" style="color: #e5322d;"></i></div>
                <div class="card-content">
                    <h3>Compress Image</h3>
                    <p>Reduce the size of your images without losing quality.</p>
                </div>
            </a>
        `;
        // Insert at the beginning of the grid
        mainGrid.insertAdjacentHTML('afterbegin', cardHtml);
    }
});

// Filter functionality for home page
if (document.querySelectorAll('.filter-btn').length > 0) {
    document.querySelectorAll('.filter-btn').forEach(btn => {
        btn.addEventListener('click', () => {
            document.querySelector('.filter-btn.active').classList.remove('active');
            btn.classList.add('active');
        });
    });
}

// Auth Functionality
const loginModal = document.getElementById('loginModal');
const googleChooserModal = document.getElementById('googleChooserModal');
const forgotPasswordModal = document.getElementById('forgotPasswordModal');
const btnLogin = document.querySelector('.btn-login');
const btnSignup = document.querySelector('.btn-signup');
const closeModalBtns = document.querySelectorAll('.close-modal');
const btnGoogle = document.querySelector('.btn-google');
const navAuth = document.getElementById('navAuth');
const userProfileContainer = document.getElementById('userProfileContainer');
const userIconBtn = document.getElementById('userIconBtn');
const userDropdown = document.getElementById('userDropdown');
const mobileMenuBtn = document.getElementById('mobileMenuBtn');

// Toast notification helper (replaces jarring browser alert dialogs)
function showToast(message, type = 'info') {
    let container = document.getElementById('toastContainer');
    if (!container) {
        container = document.createElement('div');
        container.id = 'toastContainer';
        container.className = 'toast-container';
        container.setAttribute('role', 'status');
        container.setAttribute('aria-live', 'polite');
        document.body.appendChild(container);
    }
    const toast = document.createElement('div');
    toast.className = `toast toast-${type}`;
    const icon = type === 'error' ? 'fa-exclamation-circle' : (type === 'success' ? 'fa-check-circle' : 'fa-info-circle');
    toast.innerHTML = `<i class="fas ${icon}" aria-hidden="true"></i> <span>${escapeHtml(message)}</span>`;
    container.appendChild(toast);
    requestAnimationFrame(() => toast.classList.add('show'));
    setTimeout(() => {
        toast.classList.remove('show');
        setTimeout(() => toast.remove(), 300);
    }, 3500);
}

// Mobile Menu Toggle (mouse + keyboard accessible)
if (mobileMenuBtn) {
    const toggleMobileMenu = () => {
        const navMenu = document.querySelector('.nav-menu');
        if (navMenu) {
            const isVisible = window.getComputedStyle(navMenu).display !== 'none';
            navMenu.style.display = isVisible ? 'none' : 'flex';
            navMenu.style.flexDirection = 'column';
            navMenu.style.position = 'absolute';
            navMenu.style.top = '70px';
            navMenu.style.left = '0';
            navMenu.style.width = '100%';
            navMenu.style.background = 'var(--primary-dark)';
            navMenu.style.padding = '20px';
            navMenu.style.zIndex = '1000';
            mobileMenuBtn.classList.toggle('fa-bars');
            mobileMenuBtn.classList.toggle('fa-times');
            mobileMenuBtn.setAttribute('aria-expanded', String(!isVisible));
        }
    };
    mobileMenuBtn.setAttribute('role', 'button');
    mobileMenuBtn.setAttribute('tabindex', '0');
    mobileMenuBtn.setAttribute('aria-label', 'Toggle navigation menu');
    mobileMenuBtn.setAttribute('aria-expanded', 'false');
    mobileMenuBtn.addEventListener('click', toggleMobileMenu);
    mobileMenuBtn.addEventListener('keydown', (e) => {
        if (e.key === 'Enter' || e.key === ' ') {
            e.preventDefault();
            toggleMobileMenu();
        }
    });
}
const btnLogout = document.getElementById('btnLogout');
const heroTitle = document.getElementById('heroTitle');
const heroText = document.getElementById('heroText');
const forgotLink = document.querySelector('.forgot-link');
const backToLogin = document.getElementById('backToLogin');
const forgotPasswordForm = document.getElementById('forgotPasswordForm');
const authForm = document.getElementById('authForm');
const toggleAuth = document.getElementById('toggleAuth');
const authTitle = document.getElementById('authTitle');
const authSubmitBtn = document.getElementById('authSubmitBtn');
const authFooterText = document.getElementById('authFooterText');
const htmlUrlModal = document.getElementById('htmlUrlModal');

let isLoginMode = true;

function closeAllModals() {
    [loginModal, googleChooserModal, forgotPasswordModal, htmlUrlModal].forEach(m => {
        if (m) m.style.display = 'none';
    });
}

function updateAuthModeUI() {
    if (authTitle) authTitle.textContent = isLoginMode ? 'Login to your account' : 'Create an account';
    if (authSubmitBtn) authSubmitBtn.textContent = isLoginMode ? 'Log in' : 'Sign up';
    if (authFooterText) authFooterText.textContent = isLoginMode ? "Don't have an account?" : 'Already have an account?';
    if (toggleAuth) toggleAuth.textContent = isLoginMode ? 'Create an account' : 'Log in';
}

function openAuthModal(mode = 'login') {
    isLoginMode = mode === 'login';
    updateAuthModeUI();
    closeAllModals();
    if (loginModal) loginModal.style.display = 'block';
}

if (btnLogin) btnLogin.onclick = (e) => { e.preventDefault(); openAuthModal('login'); };
if (btnSignup) btnSignup.onclick = (e) => { e.preventDefault(); openAuthModal('signup'); };

if (toggleAuth) {
    toggleAuth.onclick = (e) => {
        e.preventDefault();
        isLoginMode = !isLoginMode;
        updateAuthModeUI();
    };
}

if (authForm) {
    authForm.onsubmit = (e) => {
        e.preventDefault();
        const emailInput = document.getElementById('authEmail');
        const passwordInput = document.getElementById('authPassword');
        const email = (emailInput ? emailInput.value : '').trim();
        const password = passwordInput ? passwordInput.value : '';
        if (!email || password.length < 4) {
            showToast('Please enter a valid email and password (at least 4 characters).', 'error');
            return;
        }
        const namePart = email.split('@')[0].replace(/[._-]+/g, ' ').replace(/\b\w/g, c => c.toUpperCase());
        closeAllModals();
        window.simulateLogin(namePart || 'User', email);
        authForm.reset();
        showToast(isLoginMode ? `Welcome back, ${namePart}!` : `Account created for ${namePart}!`, 'success');
    };
}

closeModalBtns.forEach(btn => {
    btn.setAttribute('role', 'button');
    btn.setAttribute('tabindex', '0');
    btn.setAttribute('aria-label', 'Close modal');
    btn.onclick = () => closeAllModals();
    btn.onkeydown = (e) => {
        if (e.key === 'Enter' || e.key === ' ') {
            e.preventDefault();
            closeAllModals();
        }
    };
});

document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
        closeAllModals();
        if (userDropdown) userDropdown.classList.remove('active');
    }
});

// Prevent dropdown parent links and placeholder menu items from jumping to top
document.querySelectorAll('.nav-menu .dropdown > a').forEach(link => {
    link.addEventListener('click', (e) => e.preventDefault());
});
document.querySelectorAll('.user-dropdown-menu a:not(#btnLogout)').forEach(link => {
    link.addEventListener('click', (e) => {
        e.preventDefault();
        showToast(`${link.textContent.trim()} — coming soon in the full account portal.`, 'info');
    });
});
document.querySelectorAll('.use-another').forEach(el => {
    el.style.cursor = 'pointer';
    el.onclick = () => openAuthModal('login');
});
document.querySelectorAll('.chooser-footer a').forEach(link => {
    link.addEventListener('click', (e) => {
        e.preventDefault();
        showToast('DocGenius processes files temporarily and does not sell or store your documents.', 'info');
    });
});
document.querySelectorAll('.upload-area .cloud-btn').forEach(btn => {
    btn.onclick = () => showToast('Cloud import is coming soon — please select a file from your device.', 'info');
});

if (forgotLink) {
    forgotLink.onclick = (e) => {
        e.preventDefault();
        closeAllModals();
        if (forgotPasswordModal) forgotPasswordModal.style.display = 'block';
    };
}

if (backToLogin) {
    backToLogin.onclick = (e) => {
        e.preventDefault();
        openAuthModal('login');
    };
}

if (forgotPasswordForm) {
    forgotPasswordForm.onsubmit = (e) => {
        e.preventDefault();
        const email = document.getElementById('forgotEmail').value;
        showToast(`Demo mode: password reset instructions prepared for ${email}.`, 'success');
        closeAllModals();
        forgotPasswordForm.reset();
    };
}

if (btnGoogle) {
    btnGoogle.onclick = () => {
        if (loginModal) loginModal.style.display = 'none';
        if (googleChooserModal) googleChooserModal.style.display = 'block';
    };
}

window.simulateLogin = function(name, email) {
    console.log("Logged in as:", name, email);
    
    // Hide modals
    if (googleChooserModal) googleChooserModal.style.display = 'none';
    
    // Update UI to logged in state
    if (navAuth) navAuth.style.display = 'none';
    if (userProfileContainer) userProfileContainer.style.display = 'flex';
    
    // Update dropdown info
    const dropdownName = userDropdown.querySelector('.user-name');
    const dropdownEmail = userDropdown.querySelector('.user-email');
    if (dropdownName) dropdownName.textContent = name;
    if (dropdownEmail) dropdownEmail.textContent = email;
    
    // Update Hero Section
    if (heroTitle) heroTitle.textContent = `Hi ${name}, let's get started`;
    if (heroText) heroText.textContent = "Every tool you need to use PDFs, at your fingertips. All are 100% FREE and easy to use!";
    
    localStorage.setItem('docGeniusUser', JSON.stringify({ name, email }));
};

if (userIconBtn) {
    userIconBtn.onclick = (e) => {
        e.stopPropagation();
        userDropdown.classList.toggle('active');
    };
}

if (btnLogout) {
    btnLogout.onclick = (e) => {
        e.preventDefault();
        localStorage.removeItem('docGeniusUser');
        location.reload();
    };
}

// Close dropdown on click outside
window.addEventListener('click', (event) => {
    if (userDropdown && !userDropdown.contains(event.target) && event.target !== userIconBtn) {
        userDropdown.classList.remove('active');
    }
    if (event.target == loginModal) {
        loginModal.style.display = "none";
    }
    if (event.target == googleChooserModal) {
        googleChooserModal.style.display = "none";
    }
    if (event.target == forgotPasswordModal) {
        forgotPasswordModal.style.display = "none";
    }
    if (event.target == document.getElementById('htmlUrlModal')) {
        document.getElementById('htmlUrlModal').style.display = "none";
    }
});

// Check for existing login
document.addEventListener('DOMContentLoaded', () => {
    const savedUser = localStorage.getItem('docGeniusUser');
    if (savedUser) {
        const user = JSON.parse(savedUser);
        simulateLogin(user.name, user.email);
    }
});

// Tool page initialization
function initToolPage(type) {
    currentTool = type;
    const data = toolData[type];
    if (!data) return;

    const titleEl = document.getElementById('toolTitle');
    const descEl = document.getElementById('toolDescription');
    const btnTextEl = document.getElementById('buttonText');
    
    if(titleEl) titleEl.textContent = data.title;
    if(descEl) descEl.textContent = data.description;
    if(btnTextEl) btnTextEl.textContent = data.buttonText;
    document.title = `DocGenius - ${data.title}`;

    // Special handling for HTML to PDF: Show URL input + real HTML file upload
    if (type === 'html-to-pdf') {
        const urlContainer = document.getElementById('urlInputContainer');
        const uploadBtn = document.getElementById('mainUploadBtn');
        if (urlContainer) urlContainer.style.display = 'block';
        if (uploadBtn) {
            uploadBtn.style.display = 'block';
            const btnText = document.getElementById('buttonText');
            if (btnText) btnText.textContent = 'Select HTML file';
        }
        const dropText = document.querySelector('.drop-text');
        if (dropText) dropText.style.display = 'block';
    }

    // Special handling for Split PDF: Page range sidebar
    if (type === 'split') {
        const sidebarContent = document.querySelector('.sidebar-content');
        if (sidebarContent) {
            sidebarContent.innerHTML = `
                <h2 id="sidebarTitle" style="color: #fff; margin-bottom: 16px;">Split PDF</h2>
                <div class="info-box">
                    <i class="fas fa-info-circle"></i>
                    <span>Enter the pages to extract (e.g. <b>1</b>, <b>1-3</b>, or <b>1, 3, 5</b>). Leave blank to extract page 1.</span>
                </div>
                <div class="lang-group">
                    <label for="splitPagesInput">Pages to extract:</label>
                    <input type="text" id="splitPagesInput" class="lang-select" placeholder="e.g. 1-2 or 1,3" value="1">
                </div>
            `;
        }
    }

    // Special handling for Translate PDF: Custom sidebar
    if (type === 'translate') {
        const sidebarTitle = document.getElementById('sidebarTitle');
        const sidebarContent = document.querySelector('.sidebar-content');
        const processBtn = document.getElementById('processBtn');
        
        const langOptions = languages.map(lang => `<option value="${lang}">${lang}</option>`).join('');
        
        if (sidebarTitle) sidebarTitle.textContent = "Translate PDF";
        if (sidebarContent) {
            sidebarContent.innerHTML = `
                <div class="info-box">
                    <i class="fas fa-info-circle"></i>
                    <span>The accuracy of translation is increased by correctly selecting the document language.</span>
                </div>
                <div class="lang-group">
                    <label>From:</label>
                    <select id="fromLang" class="lang-select">${langOptions}</select>
                </div>
                <div class="swap-btn-container">
                    <button class="swap-btn" onclick="swapLanguages()"><i class="fas fa-exchange-alt fa-rotate-90"></i></button>
                </div>
                <div class="lang-group">
                    <label>To:</label>
                    <select id="toLang" class="lang-select">${langOptions}</select>
                </div>
                <div class="layout-section">
                    <h3>Output PDF layout:</h3>
                    <div class="layout-option active">
                        <div class="radio-circle"></div>
                        <div class="layout-text">
                            <b>Keep layout</b>
                            <p>The output PDF will keep the layout as close as possible to the original PDF. It contains all images and graphics.</p>
                        </div>
                    </div>
                </div>
            `;
            // Set default values
            document.getElementById('fromLang').value = "English";
            document.getElementById('toLang').value = "Spanish";
        }
        if (processBtn) {
            processBtn.className = 'btn-translate';
            processBtn.innerHTML = '<span>Translate PDF</span> <i class="fas fa-magic"></i>';
            processBtn.onclick = () => data.handler();
        }
    } else {
        const processBtn = document.getElementById('processBtn');
        if(processBtn) {
            processBtn.onclick = () => (currentTool === 'html-to-pdf' && uploadedFiles.length > 0) ? convertHtmlFileToPdf() : data.handler();
            const btnText = document.getElementById('processBtnText');
            if(btnText) btnText.textContent = data.processText;
            const sidebarTitle = document.getElementById('sidebarTitle');
            if(sidebarTitle) sidebarTitle.textContent = data.title;
        }
    }

    const mainUploadBtn = document.getElementById('mainUploadBtn');
    if (mainUploadBtn) {
        mainUploadBtn.onclick = () => {
            document.getElementById('toolFileInput').click();
        };
    }

    // Wire download success utility buttons (Drive, Copy Link, Dropbox, Reset)
    const dlOptionBtns = document.querySelectorAll('.download-options-grid .cloud-btn');
    if (dlOptionBtns.length >= 4) {
        dlOptionBtns[0].title = 'Save to Google Drive';
        dlOptionBtns[0].setAttribute('aria-label', 'Save to Google Drive');
        dlOptionBtns[0].onclick = () => showToast('Download the file locally and upload it to Google Drive.', 'info');
        dlOptionBtns[1].title = 'Copy page link';
        dlOptionBtns[1].setAttribute('aria-label', 'Copy page link');
        dlOptionBtns[1].onclick = async () => {
            try {
                await navigator.clipboard.writeText(window.location.href);
                showToast('Tool link copied to clipboard!', 'success');
            } catch (e) {
                showToast('Could not copy link automatically.', 'error');
            }
        };
        dlOptionBtns[2].title = 'Save to Dropbox';
        dlOptionBtns[2].setAttribute('aria-label', 'Save to Dropbox');
        dlOptionBtns[2].onclick = () => showToast('Download the file locally and upload it to Dropbox.', 'info');
        dlOptionBtns[3].title = 'Start over with another file';
        dlOptionBtns[3].setAttribute('aria-label', 'Start over with another file');
        dlOptionBtns[3].onclick = () => {
            uploadedFiles = [];
            processedBlob = null;
            processedFilename = null;
            clearPreviewObjectUrls();
            const statsEl = document.getElementById('compressionStats');
            if (statsEl) statsEl.remove();
            showStep('uploadSection');
        };
    }

    const fileInput = document.getElementById('toolFileInput');
    if(fileInput) {
        const acceptMap = {
            'merge': '.pdf,application/pdf',
            'split': '.pdf,application/pdf',
            'compress': '.pdf,application/pdf',
            'summarize': '.pdf,application/pdf',
            'translate': '.pdf,application/pdf',
            'edit': '.pdf,application/pdf',
            'pdf-to-word': '.pdf,application/pdf',
            'pdf-to-ppt': '.pdf,application/pdf',
            'pdf-to-excel': '.pdf,application/pdf',
            'pdf-to-jpg': '.pdf,application/pdf',
            'word-to-pdf': '.doc,.docx,application/msword,application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            'excel-to-pdf': '.xls,.xlsx,.csv,application/vnd.ms-excel,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            'jpg-to-pdf': 'image/*',
            'compress-image': 'image/*',
            'html-to-pdf': '.html,.htm,text/html'
        };
        if (acceptMap[type]) {
            fileInput.setAttribute('accept', acceptMap[type]);
        }
        fileInput.multiple = (type === 'merge' || type === 'jpg-to-pdf');
        fileInput.onchange = (e) => handleFileSelection(e);
    }

    const uploadArea = document.querySelector('.upload-area');
    if (uploadArea) {
        uploadArea.addEventListener('dragover', (e) => {
            e.preventDefault();
            uploadArea.classList.add('drag-over');
        });
        uploadArea.addEventListener('dragleave', () => {
            uploadArea.classList.remove('drag-over');
        });
        uploadArea.addEventListener('drop', (e) => {
            e.preventDefault();
            uploadArea.classList.remove('drag-over');
            if (e.dataTransfer && e.dataTransfer.files.length > 0) {
                handleFilesAdded(Array.from(e.dataTransfer.files));
            }
        });
    }

    const downloadBtn = document.getElementById('downloadBtn');
    if(downloadBtn) {
        downloadBtn.onclick = () => downloadResult();
    }
}

function previewWebsiteUrl() {
    const urlInput = document.getElementById('websiteUrlInput');
    let url = (urlInput ? urlInput.value : '').trim();
    if (!url) {
        showToast("Please enter a valid website URL.", "error");
        return;
    }

    if (!url.startsWith('http://') && !url.startsWith('https://')) {
        url = 'https://' + url;
    }

    showStep('htmlWorkspaceSection');
    initHtmlWorkspace(url);
}

function handleFilesAdded(files) {
    if (!files || files.length === 0) return;
    if (currentTool === 'merge' || currentTool === 'jpg-to-pdf') {
        uploadedFiles = [...uploadedFiles, ...files];
    } else {
        uploadedFiles = [files[0]];
    }
    showStep('previewSection');
    renderFileList();
}

function handleFileSelection(event) {
    const files = Array.from(event.target.files || []);
    if (files.length === 0) return;
    handleFilesAdded(files);
    event.target.value = '';
}

function renderPdfPreview(file, container, fileUrl) {
    if (typeof pdfjsLib === 'undefined') {
        container.innerHTML = `<iframe src="${fileUrl}" class="preview-iframe"></iframe>`;
        return;
    }
    pdfjsLib.GlobalWorkerOptions.workerSrc = PDFJS_WORKER_SRC;
    const loadingEl = document.createElement('div');
    loadingEl.className = 'preview-loading';
    loadingEl.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Loading PDF preview...';
    container.appendChild(loadingEl);

    file.arrayBuffer().then(arrayBuffer => {
        return pdfjsLib.getDocument({ data: arrayBuffer }).promise;
    }).then(doc => {
        return doc.getPage(1).then(page => ({ doc, page }));
    }).then(({ doc, page }) => {
        const desiredWidth = Math.min(container.clientWidth || 700, 760);
        const baseViewport = page.getViewport({ scale: 1 });
        const scale = Math.max(0.5, Math.min(desiredWidth / baseViewport.width, 1.8));
        const viewport = page.getViewport({ scale });

        const canvas = document.createElement('canvas');
        canvas.className = 'preview-pdf-canvas';
        canvas.width = viewport.width;
        canvas.height = viewport.height;

        const badge = document.createElement('div');
        badge.className = 'preview-page-badge';
        badge.textContent = doc.numPages === 1 ? '1 page' : `${doc.numPages} pages (showing page 1)`;

        container.innerHTML = '';
        container.appendChild(canvas);
        container.appendChild(badge);

        return page.render({ canvasContext: canvas.getContext('2d'), viewport }).promise;
    }).catch(err => {
        console.warn('PDF.js preview failed, falling back to iframe:', err);
        container.innerHTML = `<iframe src="${fileUrl}" class="preview-iframe"></iframe>`;
    });
}

function renderFileList() {
    const fileList = document.getElementById('filePreviewList');
    if(!fileList) return;
    clearPreviewObjectUrls();
    fileList.innerHTML = '';

    if (uploadedFiles.length === 0) {
        showStep('uploadSection');
        return;
    }

    uploadedFiles.forEach((file, index) => {
        const div = document.createElement('div');
        div.className = 'file-item';

        const fileUrl = URL.createObjectURL(file);
        previewObjectUrls.push(fileUrl);

        const lowerName = (file.name || '').toLowerCase();
        const type = (file.type || '').toLowerCase();
        const safeName = escapeHtml(file.name);
        const sizeLabel = formatFileSize(file.size);

        const isImage = type.startsWith('image/') || /\.(jpg|jpeg|png|gif|webp|bmp)$/.test(lowerName);
        const isPdf = type === 'application/pdf' || lowerName.endsWith('.pdf');
        const isHtml = type === 'text/html' || /\.(html|htm)$/.test(lowerName);
        const isWord = /\.(doc|docx)$/.test(lowerName) || type.includes('wordprocessingml') || type === 'application/msword';
        const isExcel = /\.(xls|xlsx|csv)$/.test(lowerName) || type.includes('spreadsheetml') || type === 'application/vnd.ms-excel';
        const isPpt = /\.(ppt|pptx)$/.test(lowerName) || type.includes('presentationml');

        let headerIcon = 'fa-file';
        if (isPdf) headerIcon = 'fa-file-pdf';
        else if (isImage) headerIcon = 'fa-file-image';
        else if (isWord) headerIcon = 'fa-file-word';
        else if (isExcel) headerIcon = 'fa-file-excel';
        else if (isPpt) headerIcon = 'fa-file-powerpoint';
        else if (isHtml) headerIcon = 'fa-file-code';

        const header = document.createElement('div');
        header.className = 'file-preview-header';
        header.innerHTML = `
            <span class="file-name" title="${safeName}"><i class="fas ${headerIcon}"></i> ${safeName} <small class="file-size">(${sizeLabel})</small></span>
            <button type="button" class="file-remove-btn" title="Remove file"><i class="fas fa-trash"></i></button>
        `;
        header.querySelector('.file-remove-btn').onclick = () => removeUploadedFile(index);
        div.appendChild(header);

        const body = document.createElement('div');
        body.className = 'file-preview-body';

        if (isImage) {
            const img = document.createElement('img');
            img.src = fileUrl;
            img.alt = file.name;
            img.className = 'preview-image';
            body.appendChild(img);
        } else if (isPdf) {
            renderPdfPreview(file, body, fileUrl);
        } else if (isHtml) {
            const iframe = document.createElement('iframe');
            iframe.src = fileUrl;
            iframe.setAttribute('sandbox', '');
            iframe.className = 'preview-iframe';
            body.appendChild(iframe);
        } else {
            let iconClass = 'fa-file-alt';
            let iconColor = '#60a5fa';
            let typeLabel = 'Document';
            if (isWord) { iconClass = 'fa-file-word'; iconColor = '#2563eb'; typeLabel = 'Word Document'; }
            else if (isExcel) { iconClass = 'fa-file-excel'; iconColor = '#16a34a'; typeLabel = 'Excel Spreadsheet'; }
            else if (isPpt) { iconClass = 'fa-file-powerpoint'; iconColor = '#ea580c'; typeLabel = 'PowerPoint Presentation'; }

            body.innerHTML = `
                <div class="doc-placeholder-preview">
                    <i class="fas ${iconClass}" style="color: ${iconColor};"></i>
                    <div class="doc-placeholder-name">${safeName}</div>
                    <div class="doc-placeholder-meta">${typeLabel} &bull; ${sizeLabel}</div>
                    <span class="doc-ready-badge"><i class="fas fa-check-circle"></i> Ready to process</span>
                </div>
            `;
        }

        div.appendChild(body);
        fileList.appendChild(div);
    });
}

function showStep(stepId) {
    document.querySelectorAll('.tool-section').forEach(section => {
        section.classList.remove('active');
    });
    const nextStep = document.getElementById(stepId);
    if(nextStep) nextStep.classList.add('active');
}

function extractFilenameFromHeader(disposition) {
    if (!disposition) return null;
    const match = disposition.match(/filename\*?=(?:UTF-8'')?"?([^";\r\n]+)"?/i);
    return match ? decodeURIComponent(match[1].trim()) : null;
}

function downloadResult() {
    if (!processedBlob || processedBlob.size === 0) {
        alert("No processed file available for download.");
        return;
    }
    const url = window.URL.createObjectURL(processedBlob);
    const a = document.createElement('a');
    a.href = url;
    
    const mimeType = (processedBlob.type || '').split(';')[0].trim().toLowerCase();
    const mimeToExt = {
        'application/pdf': 'pdf',
        'image/jpeg': 'jpg',
        'image/jpg': 'jpg',
        'image/png': 'png',
        'image/webp': 'webp',
        'image/gif': 'gif',
        'text/plain': 'txt',
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document': 'docx',
        'application/vnd.openxmlformats-officedocument.presentationml.presentation': 'pptx',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': 'xlsx',
        'application/zip': 'zip'
    };
    const toolToExt = {
        'compress-image': 'jpg',
        'pdf-to-word': 'docx',
        'pdf-to-ppt': 'pptx',
        'pdf-to-excel': 'xlsx',
        'pdf-to-jpg': 'zip'
    };
    const extension = mimeToExt[mimeType] || toolToExt[currentTool] || 'pdf';
    
    a.download = processedFilename || `DocGenius_${currentTool}_${Date.now()}.${extension}`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => window.URL.revokeObjectURL(url), 1000);
}

async function handleResponse(response, successMessage, downloadBtnHtml, originalSizeBytes) {
    if (response.ok) {
        const blob = await response.blob();
        if (!blob || blob.size === 0) {
            showToast("The server returned an empty file. Please try another document.", "error");
            showStep('previewSection');
            return;
        }
        processedBlob = blob;
        const headerFilename = extractFilenameFromHeader(response.headers.get('Content-Disposition'));
        processedFilename = headerFilename || null;
        document.getElementById('downloadTitle').textContent = successMessage;

        const oldStats = document.getElementById('compressionStats');
        if (oldStats) oldStats.remove();
        if (originalSizeBytes && originalSizeBytes > 0) {
            const diffPct = Math.round((1 - blob.size / originalSizeBytes) * 100);
            const stats = document.createElement('p');
            stats.id = 'compressionStats';
            stats.className = 'compression-stats';
            stats.textContent = diffPct > 0
                ? `${formatFileSize(originalSizeBytes)} → ${formatFileSize(blob.size)} (saved ${diffPct}%)`
                : `Original: ${formatFileSize(originalSizeBytes)} • Optimized: ${formatFileSize(blob.size)}`;
            const dlTitle = document.getElementById('downloadTitle');
            if (dlTitle && dlTitle.parentNode) dlTitle.insertAdjacentElement('afterend', stats);
        }

        const dlBtn = document.getElementById('downloadBtn');
        if (dlBtn) {
            dlBtn.innerHTML = downloadBtnHtml || '<i class="fas fa-download"></i> Download PDF';
        }
        showStep('downloadSection');
    } else {
        const errorText = await response.text();
        showToast(errorText || "Processing failed", "error");
        showStep('previewSection');
    }
}

// Edit PDF Workspace Logic
async function openEditWorkspace() {
    if (uploadedFiles.length === 0) {
        alert("Please upload a PDF first.");
        return;
    }

    showStep('loadingSection');
    document.getElementById('loadingTitle').textContent = "Preparing PDF Editor...";

    const file = uploadedFiles[0];
    const arrayBuffer = await file.arrayBuffer();
    
    try {
        pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
        pdfDoc = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
        
        showStep('editWorkspaceSection');
        initFabricCanvas();
        await renderThumbnails();
        await loadPage(1);
        setupEditEventListeners();
    } catch (error) {
        console.error("Editor error:", error);
        alert("Could not load PDF editor.");
        showStep('uploadSection');
    }
}

function initFabricCanvas() {
    if (fabricCanvas) fabricCanvas.dispose();

    fabricCanvas = new fabric.Canvas('pdfCanvas', {
        preserveObjectStacking: true
    });
    fabricCanvas.freeDrawingBrush.color = '#e5322d';
    fabricCanvas.freeDrawingBrush.width = 3;

    fabricCanvas.on('selection:created', updateToolbarStyles);
    fabricCanvas.on('selection:updated', updateToolbarStyles);
    fabricCanvas.on('selection:cleared', () => {
        const sc = document.getElementById('styleControls');
        if (sc) sc.style.display = 'none';
    });
    fabricCanvas.on('object:added', refreshLayersList);
    fabricCanvas.on('object:removed', refreshLayersList);
    fabricCanvas.on('object:modified', refreshLayersList);
}

function setActiveEditTool(toolBtnId) {
    ['toolSelect', 'toolText', 'toolImage', 'toolDraw', 'toolShape'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.classList.toggle('active', id === toolBtnId);
    });
}

function refreshLayersList() {
    const layersList = document.getElementById('layersList');
    if (!layersList || !fabricCanvas) return;
    layersList.innerHTML = '';

    const objects = fabricCanvas.getObjects();
    if (objects.length === 0) {
        layersList.innerHTML = '<div class="layers-empty">No edits on this page yet. Use the toolbar above to add text, drawings, shapes, or images.</div>';
        return;
    }

    for (let i = objects.length - 1; i >= 0; i--) {
        const obj = objects[i];
        let icon = 'fa-shapes';
        let label = 'Shape';
        if (obj.type === 'i-text' || obj.type === 'text') {
            icon = 'fa-font';
            label = (obj.text || 'Text').slice(0, 22);
        } else if (obj.type === 'image') {
            icon = 'fa-image';
            label = 'Image';
        } else if (obj.type === 'path') {
            icon = 'fa-pencil-alt';
            label = 'Drawing';
        } else if (obj.type === 'rect') {
            icon = 'fa-square';
            label = 'Rectangle';
        } else if (obj.type === 'circle') {
            icon = 'fa-circle';
            label = 'Circle';
        }

        const item = document.createElement('div');
        item.className = 'layer-item';
        item.innerHTML = `
            <div class="layer-icon"><i class="fas ${icon}"></i></div>
            <div class="layer-text">${escapeHtml(label)}</div>
            <div class="layer-actions">
                <i class="fas fa-arrow-up" title="Bring forward" aria-label="Bring forward"></i>
                <i class="fas fa-arrow-down" title="Send backward" aria-label="Send backward"></i>
                <i class="fas fa-trash" title="Delete layer" aria-label="Delete layer"></i>
            </div>
        `;
        item.onclick = (e) => {
            if (e.target.closest('.layer-actions')) return;
            fabricCanvas.setActiveObject(obj);
            fabricCanvas.renderAll();
        };
        const actions = item.querySelectorAll('.layer-actions i');
        actions[0].onclick = () => { fabricCanvas.bringForward(obj); fabricCanvas.renderAll(); refreshLayersList(); };
        actions[1].onclick = () => { fabricCanvas.sendBackwards(obj); fabricCanvas.renderAll(); refreshLayersList(); };
        actions[2].onclick = () => { fabricCanvas.remove(obj); fabricCanvas.discardActiveObject().renderAll(); };
        layersList.appendChild(item);
    }
}

async function renderThumbnails() {
    const sidebar = document.getElementById('editPagesSidebar');
    sidebar.innerHTML = '';

    for (let i = 1; i <= pdfDoc.numPages; i++) {
        const page = await pdfDoc.getPage(i);
        const viewport = page.getViewport({ scale: 0.2 });
        const canvas = document.createElement('canvas');
        const context = canvas.getContext('2d');
        canvas.height = viewport.height;
        canvas.width = viewport.width;

        await page.render({ canvasContext: context, viewport: viewport }).promise;

        const thumb = document.createElement('div');
        thumb.className = `page-thumb ${i === 1 ? 'active' : ''}`;
        thumb.dataset.page = i;
        thumb.onclick = () => loadPage(i);
        thumb.appendChild(canvas);
        
        const num = document.createElement('div');
        num.className = 'page-number';
        num.textContent = `Page ${i}`;
        thumb.appendChild(num);
        
        sidebar.appendChild(thumb);
    }
}

let isFirstPageLoad = true;
let editShapeToggle = 0;
let editPageDimensions = {};

async function loadPage(pageNum) {
    // Save current page edits (skip before initial page load)
    if (fabricCanvas && !isFirstPageLoad) {
        pageEdits[currentPageNum] = fabricCanvas.toJSON();
    }
    isFirstPageLoad = false;

    currentPageNum = pageNum;
    fabricCanvas.isDrawingMode = false;
    setActiveEditTool('toolSelect');

    // Update thumbnail selection
    document.querySelectorAll('.page-thumb').forEach(t => {
        t.classList.toggle('active', parseInt(t.dataset.page) === pageNum);
    });

    const page = await pdfDoc.getPage(pageNum);
    const viewport = page.getViewport({ scale: 1.5 });
    editPageDimensions[pageNum] = { width: viewport.width, height: viewport.height };

    // Render PDF page onto temporary canvas
    const bgCanvas = document.createElement('canvas');
    bgCanvas.height = viewport.height;
    bgCanvas.width = viewport.width;
    await page.render({ canvasContext: bgCanvas.getContext('2d'), viewport }).promise;
    const bgDataUrl = bgCanvas.toDataURL();

    fabricCanvas.clear();
    fabricCanvas.setHeight(viewport.height);
    fabricCanvas.setWidth(viewport.width);

    const applyBg = () => {
        fabric.Image.fromURL(bgDataUrl, (img) => {
            fabricCanvas.setBackgroundImage(img, () => {
                fabricCanvas.renderAll();
                refreshLayersList();
            }, {
                scaleX: viewport.width / img.width,
                scaleY: viewport.height / img.height
            });
        });
    };

    if (pageEdits[pageNum]) {
        fabricCanvas.loadFromJSON(pageEdits[pageNum], () => {
            applyBg();
        });
    } else {
        applyBg();
    }
}

function setupEditEventListeners() {
    isFirstPageLoad = false;
    const toolSelect = document.getElementById('toolSelect');
    if (toolSelect) {
        toolSelect.onclick = () => {
            fabricCanvas.isDrawingMode = false;
            setActiveEditTool('toolSelect');
        };
    }

    document.getElementById('toolText').onclick = () => {
        fabricCanvas.isDrawingMode = false;
        setActiveEditTool('toolText');
        const text = new fabric.IText('Double-click to edit', {
            left: 80,
            top: 80,
            fontFamily: document.getElementById('fontFamily').value || 'Arial',
            fontSize: parseInt(document.getElementById('fontSize').value) || 24,
            fill: document.getElementById('textColor').value || '#000000'
        });
        fabricCanvas.add(text);
        fabricCanvas.setActiveObject(text);
        fabricCanvas.renderAll();
    };

    const toolDraw = document.getElementById('toolDraw');
    if (toolDraw) {
        toolDraw.onclick = () => {
            fabricCanvas.isDrawingMode = true;
            fabricCanvas.freeDrawingBrush.color = document.getElementById('textColor').value || '#e5322d';
            fabricCanvas.freeDrawingBrush.width = 3;
            setActiveEditTool('toolDraw');
            showToast('Freehand drawing enabled — drag on the PDF to draw.', 'info');
        };
    }

    const toolShape = document.getElementById('toolShape');
    if (toolShape) {
        toolShape.onclick = () => {
            fabricCanvas.isDrawingMode = false;
            setActiveEditTool('toolShape');
            const color = document.getElementById('textColor').value || '#e5322d';
            let shape;
            if (editShapeToggle % 2 === 0) {
                shape = new fabric.Rect({
                    left: 100,
                    top: 100,
                    width: 140,
                    height: 80,
                    fill: 'transparent',
                    stroke: color,
                    strokeWidth: 3
                });
            } else {
                shape = new fabric.Circle({
                    left: 120,
                    top: 120,
                    radius: 45,
                    fill: 'transparent',
                    stroke: color,
                    strokeWidth: 3
                });
            }
            editShapeToggle++;
            fabricCanvas.add(shape);
            fabricCanvas.setActiveObject(shape);
            fabricCanvas.renderAll();
        };
    }

    document.getElementById('toolDelete').onclick = () => {
        const activeObjects = fabricCanvas.getActiveObjects();
        if (activeObjects.length === 0) {
            showToast('Select an item on the page to delete.', 'info');
            return;
        }
        fabricCanvas.remove(...activeObjects);
        fabricCanvas.discardActiveObject().renderAll();
    };

    document.getElementById('toolImage').onclick = () => {
        fabricCanvas.isDrawingMode = false;
        setActiveEditTool('toolImage');
        document.getElementById('imageUploadInput').click();
    };

    document.getElementById('imageUploadInput').onchange = (e) => {
        const file = e.target.files[0];
        if (!file) return;
        const reader = new FileReader();
        reader.onload = (f) => {
            fabric.Image.fromURL(f.target.result, (img) => {
                img.scaleToWidth(Math.min(220, fabricCanvas.getWidth() * 0.4));
                img.set({ left: 80, top: 80 });
                fabricCanvas.add(img);
                fabricCanvas.setActiveObject(img);
                fabricCanvas.renderAll();
            });
        };
        reader.readAsDataURL(file);
        e.target.value = '';
    };

    document.getElementById('saveEditBtn').onclick = saveAllEdits;

    // Style updates
    document.getElementById('fontFamily').onchange = (e) => {
        const obj = fabricCanvas.getActiveObject();
        if (obj && obj.set) {
            obj.set('fontFamily', e.target.value);
            fabricCanvas.renderAll();
        }
    };

    document.getElementById('fontSize').onchange = (e) => {
        const obj = fabricCanvas.getActiveObject();
        if (obj && obj.set) {
            obj.set('fontSize', parseInt(e.target.value));
            fabricCanvas.renderAll();
        }
    };

    document.getElementById('textColor').oninput = (e) => {
        fabricCanvas.freeDrawingBrush.color = e.target.value;
        const obj = fabricCanvas.getActiveObject();
        if (obj && obj.set) {
            if (obj.type === 'rect' || obj.type === 'circle' || obj.type === 'path') {
                obj.set('stroke', e.target.value);
            } else {
                obj.set('fill', e.target.value);
            }
            fabricCanvas.renderAll();
        }
    };

    const btnBold = document.getElementById('btnBold');
    if (btnBold) {
        btnBold.onclick = () => {
            const obj = fabricCanvas.getActiveObject();
            if (obj && (obj.type === 'i-text' || obj.type === 'text')) {
                const isBold = obj.fontWeight === 'bold';
                obj.set('fontWeight', isBold ? 'normal' : 'bold');
                btnBold.classList.toggle('active', !isBold);
                fabricCanvas.renderAll();
            }
        };
    }

    const btnItalic = document.getElementById('btnItalic');
    if (btnItalic) {
        btnItalic.onclick = () => {
            const obj = fabricCanvas.getActiveObject();
            if (obj && (obj.type === 'i-text' || obj.type === 'text')) {
                const isItalic = obj.fontStyle === 'italic';
                obj.set('fontStyle', isItalic ? 'normal' : 'italic');
                btnItalic.classList.toggle('active', !isItalic);
                fabricCanvas.renderAll();
            }
        };
    }
}

function updateToolbarStyles() {
    const obj = fabricCanvas.getActiveObject();
    const sc = document.getElementById('styleControls');
    if (obj && (obj.type === 'i-text' || obj.type === 'text')) {
        sc.style.display = 'flex';
        document.getElementById('fontFamily').value = obj.fontFamily || 'Arial';
        document.getElementById('fontSize').value = obj.fontSize || 24;
        document.getElementById('textColor').value = obj.fill || '#000000';
        const btnBold = document.getElementById('btnBold');
        const btnItalic = document.getElementById('btnItalic');
        if (btnBold) btnBold.classList.toggle('active', obj.fontWeight === 'bold');
        if (btnItalic) btnItalic.classList.toggle('active', obj.fontStyle === 'italic');
    } else {
        sc.style.display = 'none';
    }
}

function renderObjectsToOverlayBlob(pageJson, width, height) {
    return new Promise((resolve) => {
        const tempEl = document.createElement('canvas');
        tempEl.width = width;
        tempEl.height = height;
        const tempCanvas = new fabric.StaticCanvas(tempEl, {
            width,
            height,
            backgroundColor: 'rgba(0,0,0,0)'
        });
        const cleanJson = { objects: pageJson.objects || [], background: null };
        tempCanvas.loadFromJSON(cleanJson, () => {
            tempCanvas.backgroundImage = null;
            tempCanvas.renderAll();
            tempEl.toBlob((blob) => {
                tempCanvas.dispose();
                resolve(blob);
            }, 'image/png');
        });
    });
}

async function saveAllEdits() {
    // Save current page edits first
    if (fabricCanvas) {
        pageEdits[currentPageNum] = fabricCanvas.toJSON();
    }

    showStep('loadingSection');
    document.getElementById('loadingTitle').textContent = "Applying changes to PDF...";

    const formData = new FormData();
    formData.append("file", uploadedFiles[0]);

    const overlayPageNums = [];
    for (const pageNumStr of Object.keys(pageEdits)) {
        const json = pageEdits[pageNumStr];
        if (!json || !json.objects || json.objects.length === 0) continue;
        const pageNum = parseInt(pageNumStr, 10);
        const dims = editPageDimensions[pageNum] || { width: fabricCanvas.getWidth(), height: fabricCanvas.getHeight() };
        const blob = await renderObjectsToOverlayBlob(json, dims.width, dims.height);
        if (blob && blob.size > 0) {
            overlayPageNums.push(pageNum);
            formData.append("overlays", blob, `overlay_page_${pageNum}.png`);
        }
    }
    formData.append("overlayPages", overlayPageNums.join(","));
    formData.append("edits", JSON.stringify({ pages: overlayPageNums }));

    try {
        const response = await fetch(`${API_URL}/save-edit`, {
            method: "POST",
            body: formData
        });
        await handleResponse(response, "Changes have been saved successfully");
    } catch (error) {
        showToast("Network error: " + error.message, "error");
        showStep('editWorkspaceSection');
    }
}

async function uploadJpgToPdf() {
    showStep('loadingSection');
    document.getElementById('loadingTitle').textContent = "Converting Images to PDF...";
    const formData = new FormData();
    uploadedFiles.forEach(file => formData.append("files", file));
    
    try {
        const response = await fetch(`${API_URL}/jpg-to-pdf`, {
            method: "POST",
            body: formData
        });
        await handleResponse(response, "Images have been converted to PDF");
    } catch (error) {
        alert("Network error: " + error.message);
        showStep('previewSection');
    }
}

async function pdfToWord() {
    showStep('loadingSection');
    document.getElementById('loadingTitle').textContent = "Converting PDF to Word...";
    const formData = new FormData();
    formData.append("file", uploadedFiles[0]);
    
    try {
        const response = await fetch(`${API_URL}/pdf-to-word`, {
            method: "POST",
            body: formData
        });
        await handleResponse(response, "PDF has been converted to Word", '<i class="fas fa-download"></i> Download Word File (DOCX)');
    } catch (error) {
        alert("Network error: " + error.message);
        showStep('previewSection');
    }
}

async function pdfToPpt() {
    showStep('loadingSection');
    document.getElementById('loadingTitle').textContent = "Converting PDF to PowerPoint...";
    const formData = new FormData();
    formData.append("file", uploadedFiles[0]);
    
    try {
        const response = await fetch(`${API_URL}/pdf-to-ppt`, {
            method: "POST",
            body: formData
        });
        await handleResponse(response, "PDF has been converted to PowerPoint", '<i class="fas fa-download"></i> Download PowerPoint File (PPTX)');
    } catch (error) {
        alert("Network error: " + error.message);
        showStep('previewSection');
    }
}

async function pdfToExcel() {
    showStep('loadingSection');
    document.getElementById('loadingTitle').textContent = "Converting PDF to Excel...";
    const formData = new FormData();
    formData.append("file", uploadedFiles[0]);
    
    try {
        const response = await fetch(`${API_URL}/pdf-to-excel`, {
            method: "POST",
            body: formData
        });
        await handleResponse(response, "PDF has been converted to Excel", '<i class="fas fa-download"></i> Download Excel File (XLSX)');
    } catch (error) {
        alert("Network error: " + error.message);
        showStep('previewSection');
    }
}

async function pdfToJpg() {
    showStep('loadingSection');
    document.getElementById('loadingTitle').textContent = "Converting PDF to JPG...";
    const formData = new FormData();
    formData.append("file", uploadedFiles[0]);
    
    try {
        const response = await fetch(`${API_URL}/pdf-to-jpg`, {
            method: "POST",
            body: formData
        });
        await handleResponse(response, "PDF has been converted to JPG images", '<i class="fas fa-download"></i> Download ZIP of JPGs');
    } catch (error) {
        alert("Network error: " + error.message);
        showStep('previewSection');
    }
}

async function wordToPdf() {
    showStep('loadingSection');
    document.getElementById('loadingTitle').textContent = "Converting Word to PDF...";
    const formData = new FormData();
    formData.append("file", uploadedFiles[0]);
    
    try {
        const response = await fetch(`${API_URL}/word-to-pdf`, {
            method: "POST",
            body: formData
        });
        await handleResponse(response, "Word document has been converted to PDF");
    } catch (error) {
        alert("Network error: " + error.message);
        showStep('previewSection');
    }
}

async function excelToPdf() {
    showStep('loadingSection');
    document.getElementById('loadingTitle').textContent = "Converting Excel to PDF...";
    const formData = new FormData();
    formData.append("file", uploadedFiles[0]);
    
    try {
        const response = await fetch(`${API_URL}/excel-to-pdf`, {
            method: "POST",
            body: formData
        });
        await handleResponse(response, "Excel spreadsheet has been converted to PDF");
    } catch (error) {
        showToast("Network error: " + error.message, "error");
        showStep('previewSection');
    }
}

async function mergePdf() {
    showStep('loadingSection');
    document.getElementById('loadingTitle').textContent = "Merging PDF files...";
    const formData = new FormData();
    uploadedFiles.forEach(file => formData.append("files", file));
    
    try {
        const response = await fetch(`${API_URL}/merge`, {
            method: "POST",
            body: formData
        });
        await handleResponse(response, "PDFs have been merged successfully");
    } catch (error) {
        showToast("Network error: " + error.message, "error");
        showStep('previewSection');
    }
}

async function splitPdf() {
    showStep('loadingSection');
    document.getElementById('loadingTitle').textContent = "Splitting PDF...";
    const formData = new FormData();
    formData.append("file", uploadedFiles[0]);
    const pagesInput = document.getElementById('splitPagesInput');
    if (pagesInput && pagesInput.value.trim()) {
        formData.append("pages", pagesInput.value.trim());
    }
    
    try {
        const response = await fetch(`${API_URL}/split`, {
            method: "POST",
            body: formData
        });
        await handleResponse(response, "PDF has been split successfully");
    } catch (error) {
        showToast("Network error: " + error.message, "error");
        showStep('previewSection');
    }
}

async function compressPdf() {
    showStep('loadingSection');
    document.getElementById('loadingTitle').textContent = "Compressing PDF...";
    const originalSize = uploadedFiles[0] ? uploadedFiles[0].size : 0;
    const formData = new FormData();
    formData.append("file", uploadedFiles[0]);
    
    try {
        const response = await fetch(`${API_URL}/compress`, {
            method: "POST",
            body: formData
        });
        await handleResponse(response, "PDF has been compressed successfully", '<i class="fas fa-download"></i> Download Compressed PDF', originalSize);
    } catch (error) {
        showToast("Network error: " + error.message, "error");
        showStep('previewSection');
    }
}

async function summarizePdf() {
    if (uploadedFiles.length === 0) return;

    showStep('loadingSection');
    document.getElementById('loadingTitle').textContent = "Analyzing every page of your PDF...";
    
    const pdfForm = new FormData();
    pdfForm.append("file", uploadedFiles[0]);
    const detailsForm = new FormData();
    detailsForm.append("file", uploadedFiles[0]);
    
    try {
        const [response, detailsResponse] = await Promise.all([
            fetch(`${API_URL}/summarize`, { method: "POST", body: pdfForm }),
            fetch(`${API_URL}/summarize-details`, { method: "POST", body: detailsForm })
        ]);
        
        if (response.ok) {
            processedBlob = await response.blob();
            processedFilename = "detailed_summary.pdf";
            let details = null;
            if (detailsResponse.ok) {
                try { details = await detailsResponse.json(); } catch (e) {}
            }
            showStep('summaryWorkspaceSection');
            renderSummaryView(uploadedFiles[0], details);
        } else {
            const errorText = await response.text();
            showToast(errorText || "Summarization failed", "error");
            showStep('previewSection');
        }
    } catch (error) {
        showToast("Network error: " + error.message, "error");
        showStep('previewSection');
    }
}

async function convertHtmlFileToPdf() {
    if (uploadedFiles.length === 0) return;
    showStep('loadingSection');
    document.getElementById('loadingTitle').textContent = "Converting HTML file to PDF...";
    const formData = new FormData();
    formData.append("file", uploadedFiles[0]);

    try {
        const response = await fetch(`${API_URL}/html-file-to-pdf`, {
            method: "POST",
            body: formData
        });
        await handleResponse(response, "HTML file has been converted to PDF");
    } catch (error) {
        showToast("Network error: " + error.message, "error");
        showStep('previewSection');
    }
}

async function renderSummaryView(file, details) {
    const arrayBuffer = await file.arrayBuffer();
    pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
    
    let pdfDoc = null;
    let pageNum = 1;
    let scale = 1.2;
    const canvas = document.getElementById('summaryCanvas');
    const ctx = canvas.getContext('2d');

    async function renderPage(num) {
        const page = await pdfDoc.getPage(num);
        const viewport = page.getViewport({ scale });
        canvas.height = viewport.height;
        canvas.width = viewport.width;
        
        const renderContext = {
            canvasContext: ctx,
            viewport: viewport
        };
        await page.render(renderContext).promise;
        document.getElementById('pageNum').textContent = num;
    }

    try {
        pdfDoc = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
        document.getElementById('pageCount').textContent = pdfDoc.numPages;
        await renderPage(pageNum);

        // PDF Controls
        document.getElementById('prevPage').onclick = () => {
            if (pageNum <= 1) return;
            pageNum--;
            renderPage(pageNum);
        };

        document.getElementById('nextPage').onclick = () => {
            if (pageNum >= pdfDoc.numPages) return;
            pageNum++;
            renderPage(pageNum);
        };

        document.getElementById('zoomIn').onclick = () => {
            scale += 0.2;
            document.getElementById('zoomLevel').textContent = `${Math.round(scale * 100)}%`;
            renderPage(pageNum);
        };

        document.getElementById('zoomOut').onclick = () => {
            if (scale <= 0.4) return;
            scale -= 0.2;
            document.getElementById('zoomLevel').textContent = `${Math.round(scale * 100)}%`;
            renderPage(pageNum);
        };
    } catch (error) {
        console.error("Error loading PDF:", error);
    }

    // Tabs logic
    document.querySelectorAll('.tab-btn').forEach(btn => {
        btn.onclick = () => {
            document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
            document.querySelectorAll('.tab-content').forEach(c => c.classList.remove('active'));
            btn.classList.add('active');
            document.getElementById(btn.dataset.tab).classList.add('active');
        };
    });

    // Display Comprehensive Detailed Summary
    const pointsContainer = document.getElementById('summaryPoints');
    pointsContainer.innerHTML = '';

    const fileName = file.name.replace(/\.[^/.]+$/, '');
    document.getElementById('summaryTitleText').textContent = `${fileName} - Detailed Summary`;

    if (!details || details.error) {
        const errP = document.createElement('p');
        errP.className = 'summary-empty-note';
        errP.textContent = (details && details.error) ? details.error : 'Summary generated. Download the PDF report below.';
        pointsContainer.appendChild(errP);
        document.getElementById('downloadSummaryBtn').onclick = () => downloadResult();
        return;
    }

    // 1. Stats grid
    const statsGrid = document.createElement('div');
    statsGrid.className = 'summary-stats-grid';
    [
        { label: 'Pages', value: details.pageCount || 0 },
        { label: 'Words', value: details.wordCount || 0 },
        { label: 'Sentences', value: details.sentenceCount || 0 },
        { label: 'Read Time', value: `${details.readingMinutes || 0} min` }
    ].forEach(stat => {
        const card = document.createElement('div');
        card.className = 'summary-stat-card';
        card.innerHTML = `<div class="stat-val">${escapeHtml(stat.value)}</div><div class="stat-lbl">${escapeHtml(stat.label)}</div>`;
        statsGrid.appendChild(card);
    });
    pointsContainer.appendChild(statsGrid);

    // 2. Document Overview
    if (details.overview) {
        const overviewSec = document.createElement('div');
        overviewSec.className = 'summary-section-block summary-meta';
        overviewSec.innerHTML = `<h4><i class="fas fa-file-alt"></i> Overview</h4><p>${escapeHtml(details.overview)}</p>`;
        pointsContainer.appendChild(overviewSec);
    }

    // 3. Key Topics (pills with frequency)
    if (Array.isArray(details.keywords) && details.keywords.length > 0) {
        const kwSec = document.createElement('div');
        kwSec.className = 'summary-section-block';
        kwSec.innerHTML = `<h4><i class="fas fa-tags"></i> Key Topics</h4>`;
        const pills = document.createElement('div');
        pills.className = 'summary-topic-pills';
        details.keywords.forEach(k => {
            const span = document.createElement('span');
            span.className = 'topic-pill';
            span.textContent = `${k.word} (${k.count})`;
            pills.appendChild(span);
        });
        kwSec.appendChild(pills);
        pointsContainer.appendChild(kwSec);
    }

    // 4. Key Highlights / Executive Summary
    if (Array.isArray(details.executiveSummary) && details.executiveSummary.length > 0) {
        const execSec = document.createElement('div');
        execSec.className = 'summary-section-block';
        execSec.innerHTML = `<h4><i class="fas fa-star"></i> Key Highlights</h4>`;
        const ul = document.createElement('ul');
        ul.className = 'summary-bullet-list';
        details.executiveSummary.forEach(text => {
            const li = document.createElement('li');
            li.textContent = text;
            ul.appendChild(li);
        });
        execSec.appendChild(ul);
        pointsContainer.appendChild(execSec);
    }

    // 5. Key Facts, Numbers, Dates & IDs
    if (Array.isArray(details.keyFacts) && details.keyFacts.length > 0) {
        const factsSec = document.createElement('div');
        factsSec.className = 'summary-section-block summary-facts-block';
        factsSec.innerHTML = `<h4><i class="fas fa-lightbulb"></i> Key Numbers, Dates & Important Details</h4>`;
        const ul = document.createElement('ul');
        ul.className = 'summary-facts-list';
        details.keyFacts.forEach(fact => {
            const li = document.createElement('li');
            li.textContent = fact;
            ul.appendChild(li);
        });
        factsSec.appendChild(ul);
        pointsContainer.appendChild(factsSec);
    }

    // 6. Full Page-by-Page Breakdown
    if (Array.isArray(details.pages) && details.pages.length > 0) {
        const pagesSec = document.createElement('div');
        pagesSec.className = 'summary-section-block';
        pagesSec.innerHTML = `<h4><i class="fas fa-layer-group"></i> Page-by-Page Breakdown</h4>`;

        details.pages.forEach((pg, idx) => {
            const det = document.createElement('details');
            det.className = 'summary-page-accordion';
            if (idx === 0 || details.pages.length <= 3) det.open = true;

            const sum = document.createElement('summary');
            sum.innerHTML = `<span>Page ${escapeHtml(pg.pageNumber)}</span> <small>${escapeHtml(pg.wordCount)} words &bull; ${escapeHtml(pg.totalLines || 0)} entries</small>`;
            det.appendChild(sum);

            const body = document.createElement('div');
            body.className = 'summary-page-body';

            const pSum = document.createElement('p');
            pSum.className = 'summary-page-overview';
            pSum.textContent = pg.summary || '';
            body.appendChild(pSum);

            if (Array.isArray(pg.headings) && pg.headings.length > 0) {
                const hWrap = document.createElement('div');
                hWrap.className = 'summary-page-headings';
                hWrap.innerHTML = `<strong>Sections:</strong> ${pg.headings.map(escapeHtml).join(' • ')}`;
                body.appendChild(hWrap);
            }

            if (Array.isArray(pg.lines) && pg.lines.length > 0) {
                const lineList = document.createElement('ul');
                lineList.className = 'summary-page-lines';
                pg.lines.forEach(line => {
                    const li = document.createElement('li');
                    li.textContent = line;
                    lineList.appendChild(li);
                });
                body.appendChild(lineList);
                if (pg.truncated) {
                    const note = document.createElement('p');
                    note.className = 'summary-truncated-note';
                    note.textContent = `Showing first ${pg.lines.length} of ${pg.totalLines} lines. View the full page in the PDF viewer on the left.`;
                    body.appendChild(note);
                }
            }

            det.appendChild(body);
            pagesSec.appendChild(det);
        });
        pointsContainer.appendChild(pagesSec);
    }

    // Smart Ask AI Chat (searches EVERY extracted line across ALL pages!)
    const chatInput = document.getElementById('chatInput');
    const sendBtn = document.getElementById('sendChatBtn');
    const chatHistory = document.getElementById('chatHistory');
    const allLines = Array.isArray(details.fullLines) ? details.fullLines : [];
    const execItems = Array.isArray(details.executiveSummary) ? details.executiveSummary : [];

    sendBtn.onclick = async () => {
        const msg = chatInput.value.trim();
        if (!msg) return;

        const userDiv = document.createElement('div');
        userDiv.className = 'chat-msg user';
        userDiv.textContent = msg;
        chatHistory.appendChild(userDiv);
        chatInput.value = '';
        chatHistory.scrollTop = chatHistory.scrollHeight;

        setTimeout(() => {
            const aiDiv = document.createElement('div');
            aiDiv.className = 'chat-msg ai';
            const lowerMsg = msg.toLowerCase();
            const stop = new Set(['the','and','for','what','who','where','when','why','how','this','that','with','from','about','are','was','were','tell','show','give','list','does','have','has','can','pdf','document','file','page','pages']);
            const keywords = lowerMsg.split(/\W+/).filter(w => w.length >= 2 && !stop.has(w));

            let response;
            if (lowerMsg.includes("how many") && lowerMsg.includes("page")) {
                response = `This document contains ${details.pageCount} page${details.pageCount === 1 ? '' : 's'} and ${details.wordCount} words.`;
            } else if (lowerMsg.includes("word count") || lowerMsg.includes("how many word")) {
                response = `The document has ${details.wordCount} words (~${details.readingMinutes} min read).`;
            } else if (lowerMsg.includes("topic") || lowerMsg.includes("keyword")) {
                const kwList = (details.keywords || []).slice(0, 10).map(k => `${k.word} (${k.count})`).join(', ');
                response = kwList ? `Main topics found in this PDF: ${kwList}.` : "No dominant keywords detected.";
            } else if (lowerMsg.includes("summary") || lowerMsg.includes("explain") || lowerMsg.includes("overview")) {
                response = `${details.overview} Key highlights: ${execItems.slice(0, 4).join(' • ')}`;
            } else if (keywords.length > 0 && allLines.length > 0) {
                const scored = allLines
                    .map(entry => {
                        const txt = String(entry.text || '');
                        const lowerTxt = txt.toLowerCase();
                        let score = 0;
                        keywords.forEach(k => { if (lowerTxt.includes(k)) score++; });
                        return { page: entry.page, text: txt, score };
                    })
                    .filter(x => x.score > 0)
                    .sort((a, b) => b.score - a.score)
                    .slice(0, 4);

                if (scored.length > 0) {
                    response = scored.map(m => `[Page ${m.page}] ${m.text}`).join('\n');
                } else {
                    response = `I didn't find an exact match for "${msg}". Try another keyword — or ask "overview", "topics", or "how many pages".`;
                }
            } else {
                response = details.overview || "Browse the Summary tab for the complete page-by-page breakdown.";
            }

            aiDiv.style.whiteSpace = 'pre-line';
            aiDiv.textContent = response;
            chatHistory.appendChild(aiDiv);
            chatHistory.scrollTop = chatHistory.scrollHeight;
        }, 250);
    };

    chatInput.onkeypress = (e) => {
        if (e.key === 'Enter') sendBtn.click();
    };

    // Download Button
    document.getElementById('downloadSummaryBtn').onclick = () => downloadResult();
}

// HTML to PDF Workspace Logic
function openHtmlUrlModal() {
    document.getElementById('htmlUrlModal').style.display = 'block';
    
    document.getElementById('addHtmlUrlBtn').onclick = () => {
        const urlInput = document.getElementById('htmlUrlInput');
        let url = urlInput.value.trim();
        if (!url) {
            alert("Please enter a valid URL.");
            return;
        }
        
        if (!url.startsWith('http://') && !url.startsWith('https://')) {
            url = 'https://' + url;
        }

        document.getElementById('htmlUrlModal').style.display = 'none';
        showStep('htmlWorkspaceSection');
        initHtmlWorkspace(url);
    };
}

function initHtmlWorkspace(url) {
    document.getElementById('previewUrlText').textContent = url;
    document.getElementById('mockupAddress').textContent = url;
    document.getElementById('displayUrl').textContent = url;
    
    updateWebsitePreview(url);

    // Screen size change listener to refresh preview
    document.getElementById('screenSize').onchange = () => updateWebsitePreview(url);

    // Orientation toggle
    document.querySelectorAll('.orient-option').forEach(opt => {
        opt.onclick = () => {
            document.querySelectorAll('.orient-option').forEach(o => o.classList.remove('active'));
            opt.classList.add('active');
            updateWebsitePreview(url); // Refresh preview on orientation change
        };
    });

    document.getElementById('btnEditUrl').onclick = () => {
        document.getElementById('htmlUrlModal').style.display = 'block';
    };

    document.getElementById('convertHtmlBtn').onclick = () => {
        const previewImage = document.getElementById('htmlPreviewImage');
        const currentPreviewUrl = previewImage.style.display === 'block' ? previewImage.src : null;
        convertHtmlToPdf(url, currentPreviewUrl);
    };
}

function updateWebsitePreview(url) {
    const previewImage = document.getElementById('htmlPreviewImage');
    const previewOverlay = document.getElementById('previewOverlay');
    const screenSize = document.getElementById('screenSize').value;
    const orientation = document.querySelector('.orient-option.active').dataset.value;
    
    previewOverlay.style.display = 'flex';
    previewOverlay.innerHTML = '<div class="loader-spinner"></div><i class="fas fa-globe"></i><p>Generating Instant Preview...</p>';
    previewImage.style.display = 'none';
    
    // Primary Service: PagePeeker (Extremely reliable for educational and complex sites)
    const primaryUrl = `https://free.pagepeeker.com/v2/thumbs.php?size=x&url=${encodeURIComponent(url)}`;
    
    // Secondary Fallback: S-Shot (Fast backup)
    let width = parseInt(screenSize);
    if (orientation === 'landscape') width = 1280;
    const fallbackUrl = `https://mini.s-shot.com/${width}x800/JPEG/1024/Z100/?${url}`;
    
    previewImage.src = primaryUrl;
    
    previewImage.onload = () => {
        previewOverlay.style.display = 'none';
        previewImage.style.display = 'block';
    };

    previewImage.onerror = () => {
        console.log("Primary preview failed, trying fallback...");
        previewImage.src = fallbackUrl;
        
        previewImage.onerror = () => {
            // Final fallback: Microlink
            previewImage.src = `https://api.microlink.io/?url=${encodeURIComponent(url)}&screenshot=true&embed=screenshot.url`;
            
            previewImage.onerror = () => {
                previewOverlay.innerHTML = '<i class="fas fa-exclamation-triangle"></i><p>Preview unavailable for this specific site, but the PDF conversion will still work perfectly!</p>';
            };
        };
    };
}

async function translatePdf() {
    if (uploadedFiles.length === 0) {
        alert("Please select a PDF file first.");
        return;
    }

    const fromLang = document.getElementById('fromLang').value;
    const toLang = document.getElementById('toLang').value;

    showStep('loadingSection');
    document.getElementById('loadingTitle').textContent = `Translating PDF from ${fromLang} to ${toLang}...`;

    const formData = new FormData();
    formData.append("file", uploadedFiles[0]);
    formData.append("fromLang", fromLang);
    formData.append("toLang", toLang);

    try {
        const response = await fetch(`${API_URL}/translate`, {
            method: "POST",
            body: formData
        });
        
        await handleResponse(response, "PDF has been translated successfully");
    } catch (error) {
        alert("Network error: " + error.message);
        showStep('previewSection');
    }
}

async function compressImage() {
    if (uploadedFiles.length === 0) {
        alert("Please select an image file first.");
        return;
    }

    showStep('loadingSection');
    document.getElementById('loadingTitle').textContent = "Compressing Image...";

    const formData = new FormData();
    formData.append("file", uploadedFiles[0]);

    try {
        const originalSize = uploadedFiles[0] ? uploadedFiles[0].size : 0;
        const response = await fetch(`${API_URL}/compress-image`, {
            method: "POST",
            body: formData
        });
        
        await handleResponse(response, "Image has been compressed successfully", '<i class="fas fa-download"></i> Download Compressed Image', originalSize);
    } catch (error) {
        showToast("Network error: " + error.message, "error");
        showStep('previewSection');
    }
}

function swapLanguages() {
    const fromSelect = document.getElementById('fromLang');
    const toSelect = document.getElementById('toLang');
    const temp = fromSelect.value;
    fromSelect.value = toSelect.value;
    toSelect.value = temp;
}

async function convertHtmlToPdf(url, currentPreviewUrl) {
    const orientation = document.querySelector('.orient-option.active').dataset.value;
    const screenSize = document.getElementById('screenSize').value;
    const pageSize = document.getElementById('pageSize').value;
    const pageMargin = document.getElementById('pageMargin').value;
    const oneLongPage = document.getElementById('oneLongPage').checked;

    showStep('loadingSection');
    document.getElementById('loadingTitle').textContent = "Converting Website to PDF...";

    const formData = new FormData();
    formData.append("url", url);
    formData.append("orientation", orientation);
    formData.append("screenSize", screenSize);
    formData.append("pageSize", pageSize);
    formData.append("pageMargin", pageMargin);
    formData.append("oneLongPage", oneLongPage);
    if (currentPreviewUrl) {
        formData.append("previewUrl", currentPreviewUrl);
    }

    try {
        const response = await fetch(`${API_URL}/html-to-pdf`, {
            method: "POST",
            body: formData
        });
        
        await handleResponse(response, "Website has been converted to PDF");
    } catch (error) {
        alert("Network error: " + error.message);
        showStep('htmlWorkspaceSection');
    }
}
