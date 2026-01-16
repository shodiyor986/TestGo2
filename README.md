<!DOCTYPE html>
<html lang="uz">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no">
    <meta name="theme-color" content="#3390ec">
    <title>PDF/DOCX → XLSX (AI Test Konvertori)</title>
    <script src="https://telegram.org/js/telegram-web-app.js"></script>
    
    <!-- Kutubxonalar -->
    <script src="https://cdnjs.cloudflare.com/ajax/libs/pdf.js/2.16.105/pdf.min.js"></script>
    <script src="https://unpkg.com/mammoth/mammoth.browser.min.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/xlsx/dist/xlsx.full.min.js"></script>

    <style>
        /* ========== Telegram Dizayn ========== */
        * {
            margin: 0;
            padding: 0;
            box-sizing: border-box;
            -webkit-tap-highlight-color: transparent;
        }

        body {
            font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif;
            background: var(--tg-theme-bg-color, #f6f8fb);
            color: var(--tg-theme-text-color, #0b1220);
            width: 100%;
            min-height: 100vh;
            overflow-x: hidden;
            padding: 0;
            margin: 0;
            line-height: 1.4;
        }

        /* Telegram o'zgaruvchilari */
        :root {
            --telegram-blue: #3390ec;
            --telegram-blue-hover: #2481e0;
            --telegram-green: #34c759;
            --telegram-red: #ff3b30;
            --telegram-orange: #ff9500;
            --telegram-purple: #af52de;
            --telegram-gray: #8e8e93;
            --telegram-light-gray: #f2f2f7;
            --telegram-border: #e5e5ea;
            --telegram-card: #ffffff;
            --telegram-shadow: rgba(0, 0, 0, 0.08);
        }

        /* App konteyneri */
        .app {
            width: 100%;
            min-height: 100vh;
            display: flex;
            flex-direction: column;
            background: var(--telegram-light-gray);
        }

        /* Status bar */
        .status-bar {
            height: 44px;
            background: transparent;
            position: fixed;
            top: 0;
            left: 0;
            width: 100%;
            z-index: 1000;
            background: var(--telegram-blue);
        }

        /* Header - Telegram uslubi */
        .header {
            padding: 56px 16px 16px;
            background: var(--telegram-blue);
            color: white;
            position: relative;
            border-radius: 0 0 20px 20px;
            box-shadow: 0 2px 10px rgba(51, 144, 236, 0.2);
            margin-bottom: 16px;
        }

        .header-content {
            max-width: 800px;
            margin: 0 auto;
        }

        h1 {
            font-size: 22px;
            font-weight: 700;
            margin-bottom: 6px;
            letter-spacing: -0.2px;
        }

        .subtitle {
            font-size: 15px;
            opacity: 0.9;
            font-weight: 400;
        }

        /* Asosiy kontent */
        .main-content {
            flex: 1;
            padding: 0 16px 80px;
            max-width: 800px;
            margin: 0 auto;
            width: 100%;
        }

        /* Kartochka - Telegram uslubi */
        .card {
            background: var(--telegram-card);
            border-radius: 14px;
            padding: 18px 16px;
            margin-bottom: 16px;
            border: 1px solid var(--telegram-border);
            box-shadow: 0 2px 8px var(--telegram-shadow);
            transition: all 0.2s ease;
        }

        .card:hover {
            background: #fafafa;
            box-shadow: 0 4px 12px rgba(0, 0, 0, 0.12);
        }

        /* Kontrollerlar */
        .controls {
            display: flex;
            flex-direction: column;
            gap: 12px;
            margin-bottom: 20px;
        }

        .file-input-wrapper {
            position: relative;
            overflow: hidden;
            border-radius: 12px;
            background: var(--telegram-light-gray);
            border: 2px dashed var(--telegram-border);
            padding: 16px;
            text-align: center;
            cursor: pointer;
            transition: all 0.2s ease;
        }

        .file-input-wrapper:hover {
            border-color: var(--telegram-blue);
            background: #f0f7ff;
        }

        .file-input-wrapper input[type="file"] {
            position: absolute;
            top: 0;
            left: 0;
            width: 100%;
            height: 100%;
            opacity: 0;
            cursor: pointer;
        }

        .file-input-label {
            font-size: 16px;
            font-weight: 500;
            color: var(--telegram-blue);
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 8px;
        }

        .file-input-label i {
            font-size: 20px;
        }

        /* Tugmalar guruhi */
        .button-group {
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 8px;
            margin-top: 12px;
        }

        @media (max-width: 480px) {
            .button-group {
                grid-template-columns: 1fr;
            }
        }

        /* Tugmalar - Telegram uslubi */
        .btn {
            background: var(--telegram-blue);
            border: none;
            color: white;
            padding: 14px 16px;
            border-radius: 12px;
            font-size: 15px;
            font-weight: 600;
            cursor: pointer;
            transition: all 0.2s ease;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 8px;
            position: relative;
            overflow: hidden;
        }

        .btn:hover {
            background: var(--telegram-blue-hover);
            transform: translateY(-1px);
        }

        .btn:active {
            transform: scale(0.98);
        }

        .btn:disabled {
            opacity: 0.5;
            cursor: not-allowed;
            transform: none !important;
        }

        .btn-success {
            background: var(--telegram-green);
        }

        .btn-success:hover {
            background: #2fb753;
        }

        .btn-warning {
            background: var(--telegram-orange);
        }

        .btn-warning:hover {
            background: #e88a00;
        }

        .btn-secondary {
            background: var(--telegram-light-gray);
            color: var(--telegram-gray);
        }

        .btn-secondary:hover {
            background: #e5e5ea;
        }

        .btn-icon {
            font-size: 18px;
        }

        /* Status xabari */
        .status-message {
            background: var(--telegram-light-gray);
            border-radius: 12px;
            padding: 12px 16px;
            margin-bottom: 20px;
            font-size: 14px;
            color: var(--telegram-gray);
            border-left: 4px solid var(--telegram-blue);
            animation: slideIn 0.3s ease;
        }

        @keyframes slideIn {
            from { opacity: 0; transform: translateX(-10px); }
            to { opacity: 1; transform: translateX(0); }
        }

        /* Progress bar */
        .ai-progress {
            margin-top: 20px;
            background: var(--telegram-light-gray);
            border-radius: 12px;
            padding: 16px;
            display: none;
        }

        .progress-bar {
            height: 6px;
            background: #e5e7eb;
            border-radius: 3px;
            overflow: hidden;
            margin-bottom: 8px;
        }

        .progress-fill {
            height: 100%;
            background: var(--telegram-blue);
            width: 0%;
            transition: width 0.3s ease;
            border-radius: 3px;
        }

        .progress-text {
            font-size: 13px;
            color: var(--telegram-gray);
            text-align: center;
        }

        /* Ko'rinishlar kontayneri */
        .previews-container {
            display: grid;
            grid-template-columns: 1fr;
            gap: 16px;
            margin-top: 20px;
        }

        @media (min-width: 768px) {
            .previews-container {
                grid-template-columns: 1fr 1fr;
            }
        }

        /* Ko'rinish kartalari */
        .preview-card {
            background: var(--telegram-card);
            border-radius: 14px;
            padding: 0;
            overflow: hidden;
            border: 1px solid var(--telegram-border);
            height: 500px;
            display: flex;
            flex-direction: column;
        }

        .preview-header {
            padding: 16px;
            background: var(--telegram-light-gray);
            border-bottom: 1px solid var(--telegram-border);
            display: flex;
            align-items: center;
            gap: 12px;
            flex-shrink: 0;
        }

        .preview-header i {
            font-size: 20px;
            color: var(--telegram-blue);
        }

        .preview-header h3 {
            font-size: 16px;
            font-weight: 600;
            color: var(--telegram-text, #000000);
        }

        .preview-content {
            padding: 16px;
            overflow-y: auto;
            flex: 1;
        }

        /* Test ko'rinishi */
        .test-question {
            margin-bottom: 16px;
            padding: 16px;
            background: var(--telegram-light-gray);
            border-radius: 12px;
            border: 1px solid var(--telegram-border);
        }

        .question-number {
            font-weight: 600;
            color: var(--telegram-blue);
            margin-bottom: 8px;
            font-size: 15px;
        }

        .question-text {
            margin-bottom: 12px;
            line-height: 1.5;
        }

        .options {
            display: flex;
            flex-direction: column;
            gap: 8px;
        }

        .option {
            display: flex;
            align-items: center;
            gap: 12px;
            padding: 10px 12px;
            background: white;
            border-radius: 8px;
            border: 1px solid var(--telegram-border);
            cursor: pointer;
            transition: all 0.2s ease;
        }

        .option:hover {
            background: #f5f7fa;
        }

        .option.selected {
            border-color: var(--telegram-blue);
            background: #f0f7ff;
        }

        .option.correct {
            border-color: var(--telegram-green);
            background: #f0fff4;
        }

        .option.selected.correct {
            border-color: var(--telegram-green);
            background: #e8f7ec;
        }

        .option-checkbox {
            width: 20px;
            height: 20px;
            border-radius: 4px;
            border: 2px solid var(--telegram-border);
            display: flex;
            align-items: center;
            justify-content: center;
            flex-shrink: 0;
            transition: all 0.2s ease;
        }

        .option.selected .option-checkbox {
            background: var(--telegram-blue);
            border-color: var(--telegram-blue);
        }

        .option.correct .option-checkbox {
            border-color: var(--telegram-green);
        }

        .option.selected .option-checkbox:after {
            content: '✓';
            color: white;
            font-size: 12px;
            font-weight: bold;
        }

        .option-letter {
            font-weight: 600;
            color: var(--telegram-blue);
            min-width: 20px;
        }

        .option.selected .option-letter {
            color: var(--telegram-blue);
        }

        .option.correct .option-letter {
            color: var(--telegram-green);
        }

        .option-text {
            flex: 1;
            font-size: 14px;
        }

        /* Word ko'rinishi - MUHIM: QALIN VA ITALIC STILLARI */
        .word-content {
            line-height: 1.6;
            font-family: "Times New Roman", Georgia, serif;
            font-size: 14px;
            color: #1a1a1a;
        }

        .word-line {
            margin-bottom: 12px;
            padding: 4px 0;
            line-height: 1.5;
        }

        .word-bold {
            font-weight: bold !important;
            color: #000000;
        }

        .word-italic {
            font-style: italic !important;
        }

        .word-bold-italic {
            font-weight: bold !important;
            font-style: italic !important;
            color: #000000;
        }

        .word-underline {
            text-decoration: underline !important;
        }

        /* Meta ma'lumotlar */
        .meta-info {
            background: var(--telegram-light-gray);
            border-radius: 12px;
            padding: 12px 16px;
            margin-top: 20px;
            font-size: 13px;
            color: var(--telegram-gray);
            border-left: 4px solid var(--telegram-purple);
        }

        /* Pastki navigatsiya */
        .bottom-nav {
            position: fixed;
            bottom: 0;
            left: 0;
            width: 100%;
            background: white;
            border-top: 1px solid var(--telegram-border);
            display: flex;
            justify-content: space-around;
            padding: 12px 0;
            z-index: 100;
            box-shadow: 0 -2px 10px rgba(0, 0, 0, 0.05);
        }

        .nav-item {
            display: flex;
            flex-direction: column;
            align-items: center;
            color: var(--telegram-gray);
            font-size: 12px;
            gap: 4px;
            cursor: pointer;
            padding: 8px 16px;
            border-radius: 10px;
            transition: all 0.2s;
        }

        .nav-item:hover {
            background: var(--telegram-light-gray);
        }

        .nav-icon {
            font-size: 20px;
            opacity: 0.7;
        }

        .nav-item.active {
            color: var(--telegram-blue);
        }

        .nav-item.active .nav-icon {
            opacity: 1;
        }

        /* Yuklovchi */
        .loader {
            display: inline-block;
            width: 20px;
            height: 20px;
            border: 2px solid rgba(255,255,255,0.3);
            border-radius: 50%;
            border-top-color: white;
            animation: spin 0.8s ease-in-out infinite;
        }

        @keyframes spin {
            to { transform: rotate(360deg); }
        }

        /* Animatsiyalar */
        .fade-in {
            animation: fadeIn 0.3s ease;
        }

        @keyframes fadeIn {
            from { opacity: 0; }
            to { opacity: 1; }
        }

        /* Qorong'i rejim */
        @media (prefers-color-scheme: dark) {
            :root {
                --telegram-card: #1c1c1e;
                --telegram-light-gray: #2c2c2e;
                --telegram-border: #38383a;
                --telegram-gray: #8e8e93;
                --telegram-shadow: rgba(0, 0, 0, 0.3);
            }
            
            body {
                background: #000000;
            }
            
            .bottom-nav {
                background: #1c1c1e;
            }
            
            .option {
                background: #2c2c2e;
            }
            
            .word-content {
                color: #e5e5e5;
            }
            
            .word-bold {
                color: #ffffff;
            }
            
            .word-bold-italic {
                color: #ffffff;
            }
        }
    </style>
</head>
<body>
    <div class="status-bar"></div>
    
    <div class="app">
        <div class="header">
            <div class="header-content">
                <h1>PDF/DOCX → XLSX (AI Test Konvertori)</h1>
                <div class="subtitle">Qo'llab-quvvatlanadigan formatlar: PDF va .docx. AI yordamida testlarni aniqlash.</div>
            </div>
        </div>
        
        <div class="main-content">
            <!-- Fayl tanlash kartasi -->
            <div class="card">
                <div class="file-input-wrapper" id="fileInputWrapper">
                    <input type="file" id="fileInput" accept=".pdf,.docx" />
                    <div class="file-input-label">
                        <i>📁</i>
                        <span id="fileName">PDF yoki DOCX faylni tanlang</span>
                    </div>
                </div>
                
                <div class="button-group">
                    <button class="btn" id="convertBtn" disabled>
                        <span class="btn-icon">📥</span>
                        <span id="convertBtnText">XLSX ga o'tkazish</span>
                        <span id="convertLoader" style="display: none;" class="loader"></span>
                    </button>
                    
                    <button class="btn btn-warning" id="shuffleBtn" disabled>
                        <span class="btn-icon">🔀</span>
                        Aralashtirish
                    </button>
                    
                    <button class="btn btn-success" id="restoreBtn" disabled>
                        <span class="btn-icon">↩️</span>
                        Qaytarish
                    </button>
                    
                    <button class="btn btn-secondary" id="clearCheckboxesBtn" disabled>
                        <span class="btn-icon">🗑️</span>
                        Galichkalarni tozalash
                    </button>
                    
                    <button class="btn btn-secondary" id="clearBtn">
                        <span class="btn-icon">❌</span>
                        Tozalash
                    </button>
                </div>
            </div>
            
            <!-- Status xabari -->
            <div class="status-message" id="statusMessage">
                Fayl tanlanmadi.
            </div>
            
            <!-- AI Progress -->
            <div class="ai-progress" id="aiProgress">
                <div class="progress-bar">
                    <div class="progress-fill" id="progressFill"></div>
                </div>
                <div class="progress-text" id="progressText">AI testlarni tahlil qilmoqda...</div>
            </div>
            
            <!-- Ko'rinishlar -->
            <div class="previews-container">
                <!-- Test ko'rinishi -->
                <div class="preview-card">
                    <div class="preview-header">
                        <i>📝</i>
                        <h3>Test Jadvali</h3>
                    </div>
                    <div class="preview-content" id="testPreview">
                        <div style="text-align: center; padding: 40px 0; color: var(--telegram-gray);">
                            <i style="font-size: 32px; margin-bottom: 12px; display: block;">📄</i>
                            Testlar ko'rsatiladi...
                        </div>
                    </div>
                </div>
                
                <!-- Asl hujjat ko'rinishi -->
                <div class="preview-card">
                    <div class="preview-header">
                        <i>📄</i>
                        <h3>Asl Hujjat</h3>
                    </div>
                    <div class="preview-content" id="wordPreview">
                        <div style="text-align: center; padding: 40px 0; color: var(--telegram-gray);">
                            <i style="font-size: 32px; margin-bottom: 12px; display: block;">📖</i>
                            Asl matn ko'rsatiladi...
                        </div>
                    </div>
                </div>
            </div>
            
            <!-- Meta ma'lumot -->
            <div class="meta-info" id="metaInfo">
                <strong>Excel formati:</strong> A=Savol, B=A), C=B), D=C), E=D), F=To'g'ri javob raqami (1-4). Galichka qo'yilgan variantlar F ustuniga yoziladi.
            </div>
        </div>
        
        <!-- Pastki navigatsiya -->
        <div class="bottom-nav">
            <div class="nav-item active" onclick="switchTab('converter')">
                <div class="nav-icon">🔄</div>
                <div>Konvertor</div>
            </div>
            <div class="nav-item" onclick="switchTab('home')">
                <div class="nav-icon">🏠</div>
                <div>Bosh sahifa</div>
            </div>
            <div class="nav-item" onclick="switchTab('profile')">
                <div class="nav-icon">👤</div>
                <div>Profil</div>
            </div>
        </div>
    </div>

    <script>
        // ============================================
        // ASOSIY KONFIGURATSIYA
        // ============================================
        
        pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/2.16.105/pdf.worker.min.js';
        
        // DOM elementlari
        const fileInputWrapper = document.getElementById('fileInputWrapper');
        const fileInput = document.getElementById('fileInput');
        const fileName = document.getElementById('fileName');
        const convertBtn = document.getElementById('convertBtn');
        const convertBtnText = document.getElementById('convertBtnText');
        const convertLoader = document.getElementById('convertLoader');
        const shuffleBtn = document.getElementById('shuffleBtn');
        const restoreBtn = document.getElementById('restoreBtn');
        const clearCheckboxesBtn = document.getElementById('clearCheckboxesBtn');
        const clearBtn = document.getElementById('clearBtn');
        const statusMessage = document.getElementById('statusMessage');
        const testPreview = document.getElementById('testPreview');
        const wordPreview = document.getElementById('wordPreview');
        const metaInfo = document.getElementById('metaInfo');
        const aiProgress = document.getElementById('aiProgress');
        const progressFill = document.getElementById('progressFill');
        const progressText = document.getElementById('progressText');
        
        // Global o'zgaruvchilar
        let questions = [];
        let originalQuestions = [];
        let originalFileContent = '';
        let originalLines = [];
        let originalHtmlContent = '';
        let currentFileType = '';
        
        // ============================================
        // YORDAMCHI FUNKSIYALAR
        // ============================================
        
        // Matnni normalizatsiya qilish
        function normalizeText(text) {
            return (text || '').replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim();
        }
        
        // HTML qochirish
        function escapeHtml(text) {
            const div = document.createElement('div');
            div.textContent = text;
            return div.innerHTML;
        }
        
        // Status xabarini yangilash
        function updateStatus(message, type = 'info') {
            statusMessage.textContent = message;
            
            // Turli xil xabar turlari uchun border rangini o'zgartirish
            const colors = {
                'info': '#3390ec',
                'success': '#34c759',
                'warning': '#ff9500',
                'error': '#ff3b30'
            };
            
            statusMessage.style.borderLeftColor = colors[type] || colors.info;
            statusMessage.classList.add('fade-in');
            
            setTimeout(() => {
                statusMessage.classList.remove('fade-in');
            }, 300);
        }
        
        // Vibratsiya effekti
        function vibrate(duration = 50) {
            if (navigator.vibrate) {
                navigator.vibrate(duration);
            }
        }
        
        // Progress bar'ni yangilash
        function updateProgress(percent, text) {
            progressFill.style.width = `${percent}%`;
            progressText.textContent = text;
        }
        
        // ============================================
        // ASL HUJJATNI TO'G'RI KO'RSATISH (QALIN va ITALIC)
        // ============================================
        
        // PDF fayldan qalin va italic matnlarni aniqlash
        async function extractLinesFromPDF(arrayBuffer) {
            updateProgress(10, 'PDF fayl ochilmoqda...');
            
            const doc = await pdfjsLib.getDocument({data: arrayBuffer}).promise;
            const lines = [];
            let fullHtml = '';
            
            updateProgress(30, 'PDF sahifalari o\'qilmoqda...');
            
            for(let p = 1; p <= doc.numPages; p++) {
                const page = await doc.getPage(p);
                const textContent = await page.getTextContent({normalizeWhitespace: false});
                const items = textContent.items.map(it => {
                    const y = it.transform ? Math.round(it.transform[5]) : 0;
                    const fontName = it.fontName || '';
                    const styleStr = textContent.styles && textContent.styles[fontName] ? textContent.styles[fontName] : '';
                    
                    const bold = /bold|700|black/i.test(fontName) || /bold|700/i.test(styleStr);
                    const italic = /italic|oblique/i.test(fontName) || /italic/i.test(styleStr);
                    
                    return { 
                        str: it.str, 
                        y, 
                        bold,
                        italic
                    };
                });
                
                // Belgilarni y koordinatasi bo'yicha guruhlash
                const groups = {};
                const ys = [];
                const tol = 2;
                
                items.forEach(it => {
                    let key = null;
                    for(const yy of ys) {
                        if(Math.abs(yy - it.y) <= tol) { 
                            key = yy; 
                            break; 
                        }
                    }
                    if(key === null) { 
                        ys.push(it.y); 
                        key = it.y; 
                        groups[key] = []; 
                    }
                    groups[key].push(it);
                });
                
                const sortedYs = ys.sort((a,b) => b - a);
                
                // Har bir satrni qayta ishlash
                for(const yy of sortedYs) {
                    const rowItems = groups[yy];
                    const text = rowItems.map(i => i.str).join('').trim();
                    const anyBold = rowItems.some(i => i.bold);
                    const anyItalic = rowItems.some(i => i.italic);
                    
                    // HAR BIR HARFNI ALOHIDA TEKSHIRISH
                    let htmlText = '';
                    let currentText = '';
                    let currentIsBold = false;
                    let currentIsItalic = false;
                    
                    for (const item of rowItems) {
                        // Agar style o'zgarsa, oldingi textni span bilan o'rab qo'yamiz
                        if (item.bold !== currentIsBold || item.italic !== currentIsItalic) {
                            if (currentText) {
                                if (currentIsBold && currentIsItalic) {
                                    htmlText += `<span class="word-bold-italic">${escapeHtml(currentText)}</span>`;
                                } else if (currentIsBold) {
                                    htmlText += `<span class="word-bold">${escapeHtml(currentText)}</span>`;
                                } else if (currentIsItalic) {
                                    htmlText += `<span class="word-italic">${escapeHtml(currentText)}</span>`;
                                } else {
                                    htmlText += escapeHtml(currentText);
                                }
                            }
                            currentText = item.str;
                            currentIsBold = item.bold;
                            currentIsItalic = item.italic;
                        } else {
                            currentText += item.str;
                        }
                    }
                    
                    // Oxirgi qismni ham qo'shamiz
                    if (currentText) {
                        if (currentIsBold && currentIsItalic) {
                            htmlText += `<span class="word-bold-italic">${escapeHtml(currentText)}</span>`;
                        } else if (currentIsBold) {
                            htmlText += `<span class="word-bold">${escapeHtml(currentText)}</span>`;
                        } else if (currentIsItalic) {
                            htmlText += `<span class="word-italic">${escapeHtml(currentText)}</span>`;
                        } else {
                            htmlText += escapeHtml(currentText);
                        }
                    }
                    
                    lines.push({ 
                        text, 
                        anyBold, 
                        anyItalic,
                        html: htmlText || escapeHtml(text)
                    });
                    fullHtml += `<div class="word-line">${htmlText || escapeHtml(text)}</div>`;
                }
                
                // Progress yangilash
                const pageProgress = 30 + Math.round((p / doc.numPages) * 50);
                updateProgress(pageProgress, `${p}/${doc.numPages} sahifa o'qildi...`);
            }
            
            originalFileContent = lines.map(l => l.text).join('\n');
            originalHtmlContent = fullHtml;
            originalLines = lines;
            
            updateProgress(100, 'PDF fayl muvaffaqiyatli o\'qildi');
            return lines;
        }
        
        // DOCX fayldan qalin va italic matnlarni aniqlash
        async function extractLinesFromDocx(arrayBuffer) {
            updateProgress(20, 'DOCX fayl o\'qilmoqda...');
            
            const result = await mammoth.convertToHtml({arrayBuffer});
            let html = result.value || '';
            
            updateProgress(60, 'DOCX matni qayta ishlanmoqda...');
            
            // Mammoth tomonidan berilgan HTML dagi teglarni bizning klasslarimizga o'zgartiramiz
            // <strong> -> word-bold, <em> -> word-italic
            html = html.replace(/<strong>/gi, '<span class="word-bold">');
            html = html.replace(/<\/strong>/gi, '</span>');
            html = html.replace(/<em>/gi, '<span class="word-italic">');
            html = html.replace(/<\/em>/gi, '</span>');
            
            // BOLD + ITALIC uchun
            const boldItalicRegex = /<span class="word-bold">(.*?)<span class="word-italic">(.*?)<\/span>(.*?)<\/span>/gi;
            html = html.replace(boldItalicRegex, '<span class="word-bold-italic">$1$2$3</span>');
            
            // ITALIC + BOLD uchun
            const italicBoldRegex = /<span class="word-italic">(.*?)<span class="word-bold">(.*?)<\/span>(.*?)<\/span>/gi;
            html = html.replace(italicBoldRegex, '<span class="word-bold-italic">$1$2$3</span>');
            
            // Paragraphlarni word-line ga aylantiramiz
            html = html.replace(/<p>/gi, '<div class="word-line">');
            html = html.replace(/<\/p>/gi, '</div>');
            
            // Line break larni saqlab qolamiz
            html = html.replace(/<br>/gi, '<br>');
            
            originalHtmlContent = html;
            
            // Text o'qish uchun
            const parser = new DOMParser();
            const doc = parser.parseFromString(html, 'text/html');
            const nodes = Array.from(doc.body.querySelectorAll('.word-line, p, div'));
            
            originalFileContent = nodes.map(node => node.textContent || '').join('\n');
            
            const lines = nodes.map(node => {
                const text = node.textContent || '';
                const hasBold = node.innerHTML.includes('word-bold');
                const hasItalic = node.innerHTML.includes('word-italic');
                const hasBoldItalic = node.innerHTML.includes('word-bold-italic');
                
                return { 
                    text: normalizeText(text), 
                    anyBold: hasBold || hasBoldItalic,
                    anyItalic: hasItalic || hasBoldItalic,
                    html: node.innerHTML
                };
            });

            updateProgress(90, 'DOCX matni qayta ishlandi');
            originalLines = lines;
            return lines.map(l => ({ 
                text: l.text, 
                anyBold: l.anyBold, 
                anyItalic: l.anyItalic 
            }));
        }
        
        // Word ko'rinishini chiqarish (qalin va italic matnlarni to'g'ri ko'rsatish)
        function renderWordPreview() {
            wordPreview.innerHTML = '';
            
            const wordContainer = document.createElement('div');
            wordContainer.className = 'word-content';
            
            if (originalHtmlContent) {
                // To'g'ridan-to'g'ri HTML ni qo'yamiz
                wordContainer.innerHTML = originalHtmlContent;
                
                // Qo'shimcha ishlov: inline style larni klasslarga aylantiramiz
                const elements = wordContainer.querySelectorAll('*');
                elements.forEach(el => {
                    // Agar inline style da font-weight: bold bo'lsa
                    if (el.style.fontWeight === 'bold' || el.style.fontWeight === '700' || el.style.fontWeight === '800' || el.style.fontWeight === '900') {
                        if (el.style.fontStyle === 'italic') {
                            el.className = 'word-bold-italic';
                        } else {
                            el.className = 'word-bold';
                        }
                        el.style.fontWeight = '';
                        el.style.fontStyle = '';
                    }
                    // Agar inline style da font-style: italic bo'lsa
                    else if (el.style.fontStyle === 'italic') {
                        if (el.className.includes('word-bold')) {
                            el.className = 'word-bold-italic';
                        } else {
                            el.className = 'word-italic';
                        }
                        el.style.fontStyle = '';
                    }
                });
            } else if (originalLines && originalLines.length > 0) {
                // Agar originalHtmlContent bo'lmasa, lines dan qayta yasaymiz
                originalLines.forEach(line => {
                    if(line.text && line.text.trim()) {
                        const lineDiv = document.createElement('div');
                        lineDiv.className = 'word-line';
                        
                        if(line.html) {
                            lineDiv.innerHTML = line.html;
                        } else {
                            lineDiv.textContent = line.text;
                        }
                        
                        wordContainer.appendChild(lineDiv);
                    }
                });
            } else if (originalFileContent.trim()) {
                // Faqat oddiy text bo'lsa
                const linesArray = originalFileContent.split('\n');
                linesArray.forEach(lineText => {
                    if(lineText.trim()) {
                        const lineDiv = document.createElement('div');
                        lineDiv.className = 'word-line';
                        lineDiv.textContent = lineText;
                        wordContainer.appendChild(lineDiv);
                    }
                });
            } else {
                wordContainer.innerHTML = `
                    <div style="text-align: center; padding: 40px 0; color: var(--telegram-gray);">
                        <i style="font-size: 32px; margin-bottom: 12px; display: block;">📄</i>
                        Fayl matni ko'rsatiladi...
                    </div>
                `;
            }
            
            wordPreview.appendChild(wordContainer);
        }
        
        // ============================================
        // AI TEST ANIQLASH
        // ============================================
        
        async function parseQuestionsWithAI(lines) {
            aiProgress.style.display = 'block';
            updateProgress(0, 'AI testlarni tahlil qilmoqda...');
            
            const questions = [];
            let currentQuestion = null;
            let currentOptions = {};
            let optionCount = 0;
            
            const totalLines = lines.length;
            let processedLines = 0;
            
            for (let i = 0; i < lines.length; i++) {
                const line = lines[i].text;
                if (!line || line.trim().length < 3) continue;
                
                processedLines++;
                const progress = Math.round((processedLines / totalLines) * 100);
                updateProgress(progress, `AI testlarni tahlil qilmoqda... ${progress}%`);
                
                // 1. Savolni aniqlash
                const questionMatch = line.match(/^\s*(\d+)[\.\-\)\s]+(.*)/i);
                if (questionMatch) {
                    const questionNumber = questionMatch[1];
                    let questionText = normalizeText(questionMatch[2]);
                    
                    // "savol" so'zini olib tashlash
                    questionText = questionText.replace(/savol\s*[:\.]?\s*/i, '');
                    
                    // Avvalgi savolni saqlash
                    if (currentQuestion && Object.keys(currentOptions).length > 0) {
                        currentQuestion.A = currentOptions.A || '';
                        currentQuestion.B = currentOptions.B || '';
                        currentQuestion.C = currentOptions.C || '';
                        currentQuestion.D = currentOptions.D || '';
                        questions.push(currentQuestion);
                    }
                    
                    // Yangi savol
                    currentQuestion = {
                        Question: questionText,
                        A: '',
                        B: '',
                        C: '',
                        D: '',
                        correctLetter: null,
                        userSelected: null
                    };
                    currentOptions = {};
                    optionCount = 0;
                    continue;
                }
                
                // 2. Variantlarni aniqlash
                const optionMatch = line.match(/^\s*([A-D])[\)\.]\s*(.*)/i);
                if (optionMatch && currentQuestion) {
                    const letter = optionMatch[1].toUpperCase();
                    const text = normalizeText(optionMatch[2]);
                    
                    currentOptions[letter] = text;
                    optionCount++;
                    
                    // Qalin yoki italic matn to'g'ri javob bo'lishi mumkin
                    if (lines[i].anyBold || lines[i].anyItalic) {
                        currentQuestion.correctLetter = letter;
                    }
                    continue;
                }
                
                // 3. Savol matniga qo'shish
                if (currentQuestion) {
                    if (optionCount === 0) {
                        currentQuestion.Question += ' ' + line;
                    } else if (optionCount > 0 && optionCount <= 4) {
                        const lastLetter = ['A', 'B', 'C', 'D'][optionCount - 1];
                        if (currentOptions[lastLetter]) {
                            currentOptions[lastLetter] += ' ' + line;
                        }
                    }
                }
                
                // 4. To'g'ri javobni aniqlash
                if (currentQuestion && !currentQuestion.correctLetter) {
                    const lowerLine = line.toLowerCase();
                    if (lowerLine.includes("to'g'ri") || lowerLine.includes("togri") || 
                        lowerLine.includes("javob") || lowerLine.includes("correct")) {
                        
                        const letterMatch = line.match(/([A-D])/i);
                        if (letterMatch) {
                            currentQuestion.correctLetter = letterMatch[1].toUpperCase();
                        }
                    }
                }
                
                // CPU'ni haddan tashqari yuklamaslik uchun
                if (i % 5 === 0) {
                    await new Promise(resolve => setTimeout(resolve, 10));
                }
            }
            
            // Oxirgi savolni saqlash
            if (currentQuestion && Object.keys(currentOptions).length > 0) {
                currentQuestion.A = currentOptions.A || '';
                currentQuestion.B = currentOptions.B || '';
                currentQuestion.C = currentOptions.C || '';
                currentQuestion.D = currentOptions.D || '';
                questions.push(currentQuestion);
            }
            
            // Agar savollar topilmasa, sodda parser ishlatamiz
            if (questions.length === 0) {
                return simpleParser(lines);
            }
            
            updateProgress(100, `AI tahlil yakunlandi! ${questions.length} ta savol topildi.`);
            
            setTimeout(() => {
                aiProgress.style.display = 'none';
            }, 1500);
            
            return questions;
        }
        
        function simpleParser(lines) {
            const questions = [];
            let currentQuestion = null;
            let currentOptions = {};
            
            const fullText = lines.map(l => l.text).join('\n');
            const paragraphs = fullText.split(/\n\s*\n/);
            
            for (const paragraph of paragraphs) {
                if (!paragraph.trim()) continue;
                
                const linesInParagraph = paragraph.split('\n').filter(l => l.trim());
                if (linesInParagraph.length < 3) continue;
                
                const firstLine = linesInParagraph[0];
                const questionMatch = firstLine.match(/^\s*(\d+)[\.\-\)\s]+(.*)/i);
                
                if (questionMatch) {
                    if (currentQuestion && Object.keys(currentOptions).length > 0) {
                        currentQuestion.A = currentOptions.A || '';
                        currentQuestion.B = currentOptions.B || '';
                        currentQuestion.C = currentOptions.C || '';
                        currentQuestion.D = currentOptions.D || '';
                        questions.push(currentQuestion);
                    }
                    
                    currentQuestion = {
                        Question: normalizeText(questionMatch[2].replace(/savol\s*[:\.]?\s*/i, '')),
                        A: '', B: '', C: '', D: '',
                        correctLetter: null,
                        userSelected: null
                    };
                    currentOptions = {};
                    
                    for (let i = 1; i < Math.min(linesInParagraph.length, 5); i++) {
                        const optionMatch = linesInParagraph[i].match(/^\s*([A-D])[\)\.]\s*(.*)/i);
                        if (optionMatch) {
                            currentOptions[optionMatch[1].toUpperCase()] = normalizeText(optionMatch[2]);
                        }
                    }
                }
            }
            
            if (currentQuestion && Object.keys(currentOptions).length > 0) {
                currentQuestion.A = currentOptions.A || '';
                currentQuestion.B = currentOptions.B || '';
                currentQuestion.C = currentOptions.C || '';
                currentQuestion.D = currentOptions.D || '';
                questions.push(currentQuestion);
            }
            
            return questions;
        }
        
        // ============================================
        // TEST KO'RINISHI
        // ============================================
        
        function renderTestPreview() {
            testPreview.innerHTML = '';
            
            if(!questions || questions.length === 0) {
                testPreview.innerHTML = `
                    <div style="text-align: center; padding: 40px 0; color: var(--telegram-gray);">
                        <i style="font-size: 32px; margin-bottom: 12px; display: block;">❌</i>
                        Savollar topilmadi.
                    </div>
                `;
                return;
            }
            
            const testContainer = document.createElement('div');
            testContainer.className = 'test-container';
            
            questions.forEach((q, idx) => {
                const questionDiv = document.createElement('div');
                questionDiv.className = 'test-question';
                
                // Savol raqami
                const numberDiv = document.createElement('div');
                numberDiv.className = 'question-number';
                numberDiv.textContent = `${idx + 1}-savol`;
                
                // Savol matni
                const textDiv = document.createElement('div');
                textDiv.className = 'question-text';
                textDiv.textContent = q.Question || '';
                
                // Variantlar
                const optionsDiv = document.createElement('div');
                optionsDiv.className = 'options';
                
                ['A','B','C','D'].forEach(letter => {
                    if(q[letter]) {
                        const isCorrect = (q.correctLetter === letter);
                        const isSelected = (q.userSelected === letter);
                        
                        const optionDiv = document.createElement('div');
                        optionDiv.className = `option ${isCorrect ? 'correct' : ''} ${isSelected ? 'selected' : ''}`;
                        optionDiv.onclick = () => handleCheckboxChange(idx, letter);
                        
                        // Galichka qutisi
                        const checkboxDiv = document.createElement('div');
                        checkboxDiv.className = 'option-checkbox';
                        
                        // Variant harfi
                        const letterSpan = document.createElement('span');
                        letterSpan.className = 'option-letter';
                        letterSpan.textContent = `${letter})`;
                        
                        // Variant matni
                        const textSpan = document.createElement('span');
                        textSpan.className = 'option-text';
                        textSpan.textContent = q[letter];
                        
                        optionDiv.appendChild(checkboxDiv);
                        optionDiv.appendChild(letterSpan);
                        optionDiv.appendChild(textSpan);
                        optionsDiv.appendChild(optionDiv);
                    }
                });
                
                questionDiv.appendChild(numberDiv);
                questionDiv.appendChild(textDiv);
                questionDiv.appendChild(optionsDiv);
                testContainer.appendChild(questionDiv);
            });
            
            testPreview.appendChild(testContainer);
        }
        
        // ============================================
        // GALICHKA BOSHQARUVI
        // ============================================
        
        function handleCheckboxChange(questionIndex, letter) {
            if (questionIndex < 0 || questionIndex >= questions.length) return;
            
            const question = questions[questionIndex];
            
            if (question.userSelected === letter) {
                question.userSelected = null;
                updateStatus(`${questionIndex + 1}-savolda ${letter} variant galichkasi olib tashlandi.`);
            } else {
                question.userSelected = letter;
                updateStatus(`${questionIndex + 1}-savolda ${letter} variant tanlandi.`, 'success');
            }
            
            vibrate(30);
            renderTestPreview();
        }
        
        function clearAllCheckboxes() {
            questions.forEach(q => {
                q.userSelected = null;
            });
            renderTestPreview();
            updateStatus('Barcha galichkalar tozalandi.', 'success');
            vibrate(50);
        }
        
        // ============================================
        // VARIANTLARNI ARALASHTIRISH
        // ============================================
        
        function shuffleQuestionOptions(question) {
            if (!question) return question;
            
            const options = [
                { letter: 'A', text: question.A },
                { letter: 'B', text: question.B },
                { letter: 'C', text: question.C },
                { letter: 'D', text: question.D }
            ];
            
            for (let i = options.length - 1; i > 0; i--) {
                const j = Math.floor(Math.random() * (i + 1));
                [options[i], options[j]] = [options[j], options[i]];
            }
            
            const shuffledQuestion = {
                ...question,
                A: options[0].text,
                B: options[1].text,
                C: options[2].text,
                D: options[3].text,
                userSelected: null
            };
            
            const correctOption = options.find(opt => opt.letter === question.correctLetter);
            if (correctOption) {
                const newIndex = options.indexOf(correctOption);
                shuffledQuestion.correctLetter = ['A', 'B', 'C', 'D'][newIndex];
            }
            
            return shuffledQuestion;
        }
        
        function shuffleAllQuestions() {
            if (!questions.length) return;
            
            const shuffled = questions.map(q => shuffleQuestionOptions(q));
            questions = shuffled;
            renderTestPreview();
            renderWordPreview();
            updateStatus(`${questions.length} ta savol variantlari aralashtirildi.`, 'success');
            vibrate(50);
        }
        
        function restoreOriginalQuestions() {
            if (originalQuestions.length) {
                questions = JSON.parse(JSON.stringify(originalQuestions));
                renderTestPreview();
                renderWordPreview();
                updateStatus(`${questions.length} ta savol asl holatiga qaytarildi.`, 'success');
                vibrate(30);
            }
        }
        
        // ============================================
        // EXCEL CHIQARISH
        // ============================================
        
        function exportToExcel() {
            if(!questions || questions.length === 0) return;
            
            // Yuklovchini ko'rsatish
            convertBtnText.style.display = 'none';
            convertLoader.style.display = 'inline-block';
            convertBtn.disabled = true;
            
            setTimeout(() => {
                const headers = ['Question','A','B','C','D','Answer'];
                const aoa = [headers];
                
                questions.forEach(q => {
                    let answerNum = '';
                    
                    if (q.userSelected) {
                        if(q.userSelected === 'A') answerNum = 1;
                        else if(q.userSelected === 'B') answerNum = 2;
                        else if(q.userSelected === 'C') answerNum = 3;
                        else if(q.userSelected === 'D') answerNum = 4;
                    } else if (q.correctLetter) {
                        if(q.correctLetter === 'A') answerNum = 1;
                        else if(q.correctLetter === 'B') answerNum = 2;
                        else if(q.correctLetter === 'D') answerNum = 3;
                        else if(q.correctLetter === 'D') answerNum = 4;
                    }
                    
                    aoa.push([q.Question||'', q.A||'', q.B||'', q.C||'', q.D||'', answerNum]);
                });
                
                const ws = XLSX.utils.aoa_to_sheet(aoa);
                const wb = XLSX.utils.book_new();
                XLSX.utils.book_append_sheet(wb, ws, 'Test');
                XLSX.writeFile(wb, 'converted_test.xlsx');
                
                // Yuklovchini yashirish
                convertBtnText.style.display = 'inline';
                convertLoader.style.display = 'none';
                convertBtn.disabled = false;
                
                updateStatus(`${questions.length} ta savol Excel formatida saqlandi.`, 'success');
                vibrate(100);
                
            }, 500);
        }
        
        // ============================================
        // FAYL O'QISH BOSHQARUVI
        // ============================================
        
        async function handleFileUpload(file) {
            if (!file) return;
            
            fileName.textContent = file.name;
            updateStatus(`Fayl o'qilmoqda: ${file.name}...`, 'info');
            
            testPreview.innerHTML = '<div style="text-align: center; padding: 40px 0;"><div class="loader"></div><p style="margin-top: 12px;">Fayl o\'qilmoqda...</p></div>';
            wordPreview.innerHTML = '';
            
            questions = [];
            originalQuestions = [];
            originalFileContent = '';
            originalLines = [];
            originalHtmlContent = '';
            
            try {
                const arrayBuffer = await file.arrayBuffer();
                let lines = [];
                
                if(file.name.toLowerCase().endsWith('.pdf')) {
                    currentFileType = 'pdf';
                    lines = await extractLinesFromPDF(arrayBuffer);
                } else {
                    currentFileType = 'docx';
                    lines = await extractLinesFromDocx(arrayBuffer);
                }
                
                updateStatus(`AI yordamida testlarni aniqlash...`, 'info');
                questions = await parseQuestionsWithAI(lines);
                
                questions.forEach(q => q.userSelected = null);
                originalQuestions = JSON.parse(JSON.stringify(questions));
                
                const savolSozi = questions.length === 1 ? 'savol' : 'savol';
                updateStatus(`${questions.length} ta ${savolSozi} topildi.`, 'success');
                
                convertBtn.disabled = questions.length === 0;
                shuffleBtn.disabled = questions.length === 0;
                restoreBtn.disabled = questions.length === 0;
                clearCheckboxesBtn.disabled = questions.length === 0;
                
                renderTestPreview();
                renderWordPreview();
                
                metaInfo.innerHTML = `
                    <strong>${file.name}</strong> - ${currentFileType.toUpperCase()} format<br>
                    ${questions.length} ta savol aniqlangan. Excel faylini yuklab olish uchun "XLSX ga o'tkazish" tugmasini bosing.
                `;
                
            } catch(error) {
                console.error('Xato:', error);
                updateStatus(`Xato: ${error.message}`, 'error');
                aiProgress.style.display = 'none';
                
                testPreview.innerHTML = `
                    <div style="text-align: center; padding: 40px 0; color: var(--telegram-red);">
                        <i style="font-size: 32px; margin-bottom: 12px; display: block;">❌</i>
                        Xato: ${error.message}
                    </div>
                `;
            }
        }
        
        function clearAll() {
            fileInput.value = '';
            fileName.textContent = 'PDF yoki DOCX faylni tanlang';
            testPreview.innerHTML = '<div style="text-align: center; padding: 40px 0; color: var(--telegram-gray);"><i style="font-size: 32px; margin-bottom: 12px; display: block;">📄</i>Testlar ko\'rsatiladi...</div>';
            wordPreview.innerHTML = '<div style="text-align: center; padding: 40px 0; color: var(--telegram-gray);"><i style="font-size: 32px; margin-bottom: 12px; display: block;">📖</i>Asl matn ko\'rsatiladi...</div>';
            updateStatus('Tozalandi. Yangi fayl tanlang.', 'info');
            metaInfo.innerHTML = '<strong>Excel formati:</strong> A=Savol, B=A), C=B), D=C), E=D), F=To\'g\'ri javob raqami (1-4). Galichka qo\'yilgan variantlar F ustuniga yoziladi.';
            
            convertBtn.disabled = true;
            shuffleBtn.disabled = true;
            restoreBtn.disabled = true;
            clearCheckboxesBtn.disabled = true;
            
            questions = [];
            originalQuestions = [];
            originalFileContent = '';
            originalLines = [];
            originalHtmlContent = '';
            aiProgress.style.display = 'none';
            
            vibrate(30);
        }
        
        // ============================================
        // EVENT LISTENERS
        // ============================================
        
        fileInput.addEventListener('change', async (e) => {
            const file = e.target.files[0];
            if (file) {
                handleFileUpload(file);
            }
        });
        
        fileInputWrapper.addEventListener('click', () => {
            fileInput.click();
            vibrate(20);
        });
        
        convertBtn.addEventListener('click', () => {
            exportToExcel();
        });
        
        shuffleBtn.addEventListener('click', () => {
            shuffleAllQuestions();
        });
        
        restoreBtn.addEventListener('click', () => {
            restoreOriginalQuestions();
        });
        
        clearCheckboxesBtn.addEventListener('click', () => {
            clearAllCheckboxes();
        });
        
        clearBtn.addEventListener('click', () => {
            clearAll();
        });
        
        // Drag and drop qo'llab-quvvatlash
        fileInputWrapper.addEventListener('dragover', (e) => {
            e.preventDefault();
            fileInputWrapper.style.borderColor = 'var(--telegram-blue)';
            fileInputWrapper.style.background = '#f0f7ff';
        });
        
        fileInputWrapper.addEventListener('dragleave', () => {
            fileInputWrapper.style.borderColor = 'var(--telegram-border)';
            fileInputWrapper.style.background = 'var(--telegram-light-gray)';
        });
        
        fileInputWrapper.addEventListener('drop', (e) => {
            e.preventDefault();
            fileInputWrapper.style.borderColor = 'var(--telegram-border)';
            fileInputWrapper.style.background = 'var(--telegram-light-gray)';
            
            const file = e.dataTransfer.files[0];
            if (file && (file.name.toLowerCase().endsWith('.pdf') || file.name.toLowerCase().endsWith('.docx'))) {
                fileInput.files = e.dataTransfer.files;
                handleFileUpload(file);
            } else {
                updateStatus('Faqat PDF yoki DOCX fayllarni tashlang!', 'error');
            }
        });
        
        // Tab almashtirish
        function switchTab(tabName) {
            document.querySelectorAll('.nav-item').forEach(item => {
                item.classList.remove('active');
            });
            
            event.currentTarget.classList.add('active');
            
            vibrate(20);
            
            if (tabName === 'home') {
                window.location.href = 'index.html';
            } else if (tabName === 'profile') {
                updateStatus('Profil bo\'limi tez orada ochiladi.', 'info');
            }
        }
        
        // Telegram WebApp integratsiyasi
        document.addEventListener('DOMContentLoaded', function() {
            if (window.Telegram && window.Telegram.WebApp) {
                const tg = window.Telegram.WebApp;
                tg.expand();
                tg.ready();
                
                // Telegram mavzusiga moslashish
                document.querySelector('.header').style.backgroundColor = tg.themeParams.bg_color || '#3390ec';
                document.querySelector('.status-bar').style.backgroundColor = tg.themeParams.bg_color || '#3390ec';
            }
            
            // Boshlang'ich holat
            clearAll();
        });
    </script>
</body>
</html>
