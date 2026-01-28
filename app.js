/**
 * QuizAI Core Logic v2
 * - Excel parsing with SheetJS
 * - AI integration with Gemini 3 Flash Preview
 * - Card-based pagination & Self-selection
 * - Mistake Notebook & Starred Questions
 * - Persistence with LocalStorage
 */

// --- State Management ---
const STORAGE_INDEX_KEY = 'QUIZ_LIBRARY_INDEX';
let allQuizData = [];    // Current active data
let displayData = [];    // Filtered display data
let currentBankID = null;
let apiKey = localStorage.getItem('GEMINI_API_KEY') || '';

// --- DOM Elements ---
const setupView = document.getElementById('setup-view');
const quizView = document.getElementById('quiz-view');
const apiKeyInput = document.getElementById('api-key');
const fileInput = document.getElementById('file-input');
const dropZone = document.getElementById('drop-zone');
const libraryTags = document.getElementById('library-tags');
const progressFill = document.getElementById('progress-fill');
const progressText = document.getElementById('progress-text');
const aiContent = document.getElementById('ai-content');
const toggleMistakes = document.getElementById('toggle-mistakes');
const btnStar = document.getElementById('btn-star');

// --- Initialization ---
let selectedModel = localStorage.getItem('SELECTED_MODEL') || 'gemini';
const modelSelect = document.getElementById('model-select');
if (modelSelect) {
    modelSelect.value = selectedModel;
    modelSelect.addEventListener('change', (e) => {
        selectedModel = e.target.value;
        localStorage.setItem('SELECTED_MODEL', selectedModel);
    });
}

if (apiKey) apiKeyInput.value = apiKey;
renderLibrary();

apiKeyInput.addEventListener('input', (e) => {
    apiKey = e.target.value.trim();
    localStorage.setItem('GEMINI_API_KEY', apiKey);
});

dropZone.addEventListener('click', (e) => {
    if (e.target !== fileInput) fileInput.click();
});

// --- Library Management ---
function getLibraryIndex() {
    return JSON.parse(localStorage.getItem(STORAGE_INDEX_KEY)) || [];
}

function saveLibraryIndex(index) {
    localStorage.setItem(STORAGE_INDEX_KEY, JSON.stringify(index));
}

function renderLibrary() {
    const index = getLibraryIndex();
    libraryTags.innerHTML = '';

    if (index.length === 0) {
        document.getElementById('library-section').style.display = 'none';
        return;
    }

    document.getElementById('library-section').style.display = 'block';
    index.forEach(item => {
        const tag = document.createElement('div');
        tag.className = 'library-tag';
        tag.innerHTML = `
            <span class="tag-name">${item.name}</span>
            <span class="btn-tag-action btn-rename" title="重命名">✏️</span>
            <span class="btn-tag-action btn-delete" title="删除">🗑️</span>
        `;

        // 点击进入
        tag.querySelector('.tag-name').onclick = (e) => {
            e.stopPropagation();
            loadBank(item.id);
        };

        // 重命名
        tag.querySelector('.btn-rename').onclick = (e) => {
            e.stopPropagation();
            const newName = prompt('输入新的题库名称：', item.name);
            if (newName && newName.trim()) {
                renameBank(item.id, newName.trim());
            }
        };

        // 删除
        tag.querySelector('.btn-delete').onclick = (e) => {
            e.stopPropagation();
            if (confirm(`确定要删除题库 "${item.name}" 吗？`)) {
                deleteBank(item.id);
            }
        };

        libraryTags.appendChild(tag);
    });
}

function renameBank(id, newName) {
    const index = getLibraryIndex();
    const item = index.find(i => i.id === id);
    if (item) {
        item.name = newName;
        saveLibraryIndex(index);
        renderLibrary();
    }
}

function deleteBank(id) {
    // 删除索引
    let index = getLibraryIndex();
    index = index.filter(i => i.id !== id);
    saveLibraryIndex(index);
    // 删除数据
    localStorage.removeItem(`QUIZ_DATA_${id}`);
    localStorage.removeItem(`QUIZ_STORE_${id}`);
    renderLibrary();
}

// --- Persistence per Bank ---
const getFileStore = (id) => {
    return JSON.parse(localStorage.getItem(`QUIZ_STORE_${id}`)) || { mistakes: [], starred: [], analyses: {}, lastIndex: 0, corrects: [] };
};
const saveFileStore = (id, store) => {
    localStorage.setItem(`QUIZ_STORE_${id}`, JSON.stringify(store));
};

// --- File Handling ---
fileInput.addEventListener('change', handleFileUpload);

async function handleFileUpload(e) {
    const file = e.target.files[0];
    if (!file) return;

    if (typeof XLSX === 'undefined') {
        alert('解析库未加载');
        return;
    }

    const reader = new FileReader();
    reader.onload = function (e) {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const json = XLSX.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]]);

            if (validateStructure(json)) {
                const id = 'ID_' + Date.now();
                const bankName = file.name.replace(/\.[^/.]+$/, "");

                // 保存到库
                const index = getLibraryIndex();
                index.push({ id, name: bankName, filename: file.name });
                saveLibraryIndex(index);
                localStorage.setItem(`QUIZ_DATA_${id}`, JSON.stringify(json));

                renderLibrary();
                loadBank(id);
            } else {
                alert('表头不正确：请确保包含 题型、题干、选项、答案');
            }
        } catch (err) {
            alert('Excel 解析失败');
        }
    };
    reader.readAsArrayBuffer(file);
}

function validateStructure(data) {
    if (!data.length) return false;
    const required = ['题型', '题干', '选项', '答案'];
    const keys = Object.keys(data[0]).map(k => k.trim());
    return required.every(key => keys.includes(key));
}

function loadBank(id) {
    const data = JSON.parse(localStorage.getItem(`QUIZ_DATA_${id}`));
    if (!data) return alert('找不到题库数据');

    currentBankID = id;
    allQuizData = data.map((q, idx) => ({ ...q, originalIndex: idx }));
    startQuiz();
}

// --- Quiz Logic ---
let currentIndex = 0;
let answered = false;
let isMulti = false;
let selectedOptions = [];

function startQuiz() {
    setupView.style.display = 'none';
    quizView.style.display = 'block';
    toggleMistakes.checked = false;
    filterData(true); // 传入 true 表示初次加载，需要恢复进度
}

function filterData(isInitialLoad = false) {
    const onlyMistakes = toggleMistakes.checked;
    const fileStore = getFileStore(currentBankID);

    if (onlyMistakes) {
        const filtered = allQuizData.filter(q =>
            fileStore.mistakes.includes(q.originalIndex) ||
            fileStore.starred.includes(q.originalIndex)
        );
        if (filtered.length === 0) {
            alert('错题本还是空的');
            toggleMistakes.checked = false;
            displayData = [...allQuizData];
        } else {
            displayData = filtered;
        }
    } else {
        displayData = [...allQuizData];
    }

    if (isInitialLoad && !onlyMistakes) {
        // 读取保存的进度
        currentIndex = Math.min(fileStore.lastIndex || 0, displayData.length - 1);
        if (currentIndex < 0) currentIndex = 0;
    } else {
        currentIndex = 0;
    }
    renderCard();
}

function findField(obj, symbols) {
    if (!obj) return '';
    const keys = Object.keys(obj);
    const match = keys.find(k => symbols.some(s => k.trim().includes(s)));
    return obj[match] || '';
}

function renderCard() {
    const q = displayData[currentIndex];
    if (!q) return;

    const fileStore = getFileStore(currentBankID);
    answered = false;

    document.getElementById('answer-area').style.display = 'none';
    document.getElementById('ai-section').style.display = 'none';
    document.getElementById('submit-area').style.display = 'none';

    if (btnStar) {
        btnStar.className = fileStore.starred.includes(q.originalIndex) ? 'btn-star active' : 'btn-star';
        btnStar.textContent = fileStore.starred.includes(q.originalIndex) ? '★' : '☆';
    }

    document.getElementById('q-type').textContent = findField(q, ['题型']) || '题目';
    document.getElementById('q-text').textContent = findField(q, ['题干']) || '无内容';
    document.getElementById('q-answer').textContent = findField(q, ['答案']) || '未设置';

    const typeText = document.getElementById('q-type').textContent;
    isMulti = typeText.includes('多选') || typeText.includes('多项');
    selectedOptions = [];

    if (isMulti) {
        const submitArea = document.getElementById('submit-area');
        if (submitArea) submitArea.style.display = 'block';
        const btnSubmit = document.getElementById('btn-submit');
        if (btnSubmit) btnSubmit.onclick = () => submitMulti();
    }

    const optionsList = document.getElementById('q-options');
    if (optionsList) {
        optionsList.innerHTML = '';
        const optionsRaw = String(findField(q, ['选项']) || '');
        let options = optionsRaw.split(/\r?\n|;|；|\|/).filter(opt => opt.trim() !== '');
        if (options.length <= 1 && optionsRaw.length > 5) {
            const autoSplit = optionsRaw.split(/(?=[A-D][\.、\-\s：:\|])/).filter(opt => opt.trim());
            if (autoSplit.length > 1) options = autoSplit;
        }

        options.forEach(opt => {
            const li = document.createElement('li');
            li.textContent = opt.trim();
            const char = opt.trim().charAt(0).toUpperCase();
            li.dataset.char = char;
            li.onclick = () => handleOptionClick(li, opt.trim());
            optionsList.appendChild(li);
        });
    }

    const existingAnalysis = fileStore.analyses[q.originalIndex];
    if (existingAnalysis) showResultDirectly(existingAnalysis);

    const progress = ((currentIndex + 1) / displayData.length) * 100;
    if (progressFill) progressFill.style.width = `${progress}%`;
    if (progressText) progressText.textContent = `${currentIndex + 1} / ${displayData.length}`;

    // 自动保存进度
    if (!toggleMistakes.checked) {
        fileStore.lastIndex = currentIndex;
        saveFileStore(currentBankID, fileStore);
    }
}

function handleOptionClick(li, optText) {
    if (answered) return;

    const char = li.dataset.char;

    if (isMulti) {
        // 多选模式：切换选中状态
        if (selectedOptions.includes(char)) {
            selectedOptions = selectedOptions.filter(c => c !== char);
            li.classList.remove('selected');
        } else {
            selectedOptions.push(char);
            li.classList.add('selected');
        }
        return;
    }

    // 单选模式
    const q = displayData[currentIndex];
    const correctAns = String(q['答案']).trim().toUpperCase();

    answered = true;
    const fileStore = getFileStore(currentBankID);
    const resultStatus = document.getElementById('result-status');

    if (char === correctAns) {
        li.classList.add('selected-correct');
        resultStatus.textContent = '✅ 回答正确！';
        resultStatus.className = 'result-banner result-correct';
        if (!fileStore.corrects.includes(q.originalIndex)) {
            fileStore.corrects.push(q.originalIndex);
        }
        fileStore.mistakes = fileStore.mistakes.filter(idx => idx !== q.originalIndex);
    } else {
        li.classList.add('selected-wrong');
        resultStatus.textContent = '❌ 回答错误';
        resultStatus.className = 'result-banner result-wrong';
        if (!fileStore.mistakes.includes(q.originalIndex)) {
            fileStore.mistakes.push(q.originalIndex);
        }
        fileStore.corrects = fileStore.corrects.filter(idx => idx !== q.originalIndex);
    }
    saveFileStore(currentBankID, fileStore);
    showPostAnswerUI(fileStore, q);
}

function submitMulti() {
    if (answered || selectedOptions.length === 0) return;

    answered = true;
    const submitArea = document.getElementById('submit-area');
    if (submitArea) submitArea.style.display = 'none';

    const q = displayData[currentIndex];
    const rawAnswer = String(q['答案']).trim().toUpperCase();
    const correctChars = rawAnswer.match(/[A-Z]/g)?.sort().join('') || '';
    const selectedChars = selectedOptions.sort().join('');

    const fileStore = getFileStore(currentBankID);
    const resultStatus = document.getElementById('result-status');
    const optionsList = document.getElementById('q-options');

    if (selectedChars === correctChars) {
        resultStatus.textContent = '✅ 回答正确！';
        resultStatus.className = 'result-banner result-correct';
        if (!fileStore.corrects.includes(q.originalIndex)) {
            fileStore.corrects.push(q.originalIndex);
        }
        fileStore.mistakes = fileStore.mistakes.filter(idx => idx !== q.originalIndex);

        Array.from(optionsList?.children || []).forEach(li => {
            if (selectedOptions.includes(li.dataset.char)) {
                li.classList.remove('selected');
                li.classList.add('selected-correct');
            }
        });
    } else {
        resultStatus.textContent = '❌ 回答错误';
        resultStatus.className = 'result-banner result-wrong';
        Array.from(optionsList?.children || []).forEach(li => {
            const char = li.dataset.char;
            if (selectedOptions.includes(char)) {
                li.classList.remove('selected');
                if (correctChars.includes(char)) {
                    li.classList.add('selected-correct');
                } else {
                    li.classList.add('selected-wrong');
                }
            }
        });

        if (!fileStore.mistakes.includes(q.originalIndex)) {
            fileStore.mistakes.push(q.originalIndex);
        }
        fileStore.corrects = fileStore.corrects.filter(idx => idx !== q.originalIndex);
    }
    saveFileStore(currentBankID, fileStore);
    showPostAnswerUI(fileStore, q);
}

function showPostAnswerUI(fileStore, q) {
    const answerArea = document.getElementById('answer-area');
    if (answerArea) {
        answerArea.style.display = 'block';
        const existingAnalysis = fileStore.analyses[q.originalIndex];
        if (!existingAnalysis && !document.querySelector('.analyze-trigger')) {
            const btn = document.createElement('button');
            btn.className = 'btn btn-primary analyze-trigger';
            btn.textContent = '获取 AI 解析';
            btn.onclick = () => triggerAIAnalysis();
            answerArea.appendChild(btn);
        } else if (existingAnalysis) {
            showResultDirectly(existingAnalysis);
        }
    }
}

function showResultDirectly(analysisText) {
    const answerArea = document.getElementById('answer-area');
    const aiSection = document.getElementById('ai-section');
    if (answerArea) answerArea.style.display = 'block';
    if (aiSection) {
        aiSection.style.display = 'block';
        aiContent.innerHTML = marked.parse(analysisText);
        renderMath(aiContent);
    }
    const trigger = document.querySelector('.analyze-trigger');
    if (trigger) trigger.remove();
}

btnStar.onclick = () => {
    const q = displayData[currentIndex];
    const fileStore = getFileStore(currentBankID);
    const pos = fileStore.starred.indexOf(q.originalIndex);
    if (pos > -1) fileStore.starred.splice(pos, 1);
    else fileStore.starred.push(q.originalIndex);
    saveFileStore(currentBankID, fileStore);
    renderCard();
};

toggleMistakes.onchange = () => filterData();

document.getElementById('btn-next').onclick = () => {
    if (currentIndex < displayData.length - 1) { currentIndex++; renderCard(); }
};

document.getElementById('btn-prev').onclick = () => {
    if (currentIndex > 0) { currentIndex--; renderCard(); }
};

document.getElementById('btn-back').onclick = () => {
    quizView.style.display = 'none';
    setupView.style.display = 'block';
};

async function triggerAIAnalysis() {
    if (!apiKey) return alert('请设置 API Key');
    const q = displayData[currentIndex];
    const triggerBtn = document.querySelector('.analyze-trigger');
    const aiSection = document.getElementById('ai-section');

    try {
        triggerBtn.disabled = true;
        triggerBtn.textContent = '正在获取分析...';
        aiSection.style.display = 'block';
        aiContent.innerHTML = '正在分析...';

        const prompt = `你是教育专家。请对以下题目进行【动态深度】解析：
题干：${findField(q, ['题干'])}
选项：${findField(q, ['选项'])}
答案：${findField(q, ['答案'])}

指令目标：
1. **智能适应**：请根据题目复杂度评估深度。如果是直观的常识或简单定义，请保持【极度精简】；如果涉及逻辑推导、计算、或极易混淆的干扰项，请务必【拆解透彻】，优先级为：讲清讲透 > 节省Token。
2. **结构要求**（按需选用）：
   - **核心逻辑**：解析正确项的推导过程或知识点。
   - **易错/辨析**：仅在题目复杂或有陷阱时提供，对比干扰项。
   - **记忆钩子**：提供精炼的口诀或联想。
3. **格式规范**：若含数学公式、单位（Ω、μ等）或符号，必须使用标准的LaTeX格式包裹在$中，如$10^{-2}$、$\\Omega$。`;

        let apiUrl, options;

        if (selectedModel === 'gemini') {
            apiUrl = `https://generativelanguage.googleapis.com/v1beta/models/gemini-pro:generateContent?key=${apiKey}`; // 升级到 gemini-pro 稳定性更好
            options = {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }] })
            };
        } else if (selectedModel === 'qwen') {
            apiUrl = `https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions`;
            options = {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Authorization': `Bearer ${apiKey}`
                },
                body: JSON.stringify({
                    model: 'qwen3-vl-flash',
                    messages: [{ role: 'user', content: prompt }]
                })
            };
        }

        const response = await fetch(apiUrl, options);
        const result = await response.json();
        if (!response.ok) throw new Error(result.error ? (result.error.message || result.error) : 'API 错误');

        let analysis = "";
        if (selectedModel === 'gemini') {
            analysis = result.candidates[0].content.parts[0].text;
        } else if (selectedModel === 'qwen') {
            analysis = result.choices[0].message.content;
        }

        const fileStore = getFileStore(currentBankID);
        fileStore.analyses[q.originalIndex] = analysis;
        saveFileStore(currentBankID, fileStore);

        aiContent.innerHTML = marked.parse(analysis);
        renderMath(aiContent);
        triggerBtn.remove();
    } catch (error) {
        aiContent.innerHTML = `<span style="color:#ef4444">失败: ${error.message}</span>`;
        triggerBtn.disabled = false;
        triggerBtn.textContent = '重试分析';
    }
}

// --- Overview Modal Logic ---
const overviewOverlay = document.getElementById('overview-overlay');
const btnOverview = document.getElementById('btn-overview');
const btnCloseOverview = document.getElementById('btn-close-overview');
const overviewGrid = document.getElementById('overview-grid');

if (btnOverview) {
    btnOverview.addEventListener('click', () => {
        if (!currentBankID) return alert('请先载入题库');
        renderOverview();
        if (overviewOverlay) overviewOverlay.style.display = 'flex';
    });
}

if (btnCloseOverview) {
    btnCloseOverview.addEventListener('click', () => {
        if (overviewOverlay) overviewOverlay.style.display = 'none';
    });
}

if (overviewOverlay) {
    overviewOverlay.addEventListener('click', (e) => {
        if (e.target === overviewOverlay) overviewOverlay.style.display = 'none';
    });
}

function renderOverview() {
    if (!overviewGrid) return;
    overviewGrid.innerHTML = '';
    const fileStore = getFileStore(currentBankID);

    allQuizData.forEach((q, idx) => {
        const item = document.createElement('div');
        item.className = 'grid-item';
        const originIdx = q.originalIndex;
        const isMistake = fileStore.mistakes.includes(originIdx);
        const isCorrect = fileStore.corrects.includes(originIdx);

        if (isMistake) item.classList.add('wrong');
        else if (isCorrect) item.classList.add('correct');
        else item.classList.add('unanswered');

        if (displayData[currentIndex]?.originalIndex === originIdx) {
            item.classList.add('current');
        }

        item.textContent = idx + 1;
        item.onclick = () => {
            if (toggleMistakes.checked) {
                const targetIdx = displayData.findIndex(dq => dq.originalIndex === originIdx);
                if (targetIdx > -1) {
                    currentIndex = targetIdx;
                    renderCard();
                    overviewOverlay.style.display = 'none';
                } else {
                    alert('该题目不在当前筛选范围内（仅看错题）。');
                }
            } else {
                currentIndex = idx;
                renderCard();
                overviewOverlay.style.display = 'none';
            }
        };
        overviewGrid.appendChild(item);
    });
}

function renderMath(el) {
    if (typeof renderMathInElement === 'function') {
        renderMathInElement(el, {
            delimiters: [
                { left: "$$", right: "$$", display: true },
                { left: "$", right: "$", display: false },
                { left: "\\(", right: "\\)", display: false },
                { left: "\\[", right: "\\]", display: true }
            ],
            throwOnError: false
        });
    }
}
