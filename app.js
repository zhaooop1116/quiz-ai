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
    return JSON.parse(localStorage.getItem(`QUIZ_STORE_${id}`)) || { mistakes: [], starred: [], analyses: {} };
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
    filterData();
}

function filterData() {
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

    currentIndex = 0;
    renderCard();
}

function renderCard() {
    const q = displayData[currentIndex];
    const fileStore = getFileStore(currentBankID);
    answered = false;

    document.getElementById('answer-area').style.display = 'none';
    document.getElementById('ai-section').style.display = 'none';
    document.getElementById('submit-area').style.display = 'none';

    btnStar.className = fileStore.starred.includes(q.originalIndex) ? 'btn-star active' : 'btn-star';
    btnStar.textContent = fileStore.starred.includes(q.originalIndex) ? '★' : '☆';

    const findField = (prefixes) => {
        const keys = Object.keys(q);
        const match = keys.find(k => prefixes.some(p => k.trim().includes(p)));
        return q[match];
    };

    document.getElementById('q-type').textContent = findField(['题型']) || '题目';
    document.getElementById('q-text').textContent = findField(['题干']) || '无内容';
    document.getElementById('q-answer').textContent = findField(['答案']) || '未设置';

    const typeText = document.getElementById('q-type').textContent;
    isMulti = typeText.includes('多选') || typeText.includes('多项');
    selectedOptions = [];

    if (isMulti) {
        document.getElementById('submit-area').style.display = 'block';
        document.getElementById('btn-submit').onclick = () => submitMulti();
    }

    const optionsList = document.getElementById('q-options');
    optionsList.innerHTML = '';
    const optionsRaw = String(findField(['选项']) || '');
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

    const existingAnalysis = fileStore.analyses[q.originalIndex];
    if (existingAnalysis) showResultDirectly(existingAnalysis);

    const progress = ((currentIndex + 1) / displayData.length) * 100;
    progressFill.style.width = `${progress}%`;
    progressText.textContent = `${currentIndex + 1} / ${displayData.length}`;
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

    // 单选模式：原逻辑
    const q = displayData[currentIndex];
    const correctAns = String(q['答案']).trim().toUpperCase();

    answered = true;
    const fileStore = getFileStore(currentBankID);
    const resultStatus = document.getElementById('result-status');
    const answerArea = document.getElementById('answer-area');

    if (char === correctAns) {
        li.classList.add('selected-correct');
        resultStatus.textContent = '✅ 回答正确！';
        resultStatus.className = 'result-banner result-correct';
    } else {
        li.classList.add('selected-wrong');
        resultStatus.textContent = '❌ 回答错误';
        resultStatus.className = 'result-banner result-wrong';
        if (!fileStore.mistakes.includes(q.originalIndex)) {
            fileStore.mistakes.push(q.originalIndex);
            saveFileStore(currentBankID, fileStore);
        }
    }

    showPostAnswerUI(fileStore, q);
}

function submitMulti() {
    if (answered || selectedOptions.length === 0) return;

    answered = true;
    document.getElementById('submit-area').style.display = 'none';

    const q = displayData[currentIndex];
    const rawAnswer = String(q['答案']).trim().toUpperCase();
    // 提取答案中的字母，并排序
    const correctChars = rawAnswer.match(/[A-Z]/g)?.sort().join('') || '';
    const selectedChars = selectedOptions.sort().join('');

    const fileStore = getFileStore(currentBankID);
    const resultStatus = document.getElementById('result-status');
    const optionsList = document.getElementById('q-options');

    if (selectedChars === correctChars) {
        resultStatus.textContent = '✅ 回答正确！';
        resultStatus.className = 'result-banner result-correct';
        // 标记所有选中的为正确
        Array.from(optionsList.children).forEach(li => {
            if (selectedOptions.includes(li.dataset.char)) {
                li.classList.remove('selected');
                li.classList.add('selected-correct');
            }
        });
    } else {
        resultStatus.textContent = '❌ 回答错误';
        resultStatus.className = 'result-banner result-wrong';
        // 标记选错的
        Array.from(optionsList.children).forEach(li => {
            const char = li.dataset.char;
            if (selectedOptions.includes(char)) {
                li.classList.remove('selected');
                if (correctChars.includes(char)) {
                    li.classList.add('selected-correct');
                } else {
                    li.classList.add('selected-wrong');
                }
            } else if (correctChars.includes(char)) {
                // 漏选的也稍微提示一下？这里保持简单，只标红选错的
            }
        });

        if (!fileStore.mistakes.includes(q.originalIndex)) {
            fileStore.mistakes.push(q.originalIndex);
            saveFileStore(currentBankID, fileStore);
        }
    }

    showPostAnswerUI(fileStore, q);
}

function showPostAnswerUI(fileStore, q) {
    const answerArea = document.getElementById('answer-area');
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

function showResultDirectly(analysisText) {
    const answerArea = document.getElementById('answer-area');
    const aiSection = document.getElementById('ai-section');
    answerArea.style.display = 'block';
    aiSection.style.display = 'block';
    aiContent.innerHTML = marked.parse(analysisText);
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
        triggerBtn.textContent = '正在获取极简解析...';
        aiSection.style.display = 'block';
        aiContent.innerHTML = '正在分析...';

        const prompt = `你是教育专家。请对以下题目进行【极度精简】的解析（节省Token）：
题干：${q['题干']}
选项：${q['选项']}
答案：${q['答案']}
Markdown格式：1.逻辑(一句话) 2.记忆(口诀) 3.区分(1点)。`;

        const response = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/gemini-3-flash-preview:generateContent?key=${apiKey}`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }] })
        });

        const result = await response.json();
        if (!response.ok) throw new Error(result.error ? result.error.message : 'API 错误');

        const analysis = result.candidates[0].content.parts[0].text;
        const fileStore = getFileStore(currentBankID);
        fileStore.analyses[q.originalIndex] = analysis;
        saveFileStore(currentBankID, fileStore);

        aiContent.innerHTML = marked.parse(analysis);
        triggerBtn.remove();
    } catch (error) {
        aiContent.innerHTML = `<span style="color:#ef4444">失败: ${error.message}</span>`;
        triggerBtn.disabled = false;
        triggerBtn.textContent = '重试分析';
    }
}
