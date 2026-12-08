let currentLang = 'en';
let currentTheme = 'dark';
let processedData = [];

document.documentElement.setAttribute('data-theme', 'dark');

const translations = {
	en: {
		mainTitle: 'Birthday Extractor Tool',
		exampleTitle: 'Example',
		inputLabel: 'Input:',
		outputLabel: 'Output:',
		exampleDesc: 'ID Format: Position 2-3 = Year, 4-5 = Month, 6-7 = Day',
		exampleFormat: 'Format: DD-MM-YYYY',
		singleLabel: 'Single ID Card Number',
		multipleLabel: 'Multiple ID Numbers (one per line)',
		fileLabel: 'Upload Excel/CSV File',
		uploadText: '📁 Click to upload or drag file here',
		uploadHint: 'Supports XLSX, XLS, CSV files',
		convertBtn: '🔄 Convert',
		copyBtn: '📋 Copy Result',
		downloadBtn: '📥 Download Excel',
		clearBtn: '🗑️ Clear',
		resultTitle: 'Results'
	},
	ar: {
		mainTitle: 'استخراج تاريخ الميلاد من رقم البطاقة',
		exampleTitle: 'مثال',
		inputLabel: 'رقم البطاقة :',
		outputLabel: 'تاريخ الميلاد :',
		exampleDesc: 'صيغة الرقم: الموضع 2-3 = السنة، 4-5 = الشهر، 6-7 = اليوم',
		exampleFormat: 'الصيغة: يوم-شهر-سنة',
		singleLabel: 'رقم بطاقة واحد',
		multipleLabel: 'أرقام بطاقات متعددة (رقم في كل سطر)',
		fileLabel: 'تحميل ملف Excel/CSV',
		uploadText: '📁 اضغط للتحميل أو اسحب الملف هنا',
		uploadHint: 'يدعم ملفات XLSX, XLS, CSV',
		convertBtn: '🔄 تحويل',
		copyBtn: '📋 نسخ النتيجة',
		downloadBtn: '📥 تحميل Excel',
		clearBtn: '🗑️ مسح',
		resultTitle: 'النتائج'
	}
};

function extractBirthday(idNumber) {
	const idStr = String(idNumber).trim();
	if (!/^\d{14}$/.test(idStr)) return 'Invalid ID';

	const year = idStr.substring(1, 3);
	const month = idStr.substring(3, 5);
	const day = idStr.substring(5, 7);

	const fullYear = parseInt(year) > 50 ? '19' + year : '20' + year;

	return `${parseInt(day)}-${parseInt(month)}-${fullYear}`;
}

function convertIds() {
	processedData = [];
	const singleId = document.getElementById('singleId').value.trim();
	const multipleIds = document.getElementById('multipleIds').value.trim();

	if (singleId) {
		processedData.push({
			name: '',
			idNumber: singleId,
			birthday: extractBirthday(singleId)
		});
	}

	if (multipleIds) {
		const ids = multipleIds.split('\n').filter(id => id.trim());
		ids.forEach(id => {
			processedData.push({
				name: '',
				idNumber: id.trim(),
				birthday: extractBirthday(id.trim())
			});
		});
	}

	displayResults();
}

function handleFileUpload(event) {
    const inputEl = event.target;
    const file = inputEl.files[0];
    if (!file) return;

    // Clear previous inputs and results so new upload replaces them automatically
    processedData = [];
    const singleInput = document.getElementById('singleId');
    const multipleInput = document.getElementById('multipleIds');
    if (singleInput) singleInput.value = '';
    if (multipleInput) multipleInput.value = '';
    const resultSection = document.getElementById('resultSection');
    if (resultSection) resultSection.style.display = 'none';

    const reader = new FileReader();

    if (file.name.endsWith('.csv')) {
        reader.onload = function(e) {
            Papa.parse(e.target.result, {
                header: false,
                complete: function(results) {
                    processFileData(results.data);
                    // Allow re-uploading the same file name again
                    inputEl.value = '';
                }
            });
        };
        reader.readAsText(file);
    } else {
        reader.onload = function(e) {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, {type: 'array'});
            const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
            const jsonData = XLSX.utils.sheet_to_json(firstSheet, {header: 1, defval: ''});
            processFileData(jsonData);
            // Allow re-uploading the same file name again
            inputEl.value = '';
        };
        reader.readAsArrayBuffer(file);
    }
}

function processFileData(rows) {
	// rows = array of arrays (no header assumed). The ID is found by content
	// (a 14-digit number), the name is the longest text cell in the row.
	processedData = [];
	rows.forEach(row => {
		if (!Array.isArray(row)) return;
		const cells = row.map(c => String(c == null ? '' : c).trim());
		let idCell = cells.find(c => /^\d{14}$/.test(c));
		if (!idCell) {
			// fallback: any long digit-only cell (e.g. ID with a missing digit) so it shows as Invalid
			idCell = cells.find(c => /^\d{10,}$/.test(c));
		}
		if (!idCell) return;
		const name = cells
			.filter(c => c && !/^[\d\s.,-]+$/.test(c))
			.sort((a, b) => b.length - a.length)[0] || '';
		processedData.push({
			name: name,
			idNumber: idCell,
			birthday: extractBirthday(idCell)
		});
	});
	displayResults();
}

function displayResults() {
	if (processedData.length === 0) {
		alert(currentLang === 'en' ? 'Please enter ID numbers or upload a file' : 'الرجاء إدخال أرقام البطاقات أو تحميل ملف');
		return;
	}

	const resultSection = document.getElementById('resultSection');
	const resultBox = document.getElementById('resultBox');

	let html = '<table><thead><tr>';
	html += '<th>' + (currentLang === 'en' ? 'Name' : 'الاسم') + '</th>';
	html += '<th>' + (currentLang === 'en' ? 'ID Number' : 'رقم البطاقة') + '</th>';
	html += '<th>' + (currentLang === 'en' ? 'Birthday' : 'تاريخ الميلاد') + '</th>';
	html += '</tr></thead><tbody>';

	processedData.forEach(item => {
		html += '<tr>';
		html += '<td>' + (item.name || '-') + '</td>';
		html += '<td>' + item.idNumber + '</td>';
		html += '<td>' + item.birthday + '</td>';
		html += '</tr>';
	});

	html += '</tbody></table>';
	resultBox.innerHTML = html;
	resultSection.style.display = 'block';
}

function copyResult() {
	if (processedData.length === 0) {
		alert(currentLang === 'en' ? 'No results to copy' : 'لا توجد نتائج للنسخ');
		return;
	}

	let text = '';
	processedData.forEach(item => {
		text += `${item.name || ''}\t${item.idNumber}\t${item.birthday}\n`;
	});

	navigator.clipboard.writeText(text).then(() => {
		alert(currentLang === 'en' ? 'Results copied to clipboard!' : 'تم نسخ النتائج!');
	});
}

function downloadExcel() {
	if (processedData.length === 0) {
		alert(currentLang === 'en' ? 'No data to download' : 'لا توجد بيانات للتحميل');
		return;
	}

	const worksheet = XLSX.utils.json_to_sheet(processedData.map(item => ({
		'Name': item.name || '',
		'ID Number': item.idNumber,
		'Birthday': item.birthday
	})));

	const workbook = XLSX.utils.book_new();
	XLSX.utils.book_append_sheet(workbook, worksheet, 'Birthdays');
	XLSX.writeFile(workbook, 'HR_Birthdays_Extract.xlsx');
}

function clearAll() {
	document.getElementById('singleId').value = '';
	document.getElementById('multipleIds').value = '';
	document.getElementById('fileInput').value = '';
	document.getElementById('resultSection').style.display = 'none';
	processedData = [];
}

function toggleLanguage() {
	currentLang = currentLang === 'en' ? 'ar' : 'en';
	document.getElementById('langBtn').textContent = currentLang === 'en' ? 'ع' : 'EN';
	document.querySelector('.container').classList.toggle('ar', currentLang === 'ar');
	document.documentElement.setAttribute('dir', currentLang === 'ar' ? 'rtl' : 'ltr');

	Object.keys(translations[currentLang]).forEach(key => {
		const element = document.getElementById(key);
		if (element) {
			if (element.tagName === 'INPUT' || element.tagName === 'TEXTAREA') {
				element.placeholder = translations[currentLang][key];
			} else {
				element.textContent = translations[currentLang][key];
			}
		}
	});

	if (processedData.length > 0) {
		displayResults();
	}
}

function toggleTheme() {
	currentTheme = currentTheme === 'light' ? 'dark' : 'light';
	document.documentElement.setAttribute('data-theme', currentTheme);
	document.getElementById('themeBtn').textContent = currentTheme === 'light' ? '🌙' : '☀️';
}

// Wire up events after DOM is ready
window.addEventListener('DOMContentLoaded', () => {
	const langBtn = document.getElementById('langBtn');
	const themeBtn = document.getElementById('themeBtn');
	const convertBtn = document.getElementById('convertBtn');
	const copyBtn = document.getElementById('copyBtn');
	const downloadBtn = document.getElementById('downloadBtn');
	const clearBtn = document.getElementById('clearBtn');
	const fileUpload = document.querySelector('.file-upload');
	const fileInput = document.getElementById('fileInput');

	if (langBtn) langBtn.addEventListener('click', toggleLanguage);
	if (themeBtn) themeBtn.addEventListener('click', toggleTheme);
	if (convertBtn) convertBtn.addEventListener('click', convertIds);
	if (copyBtn) copyBtn.addEventListener('click', copyResult);
	if (downloadBtn) downloadBtn.addEventListener('click', downloadExcel);
	if (clearBtn) clearBtn.addEventListener('click', clearAll);
	if (fileUpload && fileInput) {
		fileUpload.addEventListener('click', () => fileInput.click());
		fileInput.addEventListener('change', handleFileUpload);
	}
});
