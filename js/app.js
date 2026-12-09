const STORAGE_RECORDS_KEY = 'school_attendance_records_v1';
const STORAGE_SETTINGS_KEY = 'school_attendance_settings_v1';

let records = [];
let settings = {
    officialStart: '07:00',
    officialEnd: '13:30',
    schoolName: '',
    eduDept: 'الإدارة العامة للتعليم',
    recorderName: '',
    principalName: '',
    logoDataUrl: ''
};

let linkedExcelFileHandle = null;
let linkedExcelFileName = '';

document.addEventListener('DOMContentLoaded', () => {
    loadSettings();
    loadRecords();
    setDefaultFormValues();
    applySettingsToUI();
    onRecordTypeChange();
    renderTable();
    updateStats();
    updateSavedNamesDatalist();
});

function setDefaultFormValues() {
    const today = new Date();
    const yyyy = today.getFullYear();
    const mm = String(today.getMonth() + 1).padStart(2, '0');
    const dd = String(today.getDate()).padStart(2, '0');
    document.getElementById('recordDate').value = `${yyyy}-${mm}-${dd}`;
    updateHijriPreview();

    const hh = String(today.getHours()).padStart(2, '0');
    const min = String(today.getMinutes()).padStart(2, '0');
    document.getElementById('actualArrivalTime').value = `${hh}:${min}`;
    document.getElementById('permissionOutTime').value = `${hh}:${min}`;
}

function gregorianToHijriString(gregDateStr) {
    if (!gregDateStr) return '--/--/---- هـ';
    try {
        const parts = gregDateStr.split('-');
        const dateObj = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]), 12, 0, 0);
        const formatter = new Intl.DateTimeFormat('en-u-ca-islamic-umalqura', {
            day: '2-digit',
            month: '2-digit',
            year: 'numeric'
        });
        const formattedParts = formatter.formatToParts(dateObj);
        const day = formattedParts.find(p => p.type === 'day')?.value || '01';
        const month = formattedParts.find(p => p.type === 'month')?.value || '01';
        const year = formattedParts.find(p => p.type === 'year')?.value || '1447';
        return `${year}/${month}/${day} هـ`;
    } catch (e) {
        return gregDateStr;
    }
}

function updateHijriPreview() {
    const gregVal = document.getElementById('recordDate').value;
    document.getElementById('hijriDatePreview').textContent = gregorianToHijriString(gregVal);
}

function timeToMinutes(timeStr) {
    if (!timeStr || !timeStr.includes(':')) return null;
    const [h, m] = timeStr.split(':').map(Number);
    return (h * 60) + m;
}

function onRecordTypeChange() {
    const type = document.getElementById('recordType').value;
    const arrivalGroup = document.getElementById('actualArrivalGroup');
    const permOutGroup = document.getElementById('permissionOutGroup');
    const permRetGroup = document.getElementById('permissionReturnGroup');
    const calcLabel = document.getElementById('calcResultLabel');

    if (type === 'تأخير') {
        arrivalGroup.style.display = 'flex';
        permOutGroup.style.display = 'none';
        permRetGroup.style.display = 'none';
        calcLabel.textContent = 'مدة التأخير المحتسبة تلقائياً';
    } else if (type === 'غياب') {
        arrivalGroup.style.display = 'none';
        permOutGroup.style.display = 'none';
        permRetGroup.style.display = 'none';
        calcLabel.textContent = 'ساعات ودقائق الغياب (يوم كامل تلقائياً)';
    } else if (type === 'استئذان') {
        arrivalGroup.style.display = 'none';
        permOutGroup.style.display = 'flex';
        permRetGroup.style.display = 'flex';
        calcLabel.textContent = 'مدة الاستئذان المحتسبة تلقائياً';
    }
    calculateAutoDurations();
}

function calculateAutoDurations() {
    const type = document.getElementById('recordType').value;
    const startMins = timeToMinutes(settings.officialStart) ?? (7 * 60);
    const endMins = timeToMinutes(settings.officialEnd) ?? (13 * 60 + 30);

    let diffMinutes = 0;

    if (type === 'تأخير') {
        const arrivalVal = document.getElementById('actualArrivalTime').value;
        const arrivalMins = timeToMinutes(arrivalVal);
        if (arrivalMins !== null && arrivalMins > startMins) {
            diffMinutes = arrivalMins - startMins;
        } else {
            diffMinutes = 0;
        }
    } else if (type === 'غياب') {
        diffMinutes = Math.max(0, endMins - startMins);
    } else if (type === 'استئذان') {
        const outVal = document.getElementById('permissionOutTime').value;
        const retVal = document.getElementById('permissionReturnTime').value;
        const outMins = timeToMinutes(outVal);
        const retMins = retVal ? timeToMinutes(retVal) : endMins;

        if (outMins !== null && retMins !== null && retMins > outMins) {
            diffMinutes = retMins - outMins;
        } else {
            diffMinutes = 0;
        }
    }

    const hours = Math.floor(diffMinutes / 60);
    const minutes = diffMinutes % 60;

    document.getElementById('calcHours').textContent = hours;
    document.getElementById('calcMinutes').textContent = minutes;
    document.getElementById('calcTotalMinutes').textContent = diffMinutes;

    return { hours, minutes, totalMinutes: diffMinutes };
}

async function handleRecordSubmit(event) {
    event.preventDefault();

    const editId = document.getElementById('editRecordId').value;
    const name = document.getElementById('personName').value.trim();
    const role = document.getElementById('personRole').value.trim() || '-';
    const type = document.getElementById('recordType').value;
    const gregDate = document.getElementById('recordDate').value;
    const hijriDate = gregorianToHijriString(gregDate);
    const excuse = document.getElementById('excuseStatus').value;
    const notes = document.getElementById('recordNotes').value.trim();

    const { hours, minutes, totalMinutes } = calculateAutoDurations();

    let actualTimeDisplay = '-';
    let rawArrival = '';
    let rawPermOut = '';
    let rawPermReturn = '';

    if (type === 'تأخير') {
        rawArrival = document.getElementById('actualArrivalTime').value;
        actualTimeDisplay = `حضور: ${rawArrival || '--:--'}`;
    } else if (type === 'غياب') {
        actualTimeDisplay = `يوم كامل (${settings.officialStart} - ${settings.officialEnd})`;
    } else if (type === 'استئذان') {
        rawPermOut = document.getElementById('permissionOutTime').value;
        rawPermReturn = document.getElementById('permissionReturnTime').value;
        actualTimeDisplay = `خروج: ${rawPermOut || '--:--'} | عودة: ${rawPermReturn || settings.officialEnd}`;
    }

    const recordObj = {
        id: editId ? Number(editId) : Date.now(),
        name,
        role,
        type,
        gregDate,
        hijriDate,
        actualTimeDisplay,
        rawArrival,
        rawPermOut,
        rawPermReturn,
        hours,
        minutes,
        totalMinutes,
        excuse,
        notes
    };

    if (editId) {
        const idx = records.findIndex(r => r.id === Number(editId));
        if (idx !== -1) records[idx] = recordObj;
        showToast('تم تحديث السجل بنجاح', 'success');
    } else {
        records.unshift(recordObj);
        showToast('تم تسجيل الحركة بنجاح', 'success');
    }

    saveRecordsToLocal();
    renderTable();
    updateStats();
    updateSavedNamesDatalist();
    resetForm();

    await syncToLinkedExcel();
}

function resetForm() {
    document.getElementById('editRecordId').value = '';
    document.getElementById('personName').value = '';
    document.getElementById('personRole').value = '';
    document.getElementById('recordNotes').value = '';
    document.getElementById('btnSubmitForm').innerHTML = '<i class="fa-solid fa-plus-circle"></i> حفظ وتسجيل الحركة';
    document.getElementById('btnCancelEdit').style.display = 'none';
    setDefaultFormValues();
    onRecordTypeChange();
}

function editRecord(id) {
    const rec = records.find(r => r.id === id);
    if (!rec) return;

    document.getElementById('editRecordId').value = rec.id;
    document.getElementById('personName').value = rec.name;
    document.getElementById('personRole').value = rec.role === '-' ? '' : rec.role;
    document.getElementById('recordType').value = rec.type;
    document.getElementById('recordDate').value = rec.gregDate;
    updateHijriPreview();

    if (rec.type === 'تأخير') {
        document.getElementById('actualArrivalTime').value = rec.rawArrival || '';
    } else if (rec.type === 'استئذان') {
        document.getElementById('permissionOutTime').value = rec.rawPermOut || '';
        document.getElementById('permissionReturnTime').value = rec.rawPermReturn || '';
    }

    document.getElementById('excuseStatus').value = rec.excuse;
    document.getElementById('recordNotes').value = rec.notes || '';

    onRecordTypeChange();
    document.getElementById('btnSubmitForm').innerHTML = '<i class="fa-solid fa-floppy-disk"></i> حفظ التعديلات';
    document.getElementById('btnCancelEdit').style.display = 'inline-flex';
    window.scrollTo({ top: 0, behavior: 'smooth' });
}

async function deleteRecord(id) {
    if (!confirm('هل أنت متأكد من حذف هذا السجل؟')) return;
    records = records.filter(r => r.id !== id);
    saveRecordsToLocal();
    renderTable();
    updateStats();
    showToast('تم حذف السجل', 'success');
    await syncToLinkedExcel();
}

async function clearAllRecords() {
    if (records.length === 0) return;
    if (!confirm('تحذير: سيتم مسح جميع السجلات من البرنامج. هل تريد المتابعة؟')) return;
    records = [];
    saveRecordsToLocal();
    renderTable();
    updateStats();
    showToast('تم مسح جميع السجلات', 'success');
    await syncToLinkedExcel();
}

function renderTable() {
    const tbody = document.getElementById('recordsTableBody');
    const emptyBox = document.getElementById('emptyStateBox');
    const searchVal = document.getElementById('searchInput').value.trim().toLowerCase();
    const typeFilter = document.getElementById('filterType').value;
    const dateFrom = document.getElementById('filterDateFrom').value;
    const dateTo = document.getElementById('filterDateTo').value;

    const filtered = records.filter(rec => {
        const matchSearch = !searchVal ||
            rec.name.toLowerCase().includes(searchVal) ||
            (rec.role && rec.role.toLowerCase().includes(searchVal)) ||
            (rec.notes && rec.notes.toLowerCase().includes(searchVal));
        const matchType = typeFilter === 'الكل' || rec.type === typeFilter;
        const matchFrom = !dateFrom || rec.gregDate >= dateFrom;
        const matchTo = !dateTo || rec.gregDate <= dateTo;
        return matchSearch && matchType && matchFrom && matchTo;
    });

    document.getElementById('visibleRowsCount').textContent = filtered.length;
    tbody.innerHTML = '';

    if (filtered.length === 0) {
        emptyBox.style.display = 'block';
        return;
    }
    emptyBox.style.display = 'none';

    filtered.forEach((rec, index) => {
        const tr = document.createElement('tr');
        tr.innerHTML = `
            <td>${index + 1}</td>
            <td style="font-weight:800; text-align:right;">${escapeHtml(rec.name)}</td>
            <td>${escapeHtml(rec.role)}</td>
            <td><span class="type-pill type-${rec.type}">${rec.type}</span></td>
            <td>${rec.hijriDate}</td>
            <td>${rec.gregDate}</td>
            <td>${escapeHtml(rec.actualTimeDisplay)}</td>
            <td><strong>${rec.hours}</strong></td>
            <td><strong>${rec.minutes}</strong></td>
            <td>${rec.totalMinutes} د</td>
            <td>${escapeHtml(rec.excuse)}</td>
            <td style="text-align:right;">${escapeHtml(rec.notes || '-')}</td>
            <td class="no-print">
                <div class="action-btns">
                    <button class="icon-btn edit" onclick="editRecord(${rec.id})" title="تعديل"><i class="fa-solid fa-pen"></i></button>
                    <button class="icon-btn delete" onclick="deleteRecord(${rec.id})" title="حذف"><i class="fa-solid fa-trash"></i></button>
                </div>
            </td>
        `;
        tbody.appendChild(tr);
    });
}

function clearFilters() {
    document.getElementById('searchInput').value = '';
    document.getElementById('filterType').value = 'الكل';
    document.getElementById('filterDateFrom').value = '';
    document.getElementById('filterDateTo').value = '';
    renderTable();
}

function updateStats() {
    document.getElementById('statTotalRecords').textContent = records.length;

    const delays = records.filter(r => r.type === 'تأخير');
    const totalDelayMins = delays.reduce((acc, r) => acc + (Number(r.totalMinutes) || 0), 0);
    document.getElementById('statDelayCount').textContent = delays.length;
    document.getElementById('statTotalDelayDuration').textContent =
        `${Math.floor(totalDelayMins / 60)} ساعة و ${totalDelayMins % 60} دقيقة`;

    const absences = records.filter(r => r.type === 'غياب');
    const withExcuse = absences.filter(r => r.excuse !== 'بدون عذر').length;
    const withoutExcuse = absences.filter(r => r.excuse === 'بدون عذر').length;
    document.getElementById('statAbsenceCount').textContent = absences.length;
    document.getElementById('statAbsenceSplit').textContent = `بعذر: ${withExcuse} | بدون عذر: ${withoutExcuse}`;

    const permissions = records.filter(r => r.type === 'استئذان');
    const totalPermMins = permissions.reduce((acc, r) => acc + (Number(r.totalMinutes) || 0), 0);
    document.getElementById('statPermissionCount').textContent = permissions.length;
    document.getElementById('statTotalPermissionDuration').textContent =
        `${Math.floor(totalPermMins / 60)} ساعة و ${totalPermMins % 60} دقيقة`;
}

function updateSavedNamesDatalist() {
    const datalist = document.getElementById('savedNamesList');
    const uniqueNames = [...new Set(records.map(r => r.name))];
    datalist.innerHTML = uniqueNames.map(n => `<option value="${escapeHtml(n)}">`).join('');
}

function buildExcelWorkbook() {
    const wb = XLSX.utils.book_new();
    wb.Workbook = { Views: [{ RTL: true }] };

    const detailHeaders = [
        'م', 'الاسم', 'الصفة / الصف', 'نوع الحركة',
        'التاريخ الهجري', 'التاريخ الميلادي', 'الوقت الفعلي',
        'الساعات', 'الدقائق', 'إجمالي الدقائق', 'حالة العذر', 'ملاحظات'
    ];

    const detailRows = records.map((r, idx) => [
        idx + 1,
        r.name,
        r.role,
        r.type,
        r.hijriDate,
        r.gregDate,
        r.actualTimeDisplay,
        Number(r.hours),
        Number(r.minutes),
        Number(r.totalMinutes),
        r.excuse,
        r.notes || ''
    ]);

    const wsDetails = XLSX.utils.aoa_to_sheet([detailHeaders, ...detailRows]);
    wsDetails['!cols'] = [
        { wch: 5 }, { wch: 28 }, { wch: 18 }, { wch: 12 },
        { wch: 16 }, { wch: 14 }, { wch: 26 },
        { wch: 10 }, { wch: 10 }, { wch: 14 }, { wch: 15 }, { wch: 30 }
    ];
    wsDetails['!views'] = [{ rightToLeft: true }];
    XLSX.utils.book_append_sheet(wb, wsDetails, 'السجل التفصيلي');

    const summaryMap = {};
    records.forEach(r => {
        if (!summaryMap[r.name]) {
            summaryMap[r.name] = {
                name: r.name,
                role: r.role,
                delayCount: 0,
                delayMins: 0,
                absenceCount: 0,
                absenceMins: 0,
                permCount: 0,
                permMins: 0
            };
        }
        const item = summaryMap[r.name];
        if (r.type === 'تأخير') {
            item.delayCount++;
            item.delayMins += Number(r.totalMinutes) || 0;
        } else if (r.type === 'غياب') {
            item.absenceCount++;
            item.absenceMins += Number(r.totalMinutes) || 0;
        } else if (r.type === 'استئذان') {
            item.permCount++;
            item.permMins += Number(r.totalMinutes) || 0;
        }
    });

    const summaryHeaders = [
        'الاسم', 'الصفة',
        'عدد مرات التأخير', 'ساعات التأخير', 'دقائق التأخير المتبقية',
        'أيام الغياب', 'إجمالي ساعات الغياب',
        'مرات الاستئذان', 'ساعات الاستئذان', 'دقائق الاستئذان المتبقية'
    ];

    const summaryRows = Object.values(summaryMap).map(s => [
        s.name,
        s.role,
        s.delayCount,
        Math.floor(s.delayMins / 60),
        s.delayMins % 60,
        s.absenceCount,
        Math.floor(s.absenceMins / 60),
        s.permCount,
        Math.floor(s.permMins / 60),
        s.permMins % 60
    ]);

    const wsSummary = XLSX.utils.aoa_to_sheet([summaryHeaders, ...summaryRows]);
    wsSummary['!cols'] = [
        { wch: 28 }, { wch: 18 }, { wch: 16 }, { wch: 14 }, { wch: 18 },
        { wch: 14 }, { wch: 18 }, { wch: 15 }, { wch: 15 }, { wch: 18 }
    ];
    wsSummary['!views'] = [{ rightToLeft: true }];
    XLSX.utils.book_append_sheet(wb, wsSummary, 'ملخص الموظفين');

    return wb;
}

async function linkNewOrExistingExcel() {
    if (!('showSaveFilePicker' in window)) {
        alert('متصفحك الحالي لا يدعم الكتابة المباشرة على الملفات المحلية. يرجى استخدام متصفح Chrome أو Edge على الكمبيوتر، أو استخدام زر "تصدير Excel مستقل".');
        exportToExcelStandalone();
        return;
    }

    try {
        const handle = await window.showSaveFilePicker({
            suggestedName: 'سجل_الغياب_والتأخير_المباشر.xlsx',
            types: [{
                description: 'ملف إكسل (Excel Workbook)',
                accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] }
            }]
        });

        linkedExcelFileHandle = handle;
        linkedExcelFileName = handle.name;
        await syncToLinkedExcel();
        updateExcelSyncUI(true);
        showToast(`تم الربط المباشر مع الملف: ${linkedExcelFileName}`, 'success');
    } catch (err) {
        if (err.name !== 'AbortError') {
            console.error(err);
            showToast('تعذر إتمام عملية ربط الملف', 'error');
        }
    }
}

async function syncToLinkedExcel() {
    if (!linkedExcelFileHandle) return;
    try {
        const wb = buildExcelWorkbook();
        const wbOut = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
        const writable = await linkedExcelFileHandle.createWritable();
        await writable.write(wbOut);
        await writable.close();
        const nowStr = new Date().toLocaleTimeString('ar-SA', { hour: '2-digit', minute: '2-digit', second: '2-digit' });
        document.getElementById('excelFileInfoText').textContent =
            `مرتبط حالياً بالملف (${linkedExcelFileName}) — آخر انعكاس تلقائي للبيانات: ${nowStr}`;
    } catch (err) {
        console.error('Excel sync error:', err);
        showToast('تنبيه: تعذر الكتابة في ملف Excel (تأكد أن الملف غير مفتوح في برنامج Excel حالياً)', 'error');
    }
}

function unlinkExcelFile() {
    linkedExcelFileHandle = null;
    linkedExcelFileName = '';
    updateExcelSyncUI(false);
    showToast('تم فك الارتباط بملف Excel بنجاح. بياناتك محفوظة داخل المتصفح.', 'success');
}

function updateExcelSyncUI(isConnected) {
    const badge = document.getElementById('excelSyncBadge');
    const statusText = document.getElementById('syncStatusText');
    const btnLink = document.getElementById('btnLinkExcel');
    const btnUnlink = document.getElementById('btnUnlinkExcel');
    const infoText = document.getElementById('excelFileInfoText');

    if (isConnected) {
        badge.className = 'sync-badge connected';
        statusText.textContent = `مرتبط: ${linkedExcelFileName}`;
        btnLink.innerHTML = '<i class="fa-solid fa-arrows-rotate"></i> تغيير ملف الربط';
        btnUnlink.style.display = 'inline-flex';
    } else {
        badge.className = 'sync-badge disconnected';
        statusText.textContent = 'غير مرتبط بملف Excel';
        btnLink.innerHTML = '<i class="fa-solid fa-link"></i> ربط ملف Excel جديد/موجود';
        btnUnlink.style.display = 'none';
        infoText.textContent = 'اربط ملف Excel من جهازك لينعكس أي تسجيل أو تعديل أو حذف مباشرة في الملف تلقائياً.';
    }
}

function exportToExcelStandalone() {
    const wb = buildExcelWorkbook();
    const dateTag = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, `سجل_الغياب_والتأخير_${dateTag}.xlsx`);
    showToast('تم تصدير ملف Excel بنجاح', 'success');
}

function restoreFromExcel(event) {
    const file = event.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = async (e) => {
        try {
            const data = new Uint8Array(e.target.result);
            const wb = XLSX.read(data, { type: 'array' });
            const firstSheetName = wb.SheetNames[0];
            const ws = wb.Sheets[firstSheetName];
            const rows = XLSX.utils.sheet_to_json(ws);

            if (!rows || rows.length === 0) {
                showToast('الملف المختار فارغ ولا يحتوي على سجلات', 'error');
                return;
            }

            const restored = rows.map((row, idx) => {
                const type = row['نوع الحركة'] || 'تأخير';
                const gregDate = row['التاريخ الميلادي'] || new Date().toISOString().slice(0, 10);
                const hours = Number(row['الساعات']) || 0;
                const minutes = Number(row['الدقائق']) || 0;
                const totalMinutes = Number(row['إجمالي الدقائق']) || (hours * 60 + minutes);
                const actualTimeDisplay = row['الوقت الفعلي'] || '-';

                let rawArrival = '';
                let rawPermOut = '';
                let rawPermReturn = '';

                if (type === 'تأخير' && actualTimeDisplay.includes('حضور:')) {
                    rawArrival = actualTimeDisplay.replace('حضور:', '').trim();
                } else if (type === 'استئذان' && actualTimeDisplay.includes('خروج:')) {
                    const parts = actualTimeDisplay.split('|');
                    rawPermOut = (parts[0] || '').replace('خروج:', '').trim();
                    rawPermReturn = (parts[1] || '').replace('عودة:', '').trim();
                }

                return {
                    id: Date.now() + idx,
                    name: String(row['الاسم'] || 'بدون اسم').trim(),
                    role: String(row['الصفة / الصف'] || '-').trim(),
                    type,
                    gregDate,
                    hijriDate: row['التاريخ الهجري'] || gregorianToHijriString(gregDate),
                    actualTimeDisplay,
                    rawArrival,
                    rawPermOut,
                    rawPermReturn,
                    hours,
                    minutes,
                    totalMinutes,
                    excuse: row['حالة العذر'] || 'بدون عذر',
                    notes: String(row['ملاحظات'] || '').trim()
                };
            });

            const modeMerge = confirm(
                `تم العثور على (${restored.length}) سجل في ملف Excel.
` +
                `• اضغط (موافق / OK) لاستبدال السجلات الحالية بالملف المستعاد.
` +
                `• اضغط (إلغاء / Cancel) لدمجها مع السجلات الحالية.`
            );

            if (modeMerge) {
                records = restored;
            } else {
                records = [...restored, ...records];
            }

            saveRecordsToLocal();
            renderTable();
            updateStats();
            updateSavedNamesDatalist();
            showToast(`تمت استعادة ${restored.length} سجل من Excel بنجاح`, 'success');
            await syncToLinkedExcel();
        } catch (err) {
            console.error(err);
            showToast('حدث خطأ أثناء قراءة ملف Excel. تأكد من سلامة التنسيق.', 'error');
        } finally {
            event.target.value = '';
        }
    };
    reader.readAsArrayBuffer(file);
}

function loadSettings() {
    const saved = localStorage.getItem(STORAGE_SETTINGS_KEY);
    if (saved) {
        try {
            settings = { ...settings, ...JSON.parse(saved) };
        } catch (e) {}
    }
}

function saveSettings() {
    settings.officialStart = document.getElementById('setOfficialStart').value || '07:00';
    settings.officialEnd = document.getElementById('setOfficialEnd').value || '13:30';
    settings.schoolName = document.getElementById('setSchoolName').value.trim();
    settings.eduDept = document.getElementById('setEduDept').value.trim() || 'الإدارة العامة للتعليم';
    settings.recorderName = document.getElementById('setRecorderName').value.trim();
    settings.principalName = document.getElementById('setPrincipalName').value.trim();

    localStorage.setItem(STORAGE_SETTINGS_KEY, JSON.stringify(settings));
    applySettingsToUI();
    calculateAutoDurations();
    closeSettingsModal();
    showToast('تم حفظ الإعدادات وتحديث أوقات الدوام', 'success');
}

function applySettingsToUI() {
    document.getElementById('formOfficialStartBadge').textContent = settings.officialStart;
    document.getElementById('formOfficialEndBadge').textContent = settings.officialEnd;
    document.querySelectorAll('.ref-start').forEach(el => el.textContent = settings.officialStart);
    document.querySelectorAll('.ref-end').forEach(el => el.textContent = settings.officialEnd);

    if (settings.schoolName) {
        document.getElementById('uiSchoolName').textContent = `نظام متابعة الغياب والتأخير — ${settings.schoolName}`;
        document.getElementById('printSchoolName').textContent = `المدرسة: ${settings.schoolName}`;
    } else {
        document.getElementById('uiSchoolName').textContent = 'نظام رصد الغياب والتأخير والاستئذان';
        document.getElementById('printSchoolName').textContent = 'المدرسة: ........................................';
    }

    document.getElementById('printEduDept').textContent = settings.eduDept || 'الإدارة العامة للتعليم';
    document.getElementById('printOfficialStart').textContent = settings.officialStart;
    document.getElementById('printOfficialEnd').textContent = settings.officialEnd;
    document.getElementById('printRecorderName').textContent = settings.recorderName || '....................................';
    document.getElementById('printPrincipalName').textContent = settings.principalName || '....................................';

    const printLogo = document.getElementById('printLogoImg');
    const printEmblem = document.getElementById('printDefaultEmblem');
    if (settings.logoDataUrl) {
        printLogo.src = settings.logoDataUrl;
        printLogo.style.display = 'block';
        printEmblem.style.display = 'none';
    } else {
        printLogo.style.display = 'none';
        printEmblem.style.display = 'block';
    }
}

function openSettingsModal() {
    document.getElementById('setOfficialStart').value = settings.officialStart;
    document.getElementById('setOfficialEnd').value = settings.officialEnd;
    document.getElementById('setSchoolName').value = settings.schoolName;
    document.getElementById('setEduDept').value = settings.eduDept;
    document.getElementById('setRecorderName').value = settings.recorderName;
    document.getElementById('setPrincipalName').value = settings.principalName;

    const previewContainer = document.getElementById('logoPreviewContainer');
    const previewImg = document.getElementById('settingsLogoPreview');
    if (settings.logoDataUrl) {
        previewImg.src = settings.logoDataUrl;
        previewContainer.style.display = 'block';
    } else {
        previewContainer.style.display = 'none';
    }

    document.getElementById('settingsModal').classList.add('show');
}

function closeSettingsModal() {
    document.getElementById('settingsModal').classList.remove('show');
}

function handleLogoUpload(event) {
    const file = event.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (e) => {
        settings.logoDataUrl = e.target.result;
        document.getElementById('settingsLogoPreview').src = settings.logoDataUrl;
        document.getElementById('logoPreviewContainer').style.display = 'block';
    };
    reader.readAsDataURL(file);
}

function removeLogo() {
    settings.logoDataUrl = '';
    document.getElementById('setLogoInput').value = '';
    document.getElementById('logoPreviewContainer').style.display = 'none';
}

function loadRecords() {
    const saved = localStorage.getItem(STORAGE_RECORDS_KEY);
    if (saved) {
        try {
            records = JSON.parse(saved);
        } catch (e) {
            records = [];
        }
    }
}

function saveRecordsToLocal() {
    localStorage.setItem(STORAGE_RECORDS_KEY, JSON.stringify(records));
}

function printReport() {
    const todayGreg = new Date().toISOString().slice(0, 10);
    document.getElementById('printDateStr').textContent = `${gregorianToHijriString(todayGreg)} (${todayGreg})`;

    const dateFrom = document.getElementById('filterDateFrom').value;
    const dateTo = document.getElementById('filterDateTo').value;
    if (dateFrom || dateTo) {
        document.getElementById('printReportPeriod').textContent =
            `الفترة: من ${dateFrom || 'البداية'} إلى ${dateTo || 'الآن'}`;
    } else {
        document.getElementById('printReportPeriod').textContent = 'الفترة: جميع السجلات المسجلة';
    }

    window.print();
}

function showToast(message, type = 'info') {
    const container = document.getElementById('toastContainer');
    const toast = document.createElement('div');
    toast.className = `toast ${type}`;
    toast.textContent = message;
    container.appendChild(toast);
    setTimeout(() => {
        toast.remove();
    }, 3500);
}

function escapeHtml(text) {
    if (text === null || text === undefined) return '';
    return String(text)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#039;');
}
