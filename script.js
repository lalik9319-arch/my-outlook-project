(function () {
    const form = document.getElementById('draftForm');
    const recipientsInput = document.getElementById('recipients');
    const subjectInput = document.getElementById('subject');
    const bodyInput = document.getElementById('body');
    const recipientsError = document.getElementById('recipientsError');
    const statusEl = document.getElementById('status');
    const sendBtn = document.getElementById('sendBtn');

    const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

    function parseAndValidateRecipients(str) {
        if (!str) return { ok: false, msg: 'הכנס/י לפחות כתובת אחת' };
        const parts = str.split(',').map(p => p.trim()).filter(p => p.length > 0);
        if (parts.length === 0) return { ok: false, msg: 'הכנס/י לפחות כתובת אחת' };
        const invalid = parts.filter(p => !emailRegex.test(p));
        if (invalid.length > 0) {
            return { ok: false, msg: `כתובות לא תקינות: ${invalid.join(', ')}` };
        }
        return { ok: true, parts };
    }

    function validateForm() {
        const subject = subjectInput.value.trim();
        const body = bodyInput.value.trim();
        const recipientsResult = parseAndValidateRecipients(recipientsInput.value);

        // בדיקה אם הכל תקין
        if (subject && body && recipientsResult.ok) {
            sendBtn.disabled = false;
        } else {
            sendBtn.disabled = true;
        }
    }

    // מאזינים על כל שדה לבדיקת תקינות בזמן אמת
    [subjectInput, bodyInput, recipientsInput].forEach(input => {
        input.addEventListener('input', () => {
            const recipientsResult = parseAndValidateRecipients(recipientsInput.value);
            recipientsError.textContent = recipientsResult.ok ? '' : recipientsResult.msg;
            validateForm();
        });
    });

    // כפתור מושבת כברירת מחדל
    sendBtn.disabled = true;

    form.addEventListener('submit', async (e) => {
        e.preventDefault();
        statusEl.textContent = '';
        sendBtn.disabled = true;
        sendBtn.textContent = 'מעבד...';

        const subject = subjectInput.value.trim();
        const body = bodyInput.value.trim();
        const recipientsResult = parseAndValidateRecipients(recipientsInput.value);
        const attachment = document.getElementById('attachment').files[0];

        const fd = new FormData();
        fd.append('subject', subject);
        fd.append('recipients', recipientsResult.parts.join(','));
        fd.append('body', body);
        if (attachment) fd.append('attachment', attachment);

        try {
            const resp = await fetch('http://localhost:5000/create-draft', {
                method: 'POST',
                body: fd
            });

            if (resp.ok) {
                statusEl.style.color = '#166534';
                statusEl.textContent = '🎉 טיוטות נפתחו בהצלחה ב-Outlook.';
                form.reset();
                sendBtn.disabled = true; // שוב מושבת אחרי איפוס
            } else {
                const text = await resp.text().catch(() => '');
                statusEl.style.color = '#b32a2a';
                statusEl.textContent = `שגיאה ביצירת טיוטה: ${resp.status} ${text}`;
            }
        } catch (err) {
            statusEl.style.color = '#b32a2a';
            statusEl.textContent = 'השרת המקומי לא זמין.';
        } finally {
            sendBtn.textContent = 'פתח טיוטה';
        }
    });
})();
