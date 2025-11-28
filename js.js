// מילוי שדה השולח אוטומטית מה-Outlook המקומי
window.addEventListener("DOMContentLoaded", async () => {
    try {
        const res = await fetch("http://localhost:4545/current-user");
        const data = await res.json();

        if (data.email) {
            document.getElementById("sender").value = data.email;
        }
    } catch (e) {
        console.warn("לא ניתן להביא את כתובת המשתמש מ-Outlook");
    }
});

// Regex לבדיקת כתובת מייל תקינה
function validateEmail(email) {
    const regex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
    return regex.test(email);
}

document.getElementById("mailForm").addEventListener("submit", async (e) => {
    e.preventDefault();

    const status = document.getElementById("statusMsg");
    status.textContent = "פותח טיוטות...";

    const sender = document.getElementById("sender").value;
    const subject = document.getElementById("subject").value;
    const recipientsStr = document.getElementById("recipients").value;
    const body = document.getElementById("body").value;
    const attachment = document.getElementById("attachment").files[0];

    // ✨ ולידציה למייל השולח
    if (!validateEmail(sender)) {
        status.textContent = "❌ כתובת השולח אינה תקינה.";
        return;
    }

    // ✨ ולידציה לכל הנמענים
    const recipients = recipientsStr.split(",").map(x => x.trim());
    for (const r of recipients) {
        if (!validateEmail(r)) {
            status.textContent = `❌ כתובת נמען לא תקינה: ${r}`;
            return;
        }
    }

    if (!attachment) {
        status.textContent = "יש לבחור קובץ.";
        return;
    }

    const base64 = await fileToBase64(attachment);

    const payload = {
        sender,
        subject,
        body,
        recipients,
        attachmentFileName: attachment.name,
        attachmentBase64: base64
    };

    try {
        const res = await fetch("http://localhost:4545/open-drafts", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify(payload)
        });

        if (!res.ok) {
            status.textContent = "❌ לא ניתן להתחבר לרכיב המקומי.";
            return;
        }

        status.textContent = "✔️ טיוטות נפתחו בהצלחה ב־Outlook";
    } catch (err) {
        status.textContent = "❌ שגיאה בתקשורת";
    }
});

function fileToBase64(file) {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(reader.result.split(",")[1]);
        reader.onerror = reject;
        reader.readAsDataURL(file);
    });
}
