const nodemailer = require('nodemailer');

function envTrim(value) {
    if (value == null || value === '') return '';
    let s = String(value).replace(/^\uFEFF/, '').trim();
    if (
        (s.startsWith('"') && s.endsWith('"')) ||
        (s.startsWith("'") && s.endsWith("'"))
    ) {
        s = s.slice(1, -1);
    }
    return s;
}

const SMTP_HOST = envTrim(process.env.SMTP_HOST) || 'smtp.office365.com';
const SMTP_PORT = Number(process.env.SMTP_PORT) || 587;
const SMTP_USER = envTrim(process.env.SMTP_USER || process.env.EMAIL_USER);
const SMTP_PASS = envTrim(process.env.SMTP_PASS || process.env.EMAIL_PASS);
// Microsoft 365: "From" should match the mailbox you authenticate as, or sending can fail later.
const MAIL_FROM = envTrim(process.env.MAIL_FROM) || SMTP_USER || 'VeRP@vitsllc.com';

function createSmtpTransporter() {
    const useTls = SMTP_PORT === 587;
    return nodemailer.createTransport({
        host: SMTP_HOST,
        port: SMTP_PORT,
        secure: SMTP_PORT === 465,
        requireTLS: useTls,
        auth: {
            user: SMTP_USER,
            pass: SMTP_PASS
        },
        tls: {
            minVersion: 'TLSv1.2'
        }
    });
}

function maskEmailForLog(email) {
    const e = String(email || '');
    if (!e.includes('@')) return e ? '(invalid)' : '(not set)';
    const [local, domain] = e.split('@');
    if (!local.length) return `(***@${domain})`;
    const masked =
        local.length <= 2 ? '**' : `${local[0]}***${local[local.length - 1]}`;
    return `${masked}@${domain}`;
}

if (SMTP_USER) {
    console.log(
        `[mail] SMTP ${SMTP_HOST}:${SMTP_PORT} login as ${maskEmailForLog(SMTP_USER)}; password ${SMTP_PASS ? 'loaded' : 'MISSING'}; MAIL_FROM=${maskEmailForLog(MAIL_FROM)}`
    );
} else {
    console.warn('[mail] SMTP_USER / EMAIL_USER not set — forms cannot send email.');
}

const RECIPIENTS = {
    contact: 'hello@vegadigital.ae',
    support: 'support@vegadigital.ae',
    enquiry: 'sales@vegadigital.ae',
    callback: 'sales@vegadigital.ae'
};

function normalizeInquiryType(rawType) {
    const value = String(rawType || '').trim().toLowerCase();
    if (value === 'support') return 'support';
    if (value === 'contact') return 'contact';
    if (value === 'callback') return 'callback';
    return 'enquiry';
}

function getTemplateByType(type) {
    if (type === 'support') {
        return {
            title: 'Support Request',
            subjectPrefix: 'Support Request'
        };
    }
    if (type === 'contact') {
        return {
            title: 'Contact Us Message',
            subjectPrefix: 'Contact Us'
        };
    }
    if (type === 'callback') {
        return {
            title: 'Request a callback',
            subjectPrefix: 'Request a callback'
        };
    }
    return {
        title: 'New Business Enquiry',
        subjectPrefix: 'New Enquiry'
    };
}

function escapeHtml(value) {
    return String(value ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

function buildCallbackTemplates(fields) {
    const {
        submittedAt,
        sourceContext,
        name,
        email,
        phone,
        company,
        designation,
        message
    } = fields;

    const text = `
VEGA DIGITAL — REQUEST A CALLBACK
================================
Submitted at   : ${submittedAt}
Source / page  : ${sourceContext}
--------------------------------
Name           : ${name}
Email          : ${email}
Phone          : ${phone}
Company        : ${company}
Designation    : ${designation}
--------------------------------
Message:
${message}
================================
`.trim();

    const h = escapeHtml;
    const html = `
<!DOCTYPE html>
<html>
<head><meta charset="utf-8"></head>
<body style="font-family:Segoe UI,Roboto,Arial,sans-serif;line-height:1.5;color:#111;background:#f6f6f6;padding:24px;">
  <table width="100%" cellpadding="0" cellspacing="0" style="max-width:560px;margin:0 auto;background:#fff;border-radius:8px;overflow:hidden;box-shadow:0 2px 8px rgba(0,0,0,.08);">
    <tr>
      <td style="background:#0b3fa4;color:#fff;padding:20px 24px;">
        <h1 style="margin:0;font-size:18px;font-weight:600;">Request a callback</h1>
        <p style="margin:8px 0 0;font-size:13px;opacity:.9;">Vega Digital website</p>
      </td>
    </tr>
    <tr>
      <td style="padding:24px;">
        <p style="margin:0 0 16px;font-size:14px;color:#444;"><strong>Source / page:</strong> ${h(sourceContext)}</p>
        <p style="margin:0 0 8px;font-size:13px;color:#666;">Submitted: ${h(submittedAt)}</p>
        <table cellpadding="0" cellspacing="0" style="width:100%;font-size:14px;margin-top:16px;">
          <tr><td style="padding:6px 0;border-bottom:1px solid #eee;color:#666;width:120px;">Name</td><td style="padding:6px 0;border-bottom:1px solid #eee;">${h(name)}</td></tr>
          <tr><td style="padding:6px 0;border-bottom:1px solid #eee;color:#666;">Email</td><td style="padding:6px 0;border-bottom:1px solid #eee;"><a href="mailto:${h(email)}">${h(email)}</a></td></tr>
          <tr><td style="padding:6px 0;border-bottom:1px solid #eee;color:#666;">Phone</td><td style="padding:6px 0;border-bottom:1px solid #eee;">${h(phone)}</td></tr>
          <tr><td style="padding:6px 0;border-bottom:1px solid #eee;color:#666;">Company</td><td style="padding:6px 0;border-bottom:1px solid #eee;">${h(company)}</td></tr>
          <tr><td style="padding:6px 0;color:#666;">Designation</td><td style="padding:6px 0;">${h(designation)}</td></tr>
        </table>
        <div style="margin-top:20px;padding:16px;background:#f9f9f9;border-radius:6px;font-size:14px;">
          <strong style="display:block;margin-bottom:8px;color:#333;">Message</strong>
          <p style="margin:0;white-space:pre-wrap;color:#444;">${h(message)}</p>
        </div>
      </td>
    </tr>
  </table>
</body>
</html>`.trim();

    return { text, html };
}

function isValidEmail(value) {
    return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(value);
}

function isValidPhone(value) {
    return /^[\d+\-\s()]{7,20}$/.test(value);
}

function smtpFailureHint(detail) {
    const d = String(detail || '');
    if (/535|5\.7\.3|Authentication unsuccessful|Invalid login/i.test(d)) {
        return ' For Microsoft 365 / Outlook: put the full mailbox email in SMTP_USER; use an App Password if the account has MFA; in Exchange admin, ensure Authenticated SMTP is enabled for that mailbox.';
    }
    return '';
}

/** Dev only: accept forms without sending mail (NODE_ENV must not be production). */
function isContactDryRun() {
    if (process.env.NODE_ENV === 'production') {
        return false;
    }
    const v = process.env.CONTACT_DRY_RUN;
    return v === '1' || v === 'true';
}

exports.sendInquiry = async (req, res) => {
    const {
        name,
        email,
        phone,
        company,
        designation,
        subject,
        message,
        inquiryType,
        sourceContext
    } = req.body || {};

    const normalizedType = normalizeInquiryType(inquiryType);
    const safeSourceContext = String(sourceContext || '').trim().slice(0, 240) || 'Website';

    if (!name || !email || !phone) {
        return res.status(400).json({
            success: false,
            message: 'Name, email, and phone are required.'
        });
    }

    if (!isValidEmail(String(email).trim())) {
        return res.status(400).json({
            success: false,
            message: 'Please provide a valid email address.'
        });
    }

    if (!isValidPhone(String(phone).trim())) {
        return res.status(400).json({
            success: false,
            message: 'Please provide a valid phone number.'
        });
    }

    if (normalizedType === 'callback') {
        if (!company || !designation) {
            return res.status(400).json({
                success: false,
                message: 'Company and designation are required.'
            });
        }

        const msgTrim = String(message || '').trim();
        if (msgTrim.length > 4000) {
            return res.status(400).json({
                success: false,
                message: 'Message must be at most 4000 characters.'
            });
        }
        if (msgTrim.length > 0 && msgTrim.length < 10) {
            return res.status(400).json({
                success: false,
                message: 'Message must be at least 10 characters, or leave it empty.'
            });
        }

        const finalMessage =
            msgTrim.length >= 10
                ? msgTrim
                : 'Request a callback — no additional message provided.';

        if (!isContactDryRun() && (!SMTP_USER || !SMTP_PASS)) {
            return res.status(500).json({
                success: false,
                message:
                    'Missing SMTP credentials. Set SMTP_USER/SMTP_PASS (or EMAIL_USER/EMAIL_PASS) in backend/.env'
            });
        }

        const to = RECIPIENTS.callback;
        const template = getTemplateByType('callback');
        const submittedAt = new Date().toISOString();
        const safeName = String(name).trim();
        const safeEmail = String(email).trim();
        const safePhone = String(phone).trim();
        const safeCompany = String(company).trim();
        const safeDesignation = String(designation).trim();

        const { text, html } = buildCallbackTemplates({
            submittedAt,
            sourceContext: safeSourceContext,
            name: safeName,
            email: safeEmail,
            phone: safePhone,
            company: safeCompany,
            designation: safeDesignation,
            message: finalMessage
        });

        const mailOptions = {
            from: `"Vega Digital Website" <${MAIL_FROM}>`,
            to,
            replyTo: safeEmail,
            subject: `${template.subjectPrefix} | ${safeSourceContext} | ${safeName}`,
            text,
            html
        };

        try {
            if (isContactDryRun()) {
                console.log('[CONTACT_DRY_RUN] callback', { to, subject: mailOptions.subject });
                return res.status(200).json({
                    success: true,
                    message:
                        'Callback accepted (dry run — no email). Set CONTACT_DRY_RUN=0 and fix SMTP for real delivery.',
                    routedTo: to,
                    dryRun: true
                });
            }

            const transporter = createSmtpTransporter();

            await transporter.sendMail(mailOptions);
            return res.status(200).json({
                success: true,
                message: 'Callback request sent successfully',
                routedTo: to
            });
        } catch (error) {
            console.error('Callback sendMail error:', error);
            const detail = String(error?.message || error || '').slice(0, 280);
            const hint = smtpFailureHint(detail);
            return res.status(500).json({
                success: false,
                message: detail
                    ? `Email could not be sent: ${detail}. Check SMTP_USER/SMTP_PASS in backend/.env and that MAIL_FROM matches the sending mailbox.${hint}`
                    : `Email could not be sent. Check SMTP_USER/SMTP_PASS in backend/.env (use an app password if the account has MFA).${hint}`
            });
        }
    }

    if (!message) {
        return res.status(400).json({
            success: false,
            message: 'Message is required.'
        });
    }

    if (String(message).trim().length < 10 || String(message).trim().length > 4000) {
        return res.status(400).json({
            success: false,
            message: 'Message must be between 10 and 4000 characters.'
        });
    }

    if (normalizedType === 'contact' && (!company || !designation)) {
        return res.status(400).json({
            success: false,
            message: 'Company and designation are required for Contact Us.'
        });
    }

    if (normalizedType !== 'contact' && !subject) {
        return res.status(400).json({
            success: false,
            message: 'Subject is required for Support and New Enquiry.'
        });
    }

    if (!isContactDryRun() && (!SMTP_USER || !SMTP_PASS)) {
        return res.status(500).json({
            success: false,
            message:
                'Missing SMTP credentials. Set SMTP_USER/SMTP_PASS (or EMAIL_USER/EMAIL_PASS) in backend/.env'
        });
    }

    const to = RECIPIENTS[normalizedType];
    const template = getTemplateByType(normalizedType);
    const submittedAt = new Date().toISOString();
    const safeName = name || 'N/A';
    const safeEmail = email || 'N/A';
    const safePhone = phone || 'N/A';
    const safeCompany = company || 'N/A';
    const safeDesignation = designation || 'N/A';
    const safeSubject = subject || 'N/A';
    const safeMessage = message || 'N/A';

    const mailOptions = {
        from: `"VITS Website" <${MAIL_FROM}>`,
        to,
        replyTo: email,
        subject: `${template.subjectPrefix} | ${safeCompany} | ${safeName}`,
        text: `
VITS WEBSITE - ${template.title.toUpperCase()}
--------------------------------------------------
Submitted At : ${submittedAt}
Inquiry Type : ${normalizedType}
Name         : ${safeName}
Email        : ${safeEmail}
Phone        : ${safePhone}
Company      : ${safeCompany}
Designation  : ${safeDesignation}
Subject      : ${safeSubject}
--------------------------------------------------
Message:
${safeMessage}
--------------------------------------------------
        `
    };

    try {
        if (isContactDryRun()) {
            console.log('[CONTACT_DRY_RUN]', {
                type: normalizedType,
                to,
                subject: mailOptions.subject
            });
            return res.status(200).json({
                success: true,
                message: `${template.title} accepted (dry run — no email). Set CONTACT_DRY_RUN=0 and fix SMTP for real delivery.`,
                routedTo: to,
                dryRun: true
            });
        }

        const transporter = createSmtpTransporter();

        await transporter.sendMail(mailOptions);
        res.status(200).json({
            success: true,
            message: `${template.title} sent successfully`,
            routedTo: to
        });
    } catch (error) {
        console.error('sendMail error:', error);
        const detail = String(error?.message || error || '').slice(0, 280);
        const hint = smtpFailureHint(detail);
        res.status(500).json({
            success: false,
            message: detail
                ? `Email could not be sent: ${detail}. Check SMTP settings in backend/.env.${hint}`
                : `Email could not be sent. Check SMTP_USER/SMTP_PASS in backend/.env (use an app password if the account has MFA).${hint}`
        });
    }
};
