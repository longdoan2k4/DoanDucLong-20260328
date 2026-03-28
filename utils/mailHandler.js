const nodemailer = require("nodemailer");


const transporter = nodemailer.createTransport({
    host: process.env.MAIL_HOST || "sandbox.smtp.mailtrap.io",
    port: Number.parseInt(process.env.MAIL_PORT || "25"),
    secure: false, // Use true for port 465, false for port 587
    auth: {
        user: process.env.MAIL_USER || "",
        pass: process.env.MAIL_PASS || "",
    },
});

module.exports = {
    sendMail: async (to,url) => {
        const info = await transporter.sendMail({
            from: process.env.MAIL_FROM || 'admin@haha.com',
            to: to,
            subject: "RESET PASSWORD REQUEST",
            text: "lick vo day de doi pass", // Plain-text version of the message
            html: "lick vo <a href="+url+">day</a> de doi pass", // HTML version of the message
        });

        console.log("Message sent:", info.messageId);
    },
    sendUserPasswordMail: async (to, username, password) => {
        const info = await transporter.sendMail({
            from: process.env.MAIL_FROM || 'admin@haha.com',
            to: to,
            subject: "NEW ACCOUNT PASSWORD",
            text: `Your account has been created.\nUsername: ${username}\nTemporary password: ${password}\nPlease change your password after first login.`,
            html: `<p>Your account has been created.</p><p><strong>Username:</strong> ${username}</p><p><strong>Temporary password:</strong> ${password}</p><p>Please change your password after first login.</p>`,
        });
        console.log("Message sent:", info.messageId);
    }
}
