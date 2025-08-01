import smtplib 
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email.mime.image import MIMEImage
from email import encoders
from datetime import datetime
import logging


def send_mail(screenshot_path, smtp_server, smtp_port, smtp_user, to_emails, body_html, filter_string,subject):
    # Tạo email
    msg = MIMEMultipart("related")
    msg["From"] = smtp_user
    msg["To"] = ", ".join(to_emails)
    msg["Subject"] = f"{subject} NGÀY - {datetime.now().strftime('%Y-%m-%d')}"

    if not filter_string or not isinstance(filter_string, str):
        logging.info("Empty or invalid filter string in body mail")
    else:
        body_html = body_html + "\n Điều kiện lọc sử dụng cho báo cáo là: " + filter_string

    # Nội dung HTML
    html = f"""
    <html>
    <body>
        <p>{body_html}</p>
        <img src="cid:powerbi_image">
        <hr>
        <p><strong>Trân trọng!</strong></p>
        <p style="color: #a52a2a; font-weight: bold;">PHÒNG DỮ LIỆU VÀ PHÂN TÍCH</p>
        <p>
            <strong>T:</strong> 024 62 668 668 (ext: 63931) |
            <strong>E:</strong> <a href="mailto:p.dlpt@lpbank.com.vn">p.dlpt@lpbank.com.vn</a><br>
            <strong>W:</strong> <a href="https://www.lpbank.com.vn" target="_blank">www.lpbank.com.vn</a> |
            <strong>A:</strong> LPB Tower, 210 Trần Quang Khải, Hoàn Kiếm, Hà Nội
        </p>
        <p>
            <img src="cid:lpb_image" alt="LPB Signature Image" style="max-width:600px;">
        </p>
    </body>
    </html>
    """
    # print(html)
    # Gắn HTML vào email
    msg_alternative = MIMEMultipart("alternative")
    msg.attach(msg_alternative)
    msg_alternative.attach(MIMEText(html, "html"))

    # Nhúng ảnh vào email
    with open(screenshot_path, "rb") as img_file:
        img = MIMEImage(img_file.read())
        img.add_header("Content-ID", "<powerbi_image>")
        img.add_header("Content-Disposition", "inline", filename="powerbi_screenshot.png")
        msg.attach(img)
    with open("LP_IMG.jpg", "rb") as img_file:
        img = MIMEImage(img_file.read())
        img.add_header("Content-ID", "<lpb_image>")
        msg.attach(img)


    # Gửi emailS
    try:
        with smtplib.SMTP(smtp_server, smtp_port) as server:
            server.sendmail(smtp_user, to_emails, msg.as_string())
        logging.info(f">>> Đã gửi email báo cáo thành công tới: {', '.join(to_emails)}")
    except Exception as e:
        logging.error(f"!!! Error when sending email: {e}")  