#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
旅行记账 - 邮件通知模块
支持：项目创建通知、日终记账汇总、结算通知
依赖：smtplib（Python内置，无需额外安装）
"""
import smtplib
import json
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.utils import formatdate, formataddr
from datetime import datetime


class MailNotifier:
    """邮件通知器"""

    def __init__(self, smtp_config=None):
        """
        初始化邮件通知器

        Args:
            smtp_config: SMTP配置字典，包含：
                - host: SMTP服务器地址 (如 smtp.qq.com)
                - port: SMTP端口 (如 465/587)
                - user: 发件邮箱地址
                - password: 授权码(非密码)
                - use_ssl: 是否使用SSL (默认True)
                - use_tls: 是否使用TLS (默认False)
                - from_name: 发件人显示名称
        """
        self.config = smtp_config or {}

    def _send(self, to_list, subject, html_body, text_body=None):
        """
        内部发送方法

        Args:
            to_list: 收件人邮箱地址列表
            subject: 邮件主题
            html_body: HTML格式正文
            text_body: 纯文本备选正文
        """
        if not to_list:
            return {"success": False, "error": "无收件人"}

        host = self.config.get("host")
        port = self.config.get("port", 465)
        user = self.config.get("user")
        password = self.config.get("password")
        from_name = self.config.get("from_name",
                                     f"{self.config.get('user', '记账助手')}")
        use_ssl = self.config.get("use_ssl", True)

        msg = MIMEMultipart("alternative")
        msg["Subject"] = subject
        msg["From"] = formataddr((from_name, user))
        msg["To"] = ", ".join(to_list)
        msg["Date"] = formatdate(localtime=True)

        if text_body:
            msg.attach(MIMEText(text_body, "plain", "utf-8"))
        msg.attach(MIMEText(html_body, "html", "utf-8"))

        try:
            if use_ssl:
                server = smtplib.SMTP_SSL(host, port)
            else:
                server = smtplib.SMTP(host, port)
                if self.config.get("use_tls"):
                    server.starttls()
            if user and password:
                server.login(user, password)
            server.sendmail(user, to_list, msg.as_string())
            server.quit()

            return {
                "success": True,
                "to_count": len(to_list),
                "subject": subject,
            }
        except Exception as e:
            return {"success": False, "error": str(e)}

    def notify_project_created(self, project_name, members,
                                storage_info="本地文件"):
        """
        项目创建通知

        Args:
            project_name: 项目名称
            members: 成员列表，每项含 name, nicknames, email
            storage_info: 存储位置描述
        """
        member_lines = ""
        for m in members:
            nicks_str = f"（昵称：{'、'.join(m.get('nicknames', []))}')" \
                       if m.get("nicknames") else ""
            member_lines += (
                f'      <tr><td>{m["name"]}</td>'
                f'<td>{nicks_str}</td>'
                f'<td>{m.get("email", "未提供")}</td></tr>\n'
            )

        html = f"""\
<html>
<head>
<style>
  body {{ font-family: 'Microsoft YaHei', sans-serif; padding: 20px; }}
  .card {{ max-width: 600px; margin: 0 auto; border-radius: 12px;
           box-shadow: 0 2px 12px rgba(0,0,0,0.1); overflow: hidden; }}
  .header {{ background: linear-gradient(135deg, #1F5C9E, #3B82F6);
             color: white; padding: 24px; text-align: center; }}
  .header h1 {{ margin: 0; font-size: 22px; }}
  .body {{ padding: 24px; color: #333; line-height: 1.6; }}
  table {{ width: 100%; border-collapse: collapse; margin: 16px 0; }}
  th, td {{ border: 1px solid #E5E7EB; padding: 10px; text-align: left; }}
  th {{ background: #F3F4F6; font-weight: bold; }}
  .footer {{ background: #F9FAFB; padding: 16px; text-align: center;
             font-size: 12px; color: #9CA3AF; }}
  .highlight {{ background: #FEF3C7; padding: 16px; border-radius: 8px;
               border-left: 4px solid #F59E0B; margin: 16px 0; }}
</style>
</head>
<body>
<div class="card">
<div class="header">
  <h1>✈️ 旅游记账项目已创建</h1>
</div>
<div class="body">
  <p>大家好！</p>
  <p>「<strong>{project_name}</strong>」旅游记账项目已经创建完成。</p>

  <div class="highlight">
    <strong>📌 重要提醒：</strong><br/>
    • 在项目周期内，每日日终将发送当日的记账记录汇总<br/>
    • 项目结束后，将自动计算各成员的付款与分摊金额并通知大家<br/>
    • 请各位核对账目，如有疑问及时联系项目负责人
  </div>

  <h3>📋 参与成员：</h3>
  <table>
    <tr><th>姓名</th><th>昵称</th><th>邮箱</th></tr>
{member_lines}
  </table>

  <p><strong>💾 账本存储位置：</strong>{storage_info}</p>
</div>
<div class="footer">
  此邮件由旅游记账助手自动发送 | {datetime.now().strftime('%Y-%m-%d %H:%M')}
</div>
</div>
</body>
</html>"""

        recipients = [m.get("email") for m in members if m.get("email")]
        if not recipients:
            return {"success": False, "error": "无有效收件人邮箱"}

        subject = f"【{project_name}】旅游记账项目已创建"
        return self._send(recipients, subject, html)

    def notify_daily_summary(self, project_name, date_str,
                              summary_data, members):
        """
        日终记账汇总通知

        Args:
            project_name: 项目名称
            date_str: 日期字符串 YYYY-MM-DD
            summary_data: daily_summary() 返回的 summary 字典
            members: 成员列表（用于获取邮箱）
        """
        records_html = ""
        count = summary_data.get("count", 0)
        total = summary_data.get("total_amount", 0.0)

        if count == 0:
            records_html = "<tr><td colspan='4'>今日无记账记录</td></tr>"
        else:
            for r in summary_data.get("records", []):
                sharers = []
                for m in [mm["name"] for mm in members]:
                    mk = f"分摊:{m}"
                    val = r.get(mk)
                    if val in ["是", "√"]:
                        sharers.append(m)
                amount = r.get("总金额", 0) or 0
                records_html += (
                    f"<tr>"
                    f"<td>{r.get('费项名称', '-')}</td>"
                    f"<td>{r.get('付款人', '-')}</td>"
                    f"<td>¥{float(amount):,.2f}</td>"
                    f"<td>{', '.join(sharers) or '-'}</td></tr>\n"
                )

        payer_html = ""
        for p, a in summary_data.get("by_payer", {}).items():
            payer_html += f"      <tr><td>{p}</td><td>¥{a:.2f}</td></tr>\n"

        type_html = ""
        for t, a in summary_data.get("by_type", {}).items():
            type_html += f"      <tr><td>{t}</td><td>¥{a:.2f}</td></tr>\n"

        html = f"""\
<html>
<head>
<style>
  body {{ font-family: 'Microsoft YaHei', sans-serif; padding: 20px; }}
  .card {{ max-width: 650px; margin: 0 auto; border-radius: 12px;
           box-shadow: 0 2px 12px rgba(0,0,0,0.1); overflow: hidden; }}
  .header {{ background: linear-gradient(135deg, #059669, #10B981);
             color: white; padding: 20px; text-align: center; }}
  .body {{ padding: 20px; color: #333; }}
  h3 {{ color: #374151; margin-top: 18px; }}
  table {{ width: 100%; border-collapse: collapse; margin: 10px 0; }}
  th, td {{ border: 1px solid #E5E7EB; padding: 8px; text-align: left; font-size:13px;}}
  th {{ background: #F3F4F6; }}
  .total-row {{ background: #ECFDF5; font-weight:bold; }}
  .footer {{ background: #F9FAFB; padding: 14px; text-align:center;
             font-size:11px; color:#9CA3AF; }}
</style>
</head>
<body>
<div class="card">
<div class="header">
  <h1>📊 【{project_name}】日终记账汇总 — {date_str}</h1>
</div>
<div class="body">

  <table>
    <tr class='total-row'>
      <td style='text-align:right'><strong>今日合计</strong></td>
      <td><strong>{count} 笔</strong></td>
      <td><strong>¥{total:,.2f}</strong></td>
      <td></td>
    </tr>
  </table>

  <h3>📝 今日明细：</h3>
  <table>
    <tr><th>费项</th><th>付款人</th><th>金额</th><th>分摊人</th></tr>
{records_html}
  </table>

  <h3>💰 按付款人统计：</h3>
  <table>
    <tr><th>成员</th><th>累计付款</th></tr>
{payer_html}
  </table>

  <h3>🏷️ 按费项类型统计：</h3>
  <table>
    <tr><th>类型</th><th>累计金额</th></tr>
{type_html}
  </table>
</div>
<div class="footer">
  此邮件由旅游记账助手自动发送 · 每日日终推送 | {datetime.now().strftime('%Y-%m-%d %H:%M')}
</div>
</div>
</body>
</html>"""

        recipients = [m.get("email") for m in members if m.get("email")]
        if not recipients:
            return {"success": False, "error": "无有效收件人邮箱"}

        subject = f"[日终] {project_name} 记账汇总 ({date_str})"
        return self._send(recipients, subject, html)

    def notify_settlement(self, project_name, settlement_result, members):
        """
        结算结果通知

        Args:
            project_name: 项目名称
            settlement_result: calculate_settlement() 返回的结果字典
            members: 成员列表
        """
        paid = settlement_result.get("paid", {})
        share = settlement_result.get("share", {})
        settle = settlement_result.get("settle", {})
        transfers = settlement_result.get("transfers", [])

        rows_html = ""
        for m in [mb["name"] for mb in members]:
            diff = settle.get(m, 0)
            status_color = "#10B981" if diff > 0.01 \
                           else ("#EF4444" if diff < -0.01 else "#6B7280")
            status_text = "应收 ✅" if diff > 0.01 \
                          else ("应付 ⚠️" if diff < -0.01 else "已平 ✔️")
            sign = "+" if diff >= 0 else ""
            rows_html += (
                f"<tr>"
                f"<td>{m}</td>"
                f"<td>¥{paid.get(m, 0):,.2f}</td>"
                f"<td>¥{share.get(m, 0):,.2f}</td>"
                f"<td style='color:{status_color};font-weight:bold'>"
                f"{sign}{diff:,.2f}</td>"
                f"<td>{status_text}</td></tr>\n"
            )

        transfer_html = ""
        if transfers:
            transfer_html = (
                "<h3 style='margin-top:16px;color:#D97706'>"
                "💱 建议转账方案：</h3>"
                "<table><tr><th>付款方</th><th>收款方</th>"
                "<th>金额</th></tr>\n"
            )
            for fr, to, amt in transfers:
                transfer_html += (
                    f"<tr><td>{fr}</td><td>{to}</td>"
                    f"<td>¥{amt:.2f}</td></tr>\n"
                )
            transfer_html += "</table>"
        else:
            transfer_html = (
                "<div style='background:#ECFDF5;padding:12px;"
                "border-radius:8px;text-align:center;margin-top:16px'>"
                "✅ 无需转账，账目已完全平账！</div>"
            )

        html = f"""\
<html>
<head>
<style>
  body {{ font-family:'Microsoft YaHei',sans-serif; padding:20px; }}
  .card {{ max-width:680px; margin:0 auto; border-radius:12px;
           box-shadow:0 2px 12px rgba(0,0,0,0.1); overflow:hidden; }}
  .header {{ background:linear-gradient(135deg,#7C3AED,#A78BFA);
             color:white; padding:24px; text-align:center; }}
  .body {{ padding:24px; color:#333; }}
  h3 {{ color:#374151; margin-top:18px; }}
  table {{ width:100%; border-collapse:collapse; margin:10px 0; }}
  th, td {{ border:1px solid #E5E7EB; padding:10px; text-align:left; }}
  th {{ background:#F3F4F6; font-weight:bold; }}
  .footer {{ background:#F9FAFB; padding:16px; text-align:center;
             font-size:12px; color:#9CA3AF; }}
</style>
</head>
<body>
<div class="card">
<div class="header">
  <h1>💰 【{project_name}】项目结算报告</h1>
</div>
<div class="body">
  <p>「<strong>{project_name}</strong>」项目已结束，以下是最终结算数据供各位核对。</p>

  <h3>📋 结算明细表：</h3>
  <table>
    <tr><th>成员</th><th>实付总额</th><th>应摊总额</th>
        <th>差额</th><th>状态</th></tr>
{rows_html}
  </table>
{transfer_html}
  <p style='font-size:12px;color:#9CA3AF;margin-top:16px'>
    注：正数=应收款（别人欠你），负数=应付款（你欠别人的）
  </p>
</div>
<div class="footer">
  此邮件由旅游记账助手自动发送 · 结算通知 | {datetime.now().strftime('%Y-%m-%d %H:%M')}
</div>
</div>
</body>
</html>"""

        recipients = [m.get("email") for m in members if m.get("email")]
        if not recipients:
            return {"success": False, "error": "无有效收件人邮箱"}

        subject = f"【结算】{project_name} 项目结算报告"
        return self._send(recipients, subject, html)


if __name__ == "__main__":
    print("MailNotifier 模块已就绪")
    print("用法:")
    print("  from scripts.mail_notifier import MailNotifier")
    print("  notifier = MailNotifier(smtp_config)")
