using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Net;
using System.Net.Mail;
namespace SendMail00
{
    class Cmail
    {
        /// 邮件发送
        #region
        /// <summary>
        /// 用户默认临时文件路径
        /// </summary>
        public string folderPath = System.Windows.Forms.Application.StartupPath  + "\\back";
        //System.Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData).ToString();
        /// <summary>
        /// 邮件服务器
        /// </summary>
        string _mailCliend = "smtp.office365.com";
        string _mail_from = "SLC_Notice2@lygshimano.com";
        string _mail_from_word = "1111111";
        /// <summary>
        /// 邮件服务器
        /// </summary>
        public string mailCliend
        {
            get
            {
                return _mailCliend;
            }
            set
            {
                _mailCliend = value;
            }

        }
        /// <summary>
        /// 服务器端口号
        /// </summary>
        int _mailPort = 587;
        /// <summary>
        /// 服务器端口号
        /// </summary>
        public int mailPort
        {
            get
            {
                return _mailPort;
            }
            set
            {
                _mailPort = value;
            }
        }


        /// <summary>
        /// 收件人邮箱地址
        /// </summary>        
        string[] _mailTo = {
                          "dswang@lygshimano.com",  
                          "test@lygshimano.com"                       
                          };
        /// <summary>
        /// 收件人邮箱地址
        /// </summary>
        public string[] mailTo
        {
            get
            {
                return _mailTo;
            }
            set
            {
                _mailTo = value;
            }
        }
        /// <summary>
        /// 收件人邮箱地址
        /// </summary>        
        string[] _mailCc;
        /// <summary>
        /// 收件人邮箱地址
        /// </summary>
        public string[] mailCc
        {
            get
            {
                return _mailCc;
            }
            set
            {
                _mailCc = value;
            }
        }

        /// <summary>
        /// 收件人邮箱地址
        /// </summary>        
        string[] _mailBcc;
        /// <summary>
        /// 收件人邮箱地址
        /// </summary>
        public string[] mailBcc
        {
            get
            {
                return _mailBcc;
            }
            set
            {
                _mailBcc = value;
            }
        }
        /// <summary>
        /// 附件地址
        /// </summary>
        private string[] _filePath;
        /// <summary>
        /// 附件地址
        /// </summary>
        public string[] filePath
        {
            get
            {
                return _filePath;
            }
            set
            {
                _filePath = value;
            }
        }
        /// <summary>
        /// 错误信息
        /// </summary>
        string _mailError = "";
        /// <summary>
        /// 错误信息
        /// </summary>
        public string mailError
        {
            get
            {
                return _mailError;
            }
            set
            {
                _mailError = value;
            }
        }
        /// <summary>
        /// 邮件主题
        /// </summary>
        string _mailSubject = "系统提示邮件";
        /// <summary>
        /// 邮件主题
        /// </summary>
        public string mailSubJect
        {
            get
            {
                return _mailSubject;
            }
            set
            {
                _mailSubject = value;
            }
        }
        /// <summary>
        /// 邮件正文
        /// </summary>
        string _mailBody = "请参考";
        /// <summary>
        /// 邮件正文
        /// </summary>
        public string mailBody
        {
            get
            {
                return _mailBody;
            }
            set
            {
                _mailBody = value;
            }
        }
        /// <summary>
        /// NetMail方式测试通过
        /// </summary>
        public void mailSend()
        {
            System.Net.Mail.MailMessage mailMessge = new System.Net.Mail.MailMessage();

            //// 无收件人地址，则默认退出
            if (mailTo.Length == 0)
                return;
            //收件人地址
            for (int i = 0; i < mailTo.Length; i++)
            {
                if (mailTo[i].Contains("@"))
                {
                    mailMessge.To.Add(new System.Net.Mail.MailAddress(mailTo[i], mailTo[i].Substring(0, mailTo[i].IndexOf("@"))));
                }
            }
            if (mailTo.Length == 0)
            {
                for (int i = 0; i < mailCc.Length; i++)
                {
                    if (mailCc[i].Contains("@"))
                    {
                        mailMessge.CC.Add(new System.Net.Mail.MailAddress(mailCc[i], mailCc[i].Substring(0, mailCc[i].IndexOf("@"))));
                    }
                }
            }
            if (mailTo.Length == 0)
            {
                for (int i = 0; i < mailBcc.Length; i++)
                {
                    if (mailBcc[i].Contains("@"))
                    {
                        mailMessge.Bcc.Add(new System.Net.Mail.MailAddress(mailBcc[i], mailBcc[i].Substring(0, mailBcc[i].IndexOf("@"))));
                    }
                }
            }

            //发件人地址--- 默认发件人信息             
            mailMessge.From = new System.Net.Mail.MailAddress(_mail_from, "系统提示邮件");
            /// 判断是否存在附件信息
            /// 
            if (_filePath != null)
            {
                if (_filePath.Length > 0)
                {
                    ///附件添加
                    for (int i = 0; i < _filePath.Length; i++)
                    {
                        //判断附件是否存在，存在则添加附件
                        if (System.IO.File.Exists(_filePath[i]))
                        {
                            mailMessge.Attachments.Add(new Attachment(_filePath[i]));
                        }
                    }
                }
            }
            /// 邮件主题正文
            mailMessge.Subject = _mailSubject;
            mailMessge.Body = _mailBody;
            mailMessge.IsBodyHtml = true;
            mailMessge.Priority = System.Net.Mail.MailPriority.High; // 设置发送邮件的优先级
            System.Net.Mail.SmtpClient smtCliend = new System.Net.Mail.SmtpClient();
            //指定邮件服务器
            smtCliend.Host = _mailCliend;
            //smtp邮件服务器的端口号  
            smtCliend.Port = _mailPort;
            //如果服务器支持安全连接，则将安全连接设为true
            smtCliend.EnableSsl = true;
            //指定邮件的发送方式
            smtCliend.DeliveryMethod = System.Net.Mail.SmtpDeliveryMethod.Network;
            
            try
            {
                //是否使用默认凭据，若为false，则使用自定义的证书，就是下面的networkCredential实例对象
                smtCliend.UseDefaultCredentials = false;

                //指定邮箱账号和密码,需要注意的是，这个密码是你在QQ邮箱设置里开启服务的时候给你的那个授权码
                NetworkCredential networkCredential = new NetworkCredential(_mail_from, _mail_from_word);
                smtCliend.Credentials = networkCredential;
                // 邮件发送
                smtCliend.Send(mailMessge);
            }
            catch (System.Net.Mail.SmtpException ex)
            {
                _mailError = ex.Message.ToString();
            }
            catch (Exception ex)
            {
                _mailError = ex.Message.ToString(); ;
            }
        }
        #endregion



    }
}
