using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Data;
using System.Collections;
using OfficeOpenXml;
using System.IO;
namespace SendMail00
{
    class Program
    {
        static void Main(string[] args)
        {
            Hashtable Para = new Hashtable();

            
            string path = System.Windows.Forms.Application.StartupPath; 
            string file_path =path +  @"\01_参数明细.txt";

            Console.WriteLine("程序启动运行.... " + path );
            if (System.IO.File.Exists(file_path))
            {
                System.IO.StreamReader sr = new StreamReader(file_path);
                string line = "";
                for (int inx = 0; inx <= 8; inx++)
                {
                    line = sr.ReadLine();
                    if (line != null)
                    {
                        Para.Add("@cur" + inx.ToString(), line);
                    }
                    else
                    {
                        Para.Add("@cur" + inx.ToString(), "");
                    }
                }

                if (Para["@cur0"].ToString() == "")
                {
                    Console.WriteLine("未读取到系统参数....");
                }
                else
                {

                    Console.WriteLine("程序参数传递....");
                    sendMail(Para);
                    Console.WriteLine("邮件发送结束.");

                    Console.WriteLine("点击任意键关闭.");
                }
            }
            //Console.ReadKey();
        }
        
        /// <summary>
        /// 邮件发送
        /// </summary>
        private static void sendMail(Hashtable Para)
        {
            string mail_paths = "" ;
            //Microsoft.Office.Interop.Excel.Application xlApp = null;
            try
            {// 判断文件夹是否存在，否则创建对应文件夹

                // 数据存储过程 数据读取
                #region
                string proc = "m_system_mail_info_send"; // "k_kf_wk_time_sel_check_salary_mail";



                

                DataSet ts = CData.GetDataSet(proc, Para);
                DataSet ds = new DataSet();
                
                ds.Tables.Add(ts.Tables[ts.Tables.Count - 1].Copy());


               

                for (int inx = 0; inx < ts.Tables.Count -1; inx ++ )
                {
                    ds.Tables.Add(ts.Tables[inx ].Copy());
                }


                if (ds.Tables[0].Rows.Count == 0)
                {
                    return;
                }

                #endregion

                string mail_tos = ds.Tables[0].Rows[0]["mail_tos"].ToString();
                string mail_copys = ds.Tables[0].Rows[0]["mail_copys"].ToString();
                string mail_subject = ds.Tables[0].Rows[0]["mail_subject"].ToString();
                string mail_body = ds.Tables[0].Rows[0]["mail_body"].ToString();
                mail_paths = ds.Tables[0].Rows[0]["mail_paths"].ToString();
                string mail_ccs = ds.Tables[0].Rows[0]["mail_ccs"].ToString();
                string mail_bccs = ds.Tables[0].Rows[0]["mail_bccs"].ToString();

                string mail_file_flag = ds.Tables[0].Rows[0]["mail_file_flag"].ToString();
                string mail_file_bolder = ds.Tables[0].Rows[0]["mail_file_bolder"].ToString();
                string mail_file_path = ds.Tables[0].Rows[0]["mail_file_path"].ToString();
                string mail_file_name = ds.Tables[0].Rows[0]["mail_file_name"].ToString();
                string mail_file_sheet = ds.Tables[0].Rows[0]["mail_file_sheet"].ToString();
                string mail_file_pos = ds.Tables[0].Rows[0]["mai_file_position"].ToString();
                int pos_row = 1, pos_col = 1;


                string mail_file00  = ds.Tables[0].Rows[0]["mail_file00"].ToString();

                string file_spec = mail_file00.Substring(mail_file00.LastIndexOf("."));



                if (mail_paths == "")
                { 
                    try
                    {
                        if (ds.Tables[1].Rows.Count == 0)
                        {
                            Console.WriteLine("无相关明细数据,无需发送邮件");
                            return;
                        }
                        Console.WriteLine("邮件内容读取结束,附件生成中....");

                        if (!System.IO.Directory.Exists(mail_file_path + @"\" + mail_file_bolder))
                        {
                            System.IO.Directory.CreateDirectory(mail_file_path + @"\" + mail_file_bolder);//不存在就创建目录 
                        }

                        string filename = mail_file_path + @"\" + mail_file_bolder + @"\" + (mail_file00 ==""? (mail_file_name + file_spec) : mail_file00);
                         
                        // 文件夹创建

                        FileInfo file = new FileInfo(filename);
                        using (ExcelPackage ep = new ExcelPackage(file))
                        {

                            for (int inx = 1; inx < ds.Tables.Count; inx++)
                            {
                                DataTable dt = ds.Tables[inx];
                                string sheet_name = mail_file_sheet == "" ? dt.TableName : mail_file_sheet.Split(';')[inx - 1];

                                if (ds.Tables[0].Columns.Contains("mai_file_position") && mail_file_sheet != "")
                                {
                                    string pos = mail_file_pos.Split(';')[inx - 1];
                                    pos_row = int.Parse(pos.Split('-')[0].ToString());
                                    pos_col = int.Parse(pos.Split('-')[1].ToString());
                                }

                           

                                 

                                if (mail_file00 == ""   )
                                {
                                    ExcelWorksheet ws   = ep.Workbook.Worksheets.Add(sheet_name);
                                    
                                    ws.Cells[pos_row, pos_col].LoadFromDataTable(dt, true);
                                    for (int col = 0; col < dt.Columns.Count; col++)
                                    {
                                        switch (dt.Columns[col].DataType.Name.ToLower())
                                        {
                                            //case "string":
                                            //    ws.Column(col + 1).Style.Numberformat.Format = "@";
                                            //break;
                                            case "datetime":
                                                ws.Column(col + pos_col).Style.Numberformat.Format = "yyyy-mm-dd hh:mm;@";
                                                break;
                                            case "char":
                                                ws.Column(col + pos_col).Style.Numberformat.Format = "@";
                                                break;
                                            case "guid":
                                                ws.Column(col + pos_col).Style.Numberformat.Format = "@";
                                                break;
                                            default:
                                                //_range.NumberFormatLocal = "@";
                                                break;
                                        }
                                        //ws.Column(col + pos_col).AutoFit();
                                    }
                                    ws.DefaultRowHeight = 23;
                                    
                                     

                                    ws.Cells[pos_row, pos_col, pos_row + dt.Rows.Count, pos_col + dt.Columns.Count].Style.Font.Size = 12;
                                    ws.Cells[pos_row, pos_col, pos_row + dt.Rows.Count, pos_col + dt.Columns.Count].Style.Font.Name = "微软雅黑";

                                   
                                    ws.Cells[pos_row, pos_col, pos_row + dt.Rows.Count, pos_col + dt.Columns.Count-1].Style.Border.Bottom.Style
                                                        = OfficeOpenXml.Style.ExcelBorderStyle.Thin;
                                    ws.Cells[pos_row, pos_col, pos_row + dt.Rows.Count, pos_col + dt.Columns.Count-1].Style.Border.Bottom.Color.SetColor(System.Drawing.Color.Black);


                                    ws.Cells[pos_row, pos_col, pos_row + dt.Rows.Count, pos_col + dt.Columns.Count - 1].Style.Border.Right.Style
                                                       = OfficeOpenXml.Style.ExcelBorderStyle.Thin;
                                    ws.Cells[pos_row, pos_col, pos_row + dt.Rows.Count, pos_col + dt.Columns.Count-1].Style.Border.Right.Color.SetColor( System.Drawing.Color.Black);

                                    ws.Cells[pos_row, pos_col, pos_row + dt.Rows.Count, pos_col + dt.Columns.Count-1].Style.VerticalAlignment = 
                                                    OfficeOpenXml.Style.ExcelVerticalAlignment.Center;
                                  
                                }



                                else
                                {
                                    ExcelWorksheet ws    = ep.Workbook.Worksheets[sheet_name];

                                    ws.DefaultRowHeight = 23; 
                                    ws.Cells[pos_row, pos_col].LoadFromDataTable(dt, true);
                                    for (int col = 0; col < dt.Columns.Count; col++)
                                    {
                                        switch (dt.Columns[col].DataType.Name.ToLower())
                                        {
                                            //case "string":
                                            //    ws.Column(col + 1).Style.Numberformat.Format = "@";
                                            //break;
                                            case "datetime":
                                                ws.Column(col + pos_col).Style.Numberformat.Format = "yyyy-mm-dd hh:mm;@";
                                                break;
                                            case "char":
                                                ws.Column(col + pos_col).Style.Numberformat.Format = "@";
                                                break;
                                            case "guid":
                                                ws.Column(col + pos_col).Style.Numberformat.Format = "@";
                                                break;
                                            default:
                                                //_range.NumberFormatLocal = "@";
                                                break;
                                        }
                                        //ws.Column(col + pos_col).AutoFit();
                                    }
                                    ws.Cells[pos_row, pos_col, pos_row + dt.Rows.Count, pos_col + dt.Columns.Count - 1].Style.Border.Bottom.Style
                                                        = OfficeOpenXml.Style.ExcelBorderStyle.Thin;
                                    ws.Cells[pos_row, pos_col, pos_row + dt.Rows.Count, pos_col + dt.Columns.Count - 1].Style.Border.Bottom.Color.SetColor(System.Drawing.Color.Black);


                                    ws.Cells[pos_row, pos_col, pos_row + dt.Rows.Count, pos_col + dt.Columns.Count - 1].Style.Border.Right.Style
                                                       = OfficeOpenXml.Style.ExcelBorderStyle.Thin;
                                    ws.Cells[pos_row, pos_col, pos_row + dt.Rows.Count, pos_col + dt.Columns.Count - 1].Style.Border.Right.Color.SetColor(System.Drawing.Color.Black);

                                    ws.Cells[pos_row, pos_col, pos_row + dt.Rows.Count, pos_col + dt.Columns.Count - 1].Style.VerticalAlignment =
                                                    OfficeOpenXml.Style.ExcelVerticalAlignment.Center; 
                                }

                              

                            }
                            
                            if (mail_file00 != "")
                            {
                                mail_paths = mail_file_path + @"\" + mail_file_bolder + @"\" + mail_file_name + file_spec;
                                ep.SaveAs(new FileInfo(mail_file_path + @"\" + mail_file_bolder + @"\" + mail_file_name + file_spec));
                            }
                            else
                            {
                                ep.Save();
                                mail_paths = filename;
                            }
                            

                            Console.WriteLine("附件生成结束....");
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine(ex.Message);
                    }
                     
                }

                 
                Para.Clear();

                Para.Add("@to", mail_tos);
                //Para.Add("@body", "test");
                //Para.Add("@to", mail_tos);
                //Para.Add("@copy", mail_copys);
                Para.Add("@subject", mail_subject);
                Para.Add("@body", mail_body);
                ////Para.Add("@body", mail_body);
                Para.Add("@paths", mail_paths);
                Para.Add("@ccs", mail_ccs);
                //Para.Add("@bccs", mail_bccs);
                CData.GetDataSet("m_system_mail_send", Para);
                if (mail_paths != ""  )
                {
                    //System.IO.File.Delete(mail_paths);
                }
            }
            catch (Exception ex)
            { 
                Console.WriteLine(ex.Message);
            }
            finally
            {
                
            }

        }
    }
}
