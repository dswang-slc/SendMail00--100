using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Data;
using System.Data.SqlClient;
using System.Collections;
namespace SendMail00
{
    class CData
    {
        private static string Connection_string = "Data Source=172.29.240.14;Database=slctrade;User id=sa;PWD=123qweASD$;Connect Timeout=2000";
        public static DataSet GetDataSet(string ProceName, Hashtable Para)
        {
            DataSet ds = new DataSet();//返回数据集
            SqlConnection con = new SqlConnection(Connection_string);//设定数据库连接
            try
            {
                con.Open();
                SqlCommand cmd = con.CreateCommand();
                cmd.CommandType = CommandType.StoredProcedure;
                cmd.CommandText = ProceName;//存储过程信息
                cmd.CommandTimeout = 2000;
                //遍历存储参数列表,添加参数信息               
                foreach (DictionaryEntry value in Para)
                {
                    SqlParameter sp = new SqlParameter(value.Key.ToString(), value.Value);
                    cmd.Parameters.Add(sp);
                }
                //执行存储过程,获取返回结果
                SqlDataAdapter adp = new SqlDataAdapter(cmd);
                adp.Fill(ds);
            }
            catch (Exception e)
            {
                //System.Windows.Forms.MessageBox.Show(e.Message);
            }
            finally
            {
                con.Close();
            }
            return ds;
        }
    }
}
