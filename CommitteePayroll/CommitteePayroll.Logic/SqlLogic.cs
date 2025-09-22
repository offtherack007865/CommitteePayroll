using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Web;
using System.Data.SqlClient;
using CommitteePayroll.Models;
using System.Security.Cryptography;
using System.Runtime.Remoting;
using Spire.Xls;
using Spire.Xls.Core;
using iText.StyledXmlParser.Jsoup.Select;
using System.Threading;
using static iText.StyledXmlParser.Jsoup.Select.Evaluator;
using System.Windows.Forms;
using static iText.Layout.Element.Table;


namespace CommitteePayroll.Logic
{
    public class SqlLogic
    {
       public List<Committee> GetCommittees(string connection)
        {
            Committee committee = new Committee();
            List<Committee> committees = new List<Committee>();

            string select = $"SELECT Committee FROM Committees ORDER BY Committee";

            SqlCommand cmd = new SqlCommand();
            SqlConnection con = new SqlConnection(connection);
            cmd = new SqlCommand(select, con);
            int i = 0;
            cmd.CommandTimeout = 1000;

            con.Open();
            int l = cmd.ExecuteNonQuery();
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    committees.Add(new Committee()
                    {
                        Name = reader["Committee"].ToString(),
                    });
                }

            }

            con.Close();
            return committees;
        }
        public List<Provider> GetProviders(string connection)
        {
            List<Provider> providers = new List<Provider>();

            string select = $"SELECT ProviderName FROM ProviderEmailList WHERE TermDate is null ORDER BY ProviderName";

            SqlCommand cmd = new SqlCommand();
            SqlConnection con = new SqlConnection(connection);
            cmd = new SqlCommand(select, con);
            int i = 0;
            cmd.CommandTimeout = 1000;

            con.Open();
            int l = cmd.ExecuteNonQuery();
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    providers.Add(new Provider()
                    {
                        ProviderName = reader["ProviderName"].ToString(),

                    });
                    
                    
                }

            }

            con.Close();
            return providers;
        }

        public void insertNewCommittee(Committee committee, string connection)
        {

            string insert = $@"INSERT INTO Committees (Committee,DateCreated) VALUES ('{committee.Name}','{DateTime.Now}')";

            SqlCommand cmd = new SqlCommand();
            SqlConnection con = new SqlConnection(connection);
            cmd = new SqlCommand(insert, con);
            int i = 0;

            con.Open();
            i = cmd.ExecuteNonQuery();
            con.Close();
        }

        public void insertProvider(Provider provider, string connection)
        {

            string insert = $@"INSERT INTO ProviderEmailList (SMG_HR_ID,ProviderName,Position,Status,EmailAddress) VALUES ('{provider.SMG_HR_ID}','{provider.ProviderName}','{provider.Position}','Active','{provider.EmailAddress}')";

            SqlCommand cmd = new SqlCommand();
            SqlConnection con = new SqlConnection(connection);
            cmd = new SqlCommand(insert, con);
            int i = 0;

            con.Open();
            i = cmd.ExecuteNonQuery();
            con.Close();
        }

        public void insertData(TimeEntry time, string connection)
        {

            time.TotalTime = getTimeInMinutes(time, connection);
            time.TimeInHours = getTimeInHours(time, connection);

            if (time.Status.ToString() == "C")
            {
                time.Rate = 200;
            }
            else
            {
                time.Rate = 175;
            }


            string insert = $@"INSERT INTO TimeInputs ([Provider],[Committee],[Status],[Provider/Employee],[SMG_HR_ID],[TimeIn],[TimeOut],[AdditionalPay],
                    [TypeOfAdditionalPay],[Rate],[TotalTime],[DateAdded],[Quarter])"
               + $@"VALUES ('{time.Provider}','{time.Committee}','{time.Status}','{time.provider_Employee}','{time.SMG_HR_ID}','{time.TimeIn}','{time.TimeOut}',
                    '{time.AdditionPay}','{ time.TypeOfPay}','{time.Rate}','{time.TotalTime}','{time.DateAdded}','{time.Quarter}')";
            SqlCommand cmd = new SqlCommand();
            SqlConnection con = new SqlConnection(connection);
            cmd = new SqlCommand(insert, con);
            int i = 0;

            con.Open();
            i = cmd.ExecuteNonQuery();
            con.Close();
        }

        public string selectSMGID(TimeEntry time,string connection)
        {
            string select = $"SELECT SMG_HR_ID FROM ProviderEmailList WHERE ProviderName = '{time.Provider}'";

            SqlCommand cmd = new SqlCommand();
            SqlConnection con = new SqlConnection(connection);
            cmd = new SqlCommand(select, con);
            int i = 0;

            con.Open();
            int l = cmd.ExecuteNonQuery();
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    time.SMG_HR_ID = reader["SMG_HR_ID"].ToString();


                }

            }
            con.Close();

            return time.SMG_HR_ID;
        }

        public List<TimeEntry> getAllEntries(string connection)
        {
            List<TimeEntry> timeEntries = new List<TimeEntry>();
            DateTime date = DateTime.Now;
            int yearInt = 0;
            yearInt = date.Year;
            if (date.Month == 1)
            {
                yearInt = yearInt - 1;
            }

            string year = yearInt.ToString();
            string temp2;
            string select = $"SELECT * FROM TimeInputs WHERE DateAdded > '{year}'";

            SqlCommand cmd = new SqlCommand();
            SqlConnection con = new SqlConnection(connection);
            cmd = new SqlCommand(select, con);
            int i = 0;

            cmd.CommandTimeout = 1000;

            con.Open();
            int l = cmd.ExecuteNonQuery();
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    TimeEntry timeEntry = new TimeEntry();
                    timeEntry.Provider = reader["Provider"].ToString();
                    timeEntry.SMG_HR_ID = reader["SMG_HR_ID"].ToString();
                    timeEntry.Committee = reader["Committee"].ToString();
                    timeEntry.TimeIn = reader["TimeIN"].ToString();
                    timeEntry.TimeOut = reader["TimeOut"].ToString();
                    timeEntry.AdditionPay = reader["AdditionalPay"].ToString();
                    timeEntry.Quarter = reader["Quarter"].ToString();
                    timeEntry.Id = Convert.ToInt32(reader["Id"]);
                    temp2 = reader["DateAdded"].ToString();
                    DateTime dateTime = Convert.ToDateTime(temp2);
                    timeEntry.DateAdded = dateTime.Date;

                    timeEntry.TypeOfPay = (type)Enum.Parse(typeof(type), reader["TypeOfAdditionalPay"].ToString());

                    timeEntries.Add(timeEntry);


                }

            }
            con.Close();

            return timeEntries;
        }

        public bool getActiveQuarter(string qrt,string connection)
        {
            bool there = false;

            string select = $"SELECT * FROM Quarters WHERE Quarter = '{qrt}'";

            string quarter = "";
            string DateAdded = "";

            SqlCommand cmd = new SqlCommand();
            SqlConnection con = new SqlConnection(connection);
            cmd = new SqlCommand(select, con);
            int i = 0;
            cmd.CommandTimeout = 1000;

            con.Open();
            int l = cmd.ExecuteNonQuery();
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    quarter = reader["Quarter"].ToString();
                    DateAdded = reader["DateAdded"].ToString();

                }

            }

            if(quarter != "")
            {
                there = true;
            }

            con.Close();
            return there;
        }


        public spQuarterlyTotalsReportOutput executeSpQuarterlyTotsReport(string inputQuarter, decimal inputChairmanPayRate, decimal inputMemberPayRate, string inputConnectionString)
        {
            spQuarterlyTotalsReportOutput returnOutput = new spQuarterlyTotalsReportOutput();
            try
            {
                //Create the SqlConnection object
                using (SqlConnection connection = new SqlConnection(inputConnectionString))
                {
                    //Create the SqlCommand object
                    SqlCommand cmd = new SqlCommand()
                    {
                        CommandText = "spQuarterlyTotalsReport", //Specify the Stored procedure name
                        Connection = connection, //Specify the connection object where the stored procedure is going to execute
                        CommandType = CommandType.StoredProcedure //Specify the command type as Stored Procedure
                    };


                    //@inputQuarter [nvarchar] (20)
                    SqlParameter param1 = new SqlParameter
                    {
                        ParameterName = "@inputQuarter", //Parameter name defined in stored procedure
                        SqlDbType = SqlDbType.NVarChar, //Data Type of Parameter
                        Size = 20, //Data Type of Parameter
                        Value = inputQuarter, //Value passes to the paramtere
                        Direction = ParameterDirection.Input //Specify the parameter as input
                    };
                    //Add the parameter to the Parameters property of SqlCommand object
                    cmd.Parameters.Add(param1);

                    //@inputChairmanPayRate [decimal] (10, 2)
                    param1 = new SqlParameter
                    {
                        ParameterName = "@inputChairmanPayRate", //Parameter name defined in stored procedure
                        SqlDbType = SqlDbType.Decimal, //Data Type of Parameter
                        SqlValue = inputChairmanPayRate, //Value passes to the paramtere
                        Direction = ParameterDirection.Input //Specify the parameter as input
                    };
                    //Add the parameter to the Parameters property of SqlCommand object
                    cmd.Parameters.Add(param1);

                    //@inputMemberPayRate [decimal] (10, 2)
                    param1 = new SqlParameter
                    {
                        ParameterName = "@inputMemberPayRate", //Parameter name defined in stored procedure
                        SqlDbType = SqlDbType.Decimal, //Data Type of Parameter
                        SqlValue = inputMemberPayRate, //Value passes to the paramtere
                        Direction = ParameterDirection.Input //Specify the parameter as input
                    };
                    //Add the parameter to the Parameters property of SqlCommand object
                    cmd.Parameters.Add(param1);



                    //Open the Connection
                    connection.Open();

                    //Execute the command i.e. Executing the Stored Procedure using ExecuteReader method
                    //SqlDataReader requires an active and open connection
                    SqlDataReader sdr = cmd.ExecuteReader();


                    //Initialize output list.
                    returnOutput.spQuarterlyTotalsReportOutputColumnsList =
                        new List<spQuarterlyTotalsReportOutputColumns>();

                    //Read the data from the SqlDataReader 
                    //Read() method will returns true as long as data is there in the SqlDataReader
                    while (sdr.Read())
                    {
                        spQuarterlyTotalsReportOutputColumns
                            loopSpQuarterlyTotalsReportOutputColumns =
                               new spQuarterlyTotalsReportOutputColumns
                               {
                                   ProviderName = sdr["ProviderName"].ToString(),
                                   Quarter = sdr["Quarter"].ToString(),
                                   ComplianceCommitteeTotalHours = sdr["ComplianceCommitteeTotalHours"].ToString(),
                                   ComplianceCommitteeReimbursement = sdr["ComplianceCommitteeReimbursement"].ToString(),
                                   ComplianceCommitteeTotalChairmanHours = sdr["ComplianceCommitteeTotalChairmanHours"].ToString(),
                                   ComplianceCommitteeTotalMemberHours = sdr["ComplianceCommitteeTotalMemberHours"].ToString(),

                                   SMGFinanceCommitteeTotalHours = sdr["SMGFinanceCommitteeTotalHours"].ToString(),
                                   SMGFinanceCommitteeReimbursement = sdr["SMGFinanceCommitteeReimbursement"].ToString(),
                                   SMGFinanceCommitteeTotalChairmanHours = sdr["SMGFinanceCommitteeTotalChairmanHours"].ToString(),
                                   SMGFinanceCommitteeTotalMemberHours = sdr["SMGFinanceCommitteeTotalMemberHours"].ToString(),

                                   SMGQualityCommitteeTotalHours = sdr["SMGQualityCommitteeTotalHours"].ToString(),
                                   SMGQualityCommitteeReimbursement = sdr["SMGQualityCommitteeReimbursement"].ToString(),
                                   SMGQualityCommitteeTotalChairmanHours = sdr["SMGQualityCommitteeTotalChairmanHours"].ToString(),
                                   SMGQualityCommitteeTotalMemberHours = sdr["SMGQualityCommitteeTotalMemberHours"].ToString(),

                                   ManagedCareAndContractingCommitteeTotalHours = sdr["ManagedCareAndContractingCommitteeTotalHours"].ToString(),
                                   ManagedCareAndContractingCommitteeReimbursement = sdr["ManagedCareAndContractingCommitteeReimbursement"].ToString(),
                                   ManagedCareAndContractingCommitteeTotalChairmanHours = sdr["ManagedCareAndContractingCommitteeTotalChairmanHours"].ToString(),
                                   ManagedCareAndContractingCommitteeTotalMemberHours = sdr["ManagedCareAndContractingCommitteeTotalMemberHours"].ToString(),

                                   PediatricCommitteeTotalHours = sdr["PediatricCommitteeTotalHours"].ToString(),
                                   PediatricCommitteeReimbursement = sdr["PediatricCommitteeReimbursement"].ToString(),
                                   PediatricCommitteeTotalChairmanHours = sdr["PediatricCommitteeTotalChairmanHours"].ToString(),
                                   PediatricCommitteeTotalMemberHours = sdr["PediatricCommitteeTotalMemberHours"].ToString(),

                                   TotalHours = sdr["TotalHours"].ToString(),
                                   TotalReimbursement = sdr["TotalReimbursement"].ToString(),
                                   TotalChairmanHours = sdr["TotalChairmanHours"].ToString(),
                                   TotalMemberHours = sdr["TotalMemberHours"].ToString(),

                                   GrandTotalHours = sdr["GrandTotalHours"].ToString(),
                                   GrandTotalReimbursement = sdr["GrandTotalReimbursement"].ToString(),
                                   GrandTotalChairmanHours = sdr["GrandTotalChairmanHours"].ToString(),
                                   GrandTotalMemberHours = sdr["GrandTotalMemberHours"].ToString(),

                                   ChairmanPayRate = sdr["ChairmanPayRate"].ToString(),
                                   MemberPayRate = sdr["MemberPayRate"].ToString(),

                                   GrandTotalChairmanReimbursement = sdr["GrandTotalChairmanReimbursement"].ToString(),
                                   GrandTotalMemberReimbursement = sdr["GrandTotalMemberReimbursement"].ToString(),
                                   GrandTotalCommitteePayment = sdr["GrandTotalCommitteePayment"].ToString()
                               };
                        returnOutput.spQuarterlyTotalsReportOutputColumnsList.Add(loopSpQuarterlyTotalsReportOutputColumns);
                    }
                }
            }
            catch (Exception ex)
            {
                string myErrorMessage = ex.Message;
                if (ex.InnerException != null)
                {
                    myErrorMessage = $"{myErrorMessage}\n\n{ex.InnerException.Message}";
                }
                returnOutput.ErrorMessage = myErrorMessage;
                returnOutput.IsOk = false;
                return returnOutput;
            }
            return returnOutput;
        }


        public void insertQuarter(string qrt,string connection)
        {
            string insert = $"INSERT INTO Quarters (Quarter,DateAdded,Active) VALUES " +
                $"('{qrt}','{DateTime.Now}','1')";
            SqlCommand cmd = new SqlCommand();
            SqlConnection con = new SqlConnection(connection);
            cmd = new SqlCommand(insert, con);
            int i = 0;

            con.Open();
            i = cmd.ExecuteNonQuery();
            con.Close();
        }

        public void closeQuarter(string qrt,string connection)
        {
            string update = $"UPDATE Quarters SET Active = '0' WHERE Quarter = '{qrt}'";
            SqlCommand cmd = new SqlCommand();
            SqlConnection con = new SqlConnection(connection);
            cmd = new SqlCommand(update, con);
            int i = 0;

            con.Open();
            i = cmd.ExecuteNonQuery();
            con.Close();
        }

        public Quarter getQuarter(string connection)
        {
           

            string select = $"SELECT * FROM Quarters WHERE Active = '1'";

            Quarter quart = new Quarter();

            SqlCommand cmd = new SqlCommand();
            SqlConnection con = new SqlConnection(connection);
            cmd = new SqlCommand(select, con);
            int i = 0;
            cmd.CommandTimeout = 1000;


            con.Open();
            int l = cmd.ExecuteNonQuery();
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    quart.QRT = reader["Quarter"].ToString();
                    quart.dateAdded = reader["DateAdded"].ToString();
                    

                }

            }

            con.Close();


            return quart;
        }


        public List<TimeEntry> getQuarterEntries(CommitteePayrollVM cm, string connection)
        {
            List<TimeEntry> timeEntries = new List<TimeEntry>();

            string select = $"SELECT * FROM TimeInputs WHERE Quarter = '{cm.Qrt.QRT}'";

            SqlCommand cmd = new SqlCommand();
            SqlConnection con = new SqlConnection(connection);
            cmd = new SqlCommand(select, con);
            int i = 0;
            cmd.CommandTimeout = 1000;


            con.Open();
            int l = cmd.ExecuteNonQuery();
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    TimeEntry timeEntry = new TimeEntry();
                    timeEntry.Provider = reader["Provider"].ToString();
                    timeEntry.Committee = reader["Committee"].ToString();
                    timeEntry.Status = (stat)Enum.Parse(typeof(stat), reader["Status"].ToString());
                    timeEntry.provider_Employee = (pe)Enum.Parse(typeof(pe), reader["Provider/Employee"].ToString());
                    timeEntry.SMG_HR_ID = reader["SMG_HR_ID"].ToString();
                    timeEntry.TimeIn = reader["TimeIN"].ToString();
                    timeEntry.TimeOut = reader["TimeOut"].ToString();
                    timeEntry.AdditionPay = reader["AdditionalPay"].ToString();
                    timeEntry.TypeOfPay = (type)Enum.Parse(typeof(type),reader["TypeOfAdditionalPay"].ToString());
                    timeEntry.Rate = Convert.ToDouble(reader["Rate"]);
                    timeEntry.TotalTime = reader["TotalTime"].ToString();
                    timeEntry.DateAdded = Convert.ToDateTime(reader["DateAdded"].ToString());
                    timeEntry.Quarter = reader["Quarter"].ToString();
                    timeEntry.Id = Convert.ToInt32(reader["Id"]);

                    timeEntries.Add(timeEntry);
                }

            }
            con.Close();

            return timeEntries;
        }

        public TimeEntry getTotalMinutes(CommitteePayrollVM cm, TimeEntry Te, string connection)
        {
            string SELECT = $"SELECT DATEDIFF(MINUTE, '{Te.TimeIn}' , '{Te.TimeOut}') AS MinuteDiff";


            SqlCommand cmd = new SqlCommand();
            SqlConnection con = new SqlConnection(connection);
            cmd = new SqlCommand(SELECT, con);
            int i = 0;
            cmd.CommandTimeout = 1000;

            string temp;

            con.Open();
            int l = cmd.ExecuteNonQuery();
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    Te.TotalTime = reader["MinuteDiff"].ToString();
                }

            }
            con.Close();


            return Te;
        }

        public List<TimeEntry> CallProvTotalHours(CommitteePayrollVM cm, string connection)
        {
            List<TimeEntry> Te = new List<TimeEntry>();
           TimeEntry te = new TimeEntry();
#if DEBUG
            string select = $"SELECT  [Provider],[Committee],[Status],[Provider/Employee],[SMG_HR_ID],[Quarter]," +
                $"[DateAdded],[TimeIN],[TimeOut],[AdditionalPay],[TypeOfAdditionalPay]," +
                $"[Rate],[Id]FROM[TimeInputs] WHERE [Quarter] = '{cm.Qrt.QRT}' ";
#else
            string select = $"SELECT  [Provider],[Committee],[Status],[Provider/Employee],[SMG_HR_ID],[Quarter]," +
                $"[DateAdded],[TimeIN],[TimeOut],[AdditionalPay],[TypeOfAdditionalPay]," +
                $"[Rate],[Id]FROM[TimeInputs] WHERE [Quarter] = '{cm.Qrt.QRT}' ";
#endif





            SqlCommand cmd = new SqlCommand();
            SqlConnection con = new SqlConnection(connection);
            cmd = new SqlCommand(select, con);
            int i = 0;


            string temp;

            con.Open();
            int l = cmd.ExecuteNonQuery();
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    TimeEntry e = new TimeEntry();

                    e.Provider = reader["Provider"].ToString();
                    e.Committee = reader["Committee"].ToString();
                    e.Status = (stat)Enum.Parse(typeof(stat), reader["Status"].ToString());
                    e.provider_Employee = (pe)Enum.Parse(typeof(pe), reader["Provider/Employee"].ToString());
                    e.SMG_HR_ID = reader["SMG_HR_ID"].ToString();
                    e.Quarter = reader["Quarter"].ToString();
                    DateTime dateTime = Convert.ToDateTime(reader["DateAdded"].ToString()); 
                    e.DateAdded = dateTime.Date;
                    e.Id = Convert.ToInt32(reader["Id"]);

                    if (DateTime.Parse(reader["TimeIN"].ToString()) > DateTime.Parse("12:00:00 AM") && DateTime.Parse(reader["TimeIN"].ToString()) < DateTime.Parse("11:59:59 AM"))
                    {
                        e.TimeIn = Convert.ToDateTime(reader["TimeIN"].ToString()).ToString("hh:mm") + " " + "AM";
                        e.TimeOut = Convert.ToDateTime(reader["TimeOut"].ToString()).ToString("hh:mm") + " " + "AM";
                    }
                    else
                    {
                        e.TimeIn = Convert.ToDateTime(reader["TimeIN"].ToString()).ToString("hh:mm") + " " + "PM";
                        e.TimeOut = Convert.ToDateTime(reader["TimeOut"].ToString()).ToString("hh:mm") + " " + "PM";
                    }
                    e.AdditionPay = reader["AdditionalPay"].ToString();


                    e.TypeOfPay = (type)Enum.Parse(typeof(type), reader["TypeOfAdditionalPay"].ToString());
                    temp = reader["Rate"].ToString();

                    if (temp == "")
                    {
                        e.Rate = 0;
                    }
                    else
                    {
                        
                         e.Rate = Convert.ToDouble(temp);
                    }
                    
                    e.TotalTime = getTimeInMinutes(e, connection);
                    e.TimeInHours = getTimeInHours(e, connection);

                    Te.Add(e);

                }
            }
            con.Close();


            return Te;
        }

        public string getTimeInMinutes(TimeEntry e, string connection)
        {
            string SELECT = $"SELECT DATEDIFF(MINUTE, '{e.TimeIn}' , '{e.TimeOut}') AS MinuteDiff";


            SqlCommand cmd = new SqlCommand();
            SqlConnection con = new SqlConnection(connection);
            cmd = new SqlCommand(SELECT, con);
            int i = 0;


            string temp;

            con.Open();
            int l = cmd.ExecuteNonQuery();
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    e.TotalTime = reader["MinuteDiff"].ToString();
                }

            }
            con.Close();

            return e.TotalTime;
        }

        public string getTimeInHours(TimeEntry e, string connection)
        {
            float temp = Convert.ToInt32(e.TotalTime);
            float t = (temp / 60) + float.Parse(e.AdditionPay);
            e.TimeInHours = t.ToString("#.##");

            return e.TimeInHours;
        }


        public List<TimeEntry> getQuarterEntriesByProvider(CommitteePayrollVM cm,TimeEntry t, string connection)
        {
            List<TimeEntry> q = new List<TimeEntry>();

#if DEBUG
                string select = $"SELECT  [Provider],[Committee],[Status],[Provider/Employee],[SMG_HR_ID],[Quarter]," +
                $"[DateAdded],[TimeIN],[TimeOut],[AdditionalPay],[TypeOfAdditionalPay]," +
                $"[Rate],[Id] FROM [TimeInputs] WHERE [Quarter] = '{cm.Qrt.QRT}' AND Provider = '{t.Provider}'";

#else
            string select = $"SELECT  [Provider],[Committee],[Status],[Provider/Employee],[SMG_HR_ID],[Quarter]," +
               $"[DateAdded],[TimeIN],[TimeOut],[AdditionalPay],[TypeOfAdditionalPay]," +
               $"[Rate],[Id] FROM [TimeInputs] WHERE [Quarter] = '{cm.Qrt.QRT}' AND Provider = '{t.Provider}'";
#endif

            SqlCommand cmd = new SqlCommand();
            SqlConnection con = new SqlConnection(connection);
            cmd = new SqlCommand(select, con);
            int i = 0;
            cmd.CommandTimeout = 1000;

            con.Open();
            int l = cmd.ExecuteNonQuery();
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    TimeEntry temp = new TimeEntry();
                    temp.Provider = reader["Provider"].ToString();
                    temp.Committee = reader["Committee"].ToString();
                    temp.SMG_HR_ID = reader["SMG_HR_ID"].ToString();
                    temp.Quarter = reader["Quarter"].ToString();

                    
                    DateTime dateTime = Convert.ToDateTime(reader["DateAdded"].ToString());
                    temp.DateAdded = dateTime.Date;
                    temp.Id = Convert.ToInt32(reader["Id"]);

                    if (DateTime.Parse(reader["TimeIN"].ToString()) > DateTime.Parse("12:00:00 AM") && DateTime.Parse(reader["TimeIN"].ToString()) < DateTime.Parse("11:59:59 AM"))
                    {
                        temp.TimeIn = Convert.ToDateTime(reader["TimeIN"].ToString()).ToString("hh:mm") + " " + "AM";
                        temp.TimeOut = Convert.ToDateTime(reader["TimeOut"].ToString()).ToString("hh:mm") + " " + "AM";
                    }
                    else
                    {
                        temp.TimeIn = Convert.ToDateTime(reader["TimeIN"].ToString()).ToString("hh:mm") + " " + "PM";
                        temp.TimeOut = Convert.ToDateTime(reader["TimeOut"].ToString()).ToString("hh:mm") + " " + "PM";
                    }
                    
                    temp.AdditionPay = reader["additionalPay"].ToString();
                    temp.Status = (stat)Enum.Parse(typeof(stat), reader["Status"].ToString());
                    temp.TypeOfPay = (type)Enum.Parse(typeof(type), reader["TypeOfAdditionalPay"].ToString());
                    string temp2 = reader["Rate"].ToString();

                    if (temp2 == "")
                    {
                        if(temp.Status.ToString() == "C")
                        {
                            temp.Rate = 200;
                        }
                        else
                        {
                            temp.Rate = 175;
                        }
                    }
                    else
                    {

                        temp.Rate = Convert.ToDouble(temp2);
                    }

                    temp.TotalTime = getTimeInMinutes(temp, connection);
                    temp.TimeInHours = getTimeInHours(temp, connection);

                    q.Add(temp);
                }

            }
            con.Close();

             


            return q;

        }

        public List<TimeEntry> getYearEntriesByProvider(CommitteePayrollVM cm, TimeEntry t, string connection)
        {
            List<TimeEntry> q = new List<TimeEntry>();
            DateTime date = DateTime.Now;

            string year = cm.Qrt.QRT.Substring(3, 4);
#if DEBUG
        string select = $"SELECT [Provider],[Committee],[Status],[Provider/Employee],[SMG_HR_ID],[Quarter]," +
                $"[DateAdded],[TimeIN],[TimeOut],[AdditionalPay],[TypeOfAdditionalPay],[Rate],[Id] FROM TimeInputs WHERE substring([Quarter], 4, 4) = '{year}' AND Provider = '{t.Provider}'";
#else
        string select = $"SELECT [Provider],[Committee],[Status],[Provider/Employee],[SMG_HR_ID],[Quarter]," +
                $"[DateAdded],[TimeIN],[TimeOut],[AdditionalPay],[TypeOfAdditionalPay],[Rate],[Id] FROM TimeInputs WHERE substring([Quarter], 4, 4) = '{year}' AND Provider = '{t.Provider}'";
#endif


            SqlCommand cmd = new SqlCommand();
            SqlConnection con = new SqlConnection(connection);
            cmd = new SqlCommand(select, con);
            int i = 0;
            cmd.CommandTimeout = 1000;

            con.Open();
            int l = cmd.ExecuteNonQuery();
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    TimeEntry temp = new TimeEntry();
                    temp.Provider = reader["Provider"].ToString();
                    temp.Committee = reader["Committee"].ToString();
                    temp.SMG_HR_ID = reader["SMG_HR_ID"].ToString();
                    temp.Quarter = reader["Quarter"].ToString();
                    DateTime dateTime = Convert.ToDateTime(reader["DateAdded"].ToString());
                    temp.DateAdded = dateTime.Date;
                    if (DateTime.Parse(reader["TimeIN"].ToString()) > DateTime.Parse("12:00:00 AM") && DateTime.Parse(reader["TimeIN"].ToString()) < DateTime.Parse("11:59:59 AM"))
                    {
                        temp.TimeIn = Convert.ToDateTime(reader["TimeIN"].ToString()).ToString("hh:mm") + " " + "AM";
                        temp.TimeOut = Convert.ToDateTime(reader["TimeOut"].ToString()).ToString("hh:mm") + " " + "AM";
                    }
                    else
                    {
                        temp.TimeIn = Convert.ToDateTime(reader["TimeIN"].ToString()).ToString("hh:mm") + " " + "PM";
                        temp.TimeOut = Convert.ToDateTime(reader["TimeOut"].ToString()).ToString("hh:mm") + " " + "PM";
                    }
                    temp.AdditionPay = reader["additionalPay"].ToString();
                    temp.Status = (stat)Enum.Parse(typeof(stat), reader["Status"].ToString());
                    temp.TypeOfPay = (type)Enum.Parse(typeof(type), reader["TypeOfAdditionalPay"].ToString());
                    temp.Id = Convert.ToInt32(reader["Id"]);

                    string temp2 = reader["Rate"].ToString();

                    if (temp2 == "")
                    {
                        if (temp.Status.ToString() == "C")
                        {
                            temp.Rate = 200;
                        }
                        else
                        {
                            temp.Rate = 175;
                        }
                    }
                    else
                    {

                        temp.Rate = Convert.ToDouble(temp2);
                    }

                    temp.TotalTime = getTimeInMinutes(temp, connection);
                    temp.TimeInHours = getTimeInHours(temp, connection);

                    q.Add(temp);
                }

            }
            con.Close();




            return q;

        }
        public void createQuarterlySummaryReportExcel(List<spQuarterlyTotalsReportOutputColumns> inputSpQuarterlyTotalsReportOutputColumnsList)
        {
            Workbook workbook = new Workbook();
            Worksheet ws = workbook.Worksheets[0];

            // Title
            ws.Range["A1:J1"].Merge();
            ws.Range["A1:J1"].Style.HorizontalAlignment = HorizontalAlignType.Center;
            ws.Range["A1:J1"].Style.Font.Size = 16;
            ws.Range["A1:J1"].Text = "Allocation of Committee Time Summary";
            ws.Range["A1:J1"].RowHeight = 25;

            // Quarter
            ws.Range["A2:J2"].Merge();
            ws.Range["A2:J2"].Style.HorizontalAlignment = HorizontalAlignType.Center;
            ws.Range["A2:J2"].Style.Font.Size = 16;
            ws.Range["A2:J2"].Text = inputSpQuarterlyTotalsReportOutputColumnsList[0].Quarter;
            ws.Range["A2:J2"].RowHeight = 25;

            // Rates
            string memberPayRate = inputSpQuarterlyTotalsReportOutputColumnsList[0].MemberPayRate.Replace(".00", "");
            string chairmanPayRate = inputSpQuarterlyTotalsReportOutputColumnsList[0].ChairmanPayRate.Replace(".00", "");
            ws.Range["A3:J3"].Merge();
            ws.Range["A3:J3"].Style.HorizontalAlignment = HorizontalAlignType.Center;
            ws.Range["A3:J3"].Style.Font.Size = 16;
            ws.Range["A3:J3"].Text = $"Member Hourly Rate:  {memberPayRate}  Chairman Hourly Rate:  {chairmanPayRate}";
            ws.Range["A3:J3"].RowHeight = 25;

            // Column Headers

            CellRange colHeadersrange = ws.Range["A4:J4"];
            IBorder leftBorder = colHeadersrange.Borders[BordersLineType.EdgeLeft];
            leftBorder.LineStyle = LineStyleType.Thin;
            leftBorder.Color = Color.Black;
            IBorder rightBorder = colHeadersrange.Borders[BordersLineType.EdgeRight];
            rightBorder.LineStyle = LineStyleType.Thin;
            rightBorder.Color = Color.Black;
            IBorder topBorder = colHeadersrange.Borders[BordersLineType.EdgeTop];
            topBorder.LineStyle = LineStyleType.Thin;
            topBorder.Color = Color.Black;
            IBorder bottomBorder = colHeadersrange.Borders[BordersLineType.EdgeBottom];
            bottomBorder.LineStyle = LineStyleType.Thin;
            bottomBorder.Color = Color.Black;
            colHeadersrange.Style.HorizontalAlignment = HorizontalAlignType.Center;
            colHeadersrange.Style.Font.Size = 10;
            colHeadersrange.Style.Color = Color.LightGray;

            // Provider
            ws.Range["A4"].Text = "\n\nProvider";
            ws.Range["A4"].ColumnWidth = 25;

            // Compliance Committee
            ws.Range["B4"].Text = "\nCompliance\nCommittee";
            ws.Range["B4"].ColumnWidth = 25;


            // SMG Finance Committee
            ws.Range["C4"].Text = "\nSMG Finance\nCommittee";
            ws.Range["C4"].ColumnWidth = 25;


            // SMG Quality Committee
            ws.Range["D4"].Text = "\nSMG Quality\nCommittee";
            ws.Range["D4"].ColumnWidth = 25;


            // Managed Care & Contracting Committee
            ws.Range["E4"].Text = "Managed Care &\nContracting\nCommittee";
            ws.Range["E4"].ColumnWidth = 25;


            // Pediatric Committee
            ws.Range["F4"].Text = "Pediatric Committee";
            ws.Range["F4"].ColumnWidth = 25;


            // Total Hours
            ws.Range["G4"].Text = "\n\nTotal Hours";
            ws.Range["G4"].ColumnWidth = 25;


            // Gross Reimbursement
            ws.Range["H4"].Text = "\n\nGross Reimbursement";
            ws.Range["H4"].ColumnWidth = 25;


            // Chairman Hours
            ws.Range["I4"].Text = "\n\nChairman Hours";
            ws.Range["I4"].ColumnWidth = 25;


            // Member Hours
            ws.Range["J4"].Text = "\n\nMember Hours";
            ws.Range["J4"].ColumnWidth = 25;


            int rowNumber = 5;
            string rowNumberString = rowNumber.ToString();
            for (int providerLineCtr = 0; providerLineCtr < inputSpQuarterlyTotalsReportOutputColumnsList.Count; providerLineCtr++)
            {
                CellRange rowrange = ws.Range[$"A{rowNumberString}:J{rowNumberString}"];
                leftBorder = rowrange.Borders[BordersLineType.EdgeLeft];
                leftBorder.LineStyle = LineStyleType.Thin;
                leftBorder.Color = Color.Black;
                rightBorder = rowrange.Borders[BordersLineType.EdgeRight];
                rightBorder.LineStyle = LineStyleType.Thin;
                rightBorder.Color = Color.Black;
                topBorder = rowrange.Borders[BordersLineType.EdgeTop];
                topBorder.LineStyle = LineStyleType.Thin;
                topBorder.Color = Color.Black;
                bottomBorder = rowrange.Borders[BordersLineType.EdgeBottom];
                bottomBorder.LineStyle = LineStyleType.Thin;
                bottomBorder.Color = Color.Black;
                rowrange.Style.HorizontalAlignment = HorizontalAlignType.Right;
                rowrange.Style.Font.Size = 10;

                // Provider
                ws.Range[$"A{rowNumberString}"].HorizontalAlignment = HorizontalAlignType.Left;
                ws.Range[$"A{rowNumberString}"].Text = inputSpQuarterlyTotalsReportOutputColumnsList[providerLineCtr].ProviderName;

                // Compliance Committee Member Total Hours
                ws.Range[$"B{rowNumberString}"].Text = inputSpQuarterlyTotalsReportOutputColumnsList[providerLineCtr].ComplianceCommitteeTotalHours;
                ws.Range[$"B{rowNumberString}"].IgnoreErrorOptions = IgnoreErrorType.NumberAsText;

                // SMG Finance Committee Member Total Hours
                ws.Range[$"C{rowNumberString}"].Text = inputSpQuarterlyTotalsReportOutputColumnsList[providerLineCtr].SMGFinanceCommitteeTotalHours;
                ws.Range[$"C{rowNumberString}"].IgnoreErrorOptions = IgnoreErrorType.NumberAsText;

                // SMG Quality Committee Member Total Hours
                ws.Range[$"D{rowNumberString}"].Text = inputSpQuarterlyTotalsReportOutputColumnsList[providerLineCtr].SMGQualityCommitteeTotalHours;
                ws.Range[$"D{rowNumberString}"].IgnoreErrorOptions = IgnoreErrorType.NumberAsText;


                // Managed Care & Contracting Committee Member Total Hours
                ws.Range[$"E{rowNumberString}"].Text = inputSpQuarterlyTotalsReportOutputColumnsList[providerLineCtr].ManagedCareAndContractingCommitteeTotalHours;
                ws.Range[$"E{rowNumberString}"].IgnoreErrorOptions = IgnoreErrorType.NumberAsText;

                // Pediatric Committee Member Total Hours
                ws.Range[$"F{rowNumberString}"].Text = inputSpQuarterlyTotalsReportOutputColumnsList[providerLineCtr].PediatricCommitteeTotalHours;
                ws.Range[$"F{rowNumberString}"].IgnoreErrorOptions = IgnoreErrorType.NumberAsText;

                // Member Total Hours
                ws.Range[$"G{rowNumberString}"].Text = inputSpQuarterlyTotalsReportOutputColumnsList[providerLineCtr].TotalHours;
                ws.Range[$"G{rowNumberString}"].IgnoreErrorOptions = IgnoreErrorType.NumberAsText;

                // Member Gross Reimbursement
                ws.Range[$"H{rowNumberString}"].Text = inputSpQuarterlyTotalsReportOutputColumnsList[providerLineCtr].TotalReimbursement;
                ws.Range[$"H{rowNumberString}"].IgnoreErrorOptions = IgnoreErrorType.NumberAsText;

                // Member Chairman Total Hours
                ws.Range[$"I{rowNumberString}"].Text = inputSpQuarterlyTotalsReportOutputColumnsList[providerLineCtr].TotalChairmanHours;
                ws.Range[$"I{rowNumberString}"].IgnoreErrorOptions = IgnoreErrorType.NumberAsText;

                // Member Total Hours
                ws.Range[$"J{rowNumberString}"].Text = inputSpQuarterlyTotalsReportOutputColumnsList[providerLineCtr].TotalMemberHours;
                ws.Range[$"J{rowNumberString}"].IgnoreErrorOptions = IgnoreErrorType.NumberAsText;

                rowNumber++;
                rowNumberString = rowNumber.ToString();
            }

            // Totals Line
            CellRange totalsrowrange = ws.Range[$"A{rowNumberString}:J{rowNumberString}"];
            leftBorder = totalsrowrange.Borders[BordersLineType.EdgeLeft];
            leftBorder.LineStyle = LineStyleType.Thin;
            leftBorder.Color = Color.Black;
            rightBorder = totalsrowrange.Borders[BordersLineType.EdgeRight];
            rightBorder.LineStyle = LineStyleType.Thin;
            rightBorder.Color = Color.Black;
            topBorder = totalsrowrange.Borders[BordersLineType.EdgeTop];
            topBorder.LineStyle = LineStyleType.Thin;
            topBorder.Color = Color.Black;
            bottomBorder = totalsrowrange.Borders[BordersLineType.EdgeBottom];
            bottomBorder.LineStyle = LineStyleType.Thin;
            bottomBorder.Color = Color.Black;
            totalsrowrange.Style.HorizontalAlignment = HorizontalAlignType.Right;
            totalsrowrange.Style.Font.Size = 10;

            // Totals text
            ws.Range[$"A{rowNumberString}"].Text = "Totals";
            ws.Range[$"A{rowNumberString}"].HorizontalAlignment = HorizontalAlignType.Left;

            // Grand Total Hours
            ws.Range[$"G{rowNumberString}"].Text = inputSpQuarterlyTotalsReportOutputColumnsList[0].GrandTotalHours;
            ws.Range[$"G{rowNumberString}"].IgnoreErrorOptions = IgnoreErrorType.NumberAsText;

            // Grand Total Reimbursement
            ws.Range[$"H{rowNumberString}"].Text = inputSpQuarterlyTotalsReportOutputColumnsList[0].GrandTotalReimbursement;
            ws.Range[$"H{rowNumberString}"].IgnoreErrorOptions = IgnoreErrorType.NumberAsText;

            // Grand Total Chairman Hours
            ws.Range[$"I{rowNumberString}"].Text = inputSpQuarterlyTotalsReportOutputColumnsList[0].GrandTotalChairmanHours;
            ws.Range[$"I{rowNumberString}"].IgnoreErrorOptions = IgnoreErrorType.NumberAsText;


            // Grand Total Member Hours
            ws.Range[$"J{rowNumberString}"].Text = inputSpQuarterlyTotalsReportOutputColumnsList[0].GrandTotalMemberHours;
            ws.Range[$"J{rowNumberString}"].IgnoreErrorOptions = IgnoreErrorType.NumberAsText;


            // Pay Rate Test Line
            rowNumber++;
            rowNumberString = rowNumber.ToString();

            CellRange payratetextrowrange = ws.Range[$"A{rowNumberString}:J{rowNumberString}"];
            leftBorder = payratetextrowrange.Borders[BordersLineType.EdgeLeft];
            leftBorder.LineStyle = LineStyleType.Thin;
            leftBorder.Color = Color.Black;
            rightBorder = payratetextrowrange.Borders[BordersLineType.EdgeRight];
            rightBorder.LineStyle = LineStyleType.Thin;
            rightBorder.Color = Color.Black;
            topBorder = payratetextrowrange.Borders[BordersLineType.EdgeTop];
            topBorder.LineStyle = LineStyleType.Thin;
            topBorder.Color = Color.Black;
            bottomBorder = payratetextrowrange.Borders[BordersLineType.EdgeBottom];
            bottomBorder.LineStyle = LineStyleType.Thin;
            bottomBorder.Color = Color.Black;
            payratetextrowrange.Style.HorizontalAlignment = HorizontalAlignType.Right;
            payratetextrowrange.Style.Font.Size = 10;

            // Pay Rate text
            ws.Range[$"H{rowNumberString}"].Text = "Pay Rate:";

            // Pay Rates Line
            rowNumber++;
            rowNumberString = rowNumber.ToString();

            CellRange payratesrowrange = ws.Range[$"A{rowNumberString}:J{rowNumberString}"];
            leftBorder = payratesrowrange.Borders[BordersLineType.EdgeLeft];
            leftBorder.LineStyle = LineStyleType.Thin;
            leftBorder.Color = Color.Black;
            rightBorder = payratesrowrange.Borders[BordersLineType.EdgeRight];
            rightBorder.LineStyle = LineStyleType.Thin;
            rightBorder.Color = Color.Black;
            topBorder = payratesrowrange.Borders[BordersLineType.EdgeTop];
            topBorder.LineStyle = LineStyleType.Thin;
            topBorder.Color = Color.Black;
            bottomBorder = payratesrowrange.Borders[BordersLineType.EdgeBottom];
            bottomBorder.LineStyle = LineStyleType.Thin;
            bottomBorder.Color = Color.Black;
            payratesrowrange.Style.HorizontalAlignment = HorizontalAlignType.Right;
            payratesrowrange.Style.Font.Size = 10;

            // Chairman Pay Rate
            ws.Range[$"I{rowNumberString}"].Text = inputSpQuarterlyTotalsReportOutputColumnsList[0].ChairmanPayRate;
            ws.Range[$"I{rowNumberString}"].IgnoreErrorOptions = IgnoreErrorType.NumberAsText;

            // Member Pay Rate
            ws.Range[$"J{rowNumberString}"].Text = inputSpQuarterlyTotalsReportOutputColumnsList[0].MemberPayRate;
            ws.Range[$"J{rowNumberString}"].IgnoreErrorOptions = IgnoreErrorType.NumberAsText;

            // Chairman and Member Reimbursement line
            rowNumber++;
            rowNumberString = rowNumber.ToString();

            CellRange chairmanAndMemberReimbursementrowrange = ws.Range[$"A{rowNumberString}:J{rowNumberString}"];
            leftBorder = chairmanAndMemberReimbursementrowrange.Borders[BordersLineType.EdgeLeft];
            leftBorder.LineStyle = LineStyleType.Thin;
            leftBorder.Color = Color.Black;
            rightBorder = chairmanAndMemberReimbursementrowrange.Borders[BordersLineType.EdgeRight];
            rightBorder.LineStyle = LineStyleType.Thin;
            rightBorder.Color = Color.Black;
            topBorder = chairmanAndMemberReimbursementrowrange.Borders[BordersLineType.EdgeTop];
            topBorder.LineStyle = LineStyleType.Thin;
            topBorder.Color = Color.Black;
            bottomBorder = chairmanAndMemberReimbursementrowrange.Borders[BordersLineType.EdgeBottom];
            bottomBorder.LineStyle = LineStyleType.Thin;
            bottomBorder.Color = Color.Black;
            chairmanAndMemberReimbursementrowrange.Style.HorizontalAlignment = HorizontalAlignType.Right;
            chairmanAndMemberReimbursementrowrange.Style.Font.Size = 10;

            // Grand Total Chairman Reimbursement
            ws.Range[$"I{rowNumberString}"].Text = inputSpQuarterlyTotalsReportOutputColumnsList[0].GrandTotalChairmanReimbursement;
            ws.Range[$"I{rowNumberString}"].IgnoreErrorOptions = IgnoreErrorType.NumberAsText;


            // Grand Total Member Reimbursement
            ws.Range[$"J{rowNumberString}"].Text = inputSpQuarterlyTotalsReportOutputColumnsList[0].GrandTotalMemberReimbursement;
            ws.Range[$"J{rowNumberString}"].IgnoreErrorOptions = IgnoreErrorType.NumberAsText;



            // blank line for separation
            rowNumber++;
            rowNumberString = rowNumber.ToString();

            CellRange blankrowrange = ws.Range[$"A{rowNumberString}:J{rowNumberString}"];
            leftBorder = blankrowrange.Borders[BordersLineType.EdgeLeft];
            leftBorder.LineStyle = LineStyleType.Thin;
            leftBorder.Color = Color.Black;
            rightBorder = blankrowrange.Borders[BordersLineType.EdgeRight];
            rightBorder.LineStyle = LineStyleType.Thin;
            rightBorder.Color = Color.Black;
            topBorder = blankrowrange.Borders[BordersLineType.EdgeTop];
            topBorder.LineStyle = LineStyleType.Thin;
            topBorder.Color = Color.Black;
            bottomBorder = blankrowrange.Borders[BordersLineType.EdgeBottom];
            bottomBorder.LineStyle = LineStyleType.Thin;
            bottomBorder.Color = Color.Black;
            blankrowrange.Style.HorizontalAlignment = HorizontalAlignType.Right;
            blankrowrange.Style.Font.Size = 10;

            // Committee payment Total line.
            rowNumber++;
            rowNumberString = rowNumber.ToString();

            // non-merged cells
            CellRange committeePaymentTotalNonMergedrowrange = ws.Range[$"A{rowNumberString}:G{rowNumberString}"];
            leftBorder = committeePaymentTotalNonMergedrowrange.Borders[BordersLineType.EdgeLeft];
            leftBorder.LineStyle = LineStyleType.Thin;
            leftBorder.Color = Color.Black;
            rightBorder = committeePaymentTotalNonMergedrowrange.Borders[BordersLineType.EdgeRight];
            rightBorder.LineStyle = LineStyleType.Thin;
            rightBorder.Color = Color.Black;
            topBorder = committeePaymentTotalNonMergedrowrange.Borders[BordersLineType.EdgeTop];
            topBorder.LineStyle = LineStyleType.Thin;
            topBorder.Color = Color.Black;
            bottomBorder = committeePaymentTotalNonMergedrowrange.Borders[BordersLineType.EdgeBottom];
            bottomBorder.LineStyle = LineStyleType.Thin;
            bottomBorder.Color = Color.Black;
            committeePaymentTotalNonMergedrowrange.Style.HorizontalAlignment = HorizontalAlignType.Right;
            committeePaymentTotalNonMergedrowrange.Style.Font.Size = 10;

            // merged cells
            ws.Range[$"H{rowNumberString}:I{rowNumberString}"].Merge();
            ws.Range[$"H{rowNumberString}:I{rowNumberString}"].Style.HorizontalAlignment = HorizontalAlignType.Center;
            ws.Range[$"H{rowNumberString}:I{rowNumberString}"].Style.Font.Size = 10;
            ws.Range[$"H{rowNumberString}:I{rowNumberString}"].Text = "Committee Payment Total:";

            leftBorder = ws.Range[$"H{rowNumberString}:I{rowNumberString}"].Borders[BordersLineType.EdgeLeft];
            leftBorder.LineStyle = LineStyleType.Thin;
            leftBorder.Color = Color.Black;
            rightBorder = ws.Range[$"H{rowNumberString}:I{rowNumberString}"].Borders[BordersLineType.EdgeRight];
            rightBorder.LineStyle = LineStyleType.Thin;
            rightBorder.Color = Color.Black;
            topBorder = ws.Range[$"H{rowNumberString}:I{rowNumberString}"].Borders[BordersLineType.EdgeTop];
            topBorder.LineStyle = LineStyleType.Thin;
            topBorder.Color = Color.Black;
            bottomBorder = ws.Range[$"H{rowNumberString}:I{rowNumberString}"].Borders[BordersLineType.EdgeBottom];
            bottomBorder.LineStyle = LineStyleType.Thin;
            bottomBorder.Color = Color.Black;
            ws.Range[$"H{rowNumberString}:I{rowNumberString}"].Style.HorizontalAlignment = HorizontalAlignType.Center;
            ws.Range[$"H{rowNumberString}:I{rowNumberString}"].Style.Font.Size = 10;

            // Committee Payment Total
            ws.Range[$"J{rowNumberString}"].Merge();
            ws.Range[$"J{rowNumberString}"].Style.HorizontalAlignment = HorizontalAlignType.Right;
            ws.Range[$"J{rowNumberString}"].Style.Font.Size = 10;
            ws.Range[$"J{rowNumberString}"].Text = inputSpQuarterlyTotalsReportOutputColumnsList[0].GrandTotalCommitteePayment;
            ws.Range[$"J{rowNumberString}"].IgnoreErrorOptions = IgnoreErrorType.NumberAsText;

            leftBorder = ws.Range[$"J{rowNumberString}"].Borders[BordersLineType.EdgeLeft];
            leftBorder.LineStyle = LineStyleType.Thin;
            leftBorder.Color = Color.Black;
            rightBorder = ws.Range[$"J{rowNumberString}"].Borders[BordersLineType.EdgeRight];
            rightBorder.LineStyle = LineStyleType.Thin;
            rightBorder.Color = Color.Black;
            topBorder = ws.Range[$"J{rowNumberString}"].Borders[BordersLineType.EdgeTop];
            topBorder.LineStyle = LineStyleType.Thin;
            topBorder.Color = Color.Black;
            bottomBorder = ws.Range[$"J{rowNumberString}"].Borders[BordersLineType.EdgeBottom];
            bottomBorder.LineStyle = LineStyleType.Thin;
            bottomBorder.Color = Color.Black;


            workbook.SaveToFile($@"\\ps-nas\BackUpToDisk\development\CommitteePayroll\Test.xls");

        }
        public void runExcel(CommitteePayrollVM comm)
        {
            CommitteePayrollVM committeePayrollVM = comm;

            for (int i = 0; i < committeePayrollVM.timeEntries.Count(); i++)
            {

                committeePayrollVM.SumOfHours = committeePayrollVM.SumOfHours + Convert.ToDouble(committeePayrollVM.timeEntries[i].TimeInHours);


                //this rate may change and you will need to update the set values here 
                if (committeePayrollVM.timeEntries[i].Status.ToString() == "C")
                {
                    committeePayrollVM.timeEntries[i].Rate = 200;
                }
                else
                {
                    committeePayrollVM.timeEntries[i].Rate = 175;
                }
            }

            Workbook workbook = new Workbook();
            Worksheet ws = workbook.Worksheets[0];


            ws.Range[2, 1].Value = "Provider";
            List<string> committeesFound = new List<string>();
            bool found = false;
            int t = 0;
            for (int i = 0; i < committeePayrollVM.timeEntries.Count(); i++)
            {
                if (committeesFound.Count() == 0)
                {
                    ws.Range[2, i + 2].Value = committeePayrollVM.timeEntries[i].Committee;
                    committeesFound.Add(committeePayrollVM.timeEntries[i].Committee);
                    found = true;
                }
                else
                {
                    for (int j = 0; j < committeesFound.Count(); j++)
                    {
                        if (committeePayrollVM.timeEntries[i].Committee != committeesFound[j])
                        {
                            found = false;
                        }
                        else
                        {
                            found = true;
                            break;
                        }
                        t = j;
                    }
                    if (found == false)
                    {
                        ws.Range[2, t + 3].Value = committeePayrollVM.timeEntries[i].Committee;
                        committeesFound.Add(committeePayrollVM.timeEntries[i].Committee);
                    }

                }

                
             
            }

            ws.Range[2, t + 4].Value = "Total Hours";
            ws.Range[2, t + 5].Value = "Gross Reimbursment";
            ws.Range[2, t + 6].Value = "Chairman Hours";
            ws.Range[2, t + 7].Value = "Member Hours";

            double gross = 0;
            int temp = 0;
            int l = 0;
            int r = 0;
            double sumGross = 0;
            double HoursSum = 0;
            double MemberTotalHours = 0;
            double ChairTotalHours = 0;
            found = false;
            List<string> provList = new List<string>();
            for (int i = 0; i < committeePayrollVM.timeEntries.Count(); i++)
            {
                double totaltimeHours = 0;
                double TimeinHoursTemp = 0;
                double sumOfMemHours = 0;
                double sumofChairHours = 0;

                if (provList.Count() == 0)
                {
                    ws.Range[r + 3, 1].Value = committeePayrollVM.timeEntries[i].Provider;
                    for (int z = 0; z < committeePayrollVM.timeEntries.Count(); z++)
                    {
                        double commTime = 0;

                        if (committeePayrollVM.timeEntries[i].Provider == committeePayrollVM.timeEntries[z].Provider)
                        {
                            if (committeePayrollVM.timeEntries[z].Status.ToString() == "C")
                            {
                                sumofChairHours = sumofChairHours + Convert.ToDouble(committeePayrollVM.timeEntries[z].TimeInHours);
                            }
                            else
                            {
                                sumOfMemHours = sumOfMemHours + Convert.ToDouble(committeePayrollVM.timeEntries[z].TimeInHours);
                            }

                            commTime = getCommitteeTimes(committeePayrollVM.timeEntries[z]);

                            totaltimeHours = totaltimeHours + Convert.ToDouble(committeePayrollVM.timeEntries[z].TimeInHours);

                             TimeinHoursTemp = 0;
                            for (int n = 0; n < committeePayrollVM.timeEntries.Count(); n++)
                            {
                                if(committeePayrollVM.timeEntries[z].Committee == committeePayrollVM.timeEntries[n].Committee && committeePayrollVM.timeEntries[n].Provider == committeePayrollVM.timeEntries[z].Provider)
                                {
                                    TimeinHoursTemp = TimeinHoursTemp + Convert.ToDouble(committeePayrollVM.timeEntries[z].TimeInHours);
                                    committeePayrollVM.timeEntries[z].TimeInHours = TimeinHoursTemp.ToString();
                                    
                                }
                            }
                            
                            for (int j = 0; j < committeesFound.Count(); j++)
                            {
                                
                                if (committeePayrollVM.timeEntries[z].Committee == committeesFound[j])
                                {
                                    
                                    ws.Range[r + 3, j + 2].Value = commTime.ToString("#.##");

                                    
                                }
                            }
                            
                                
                                    
                                

                            

                            provList.Add(committeePayrollVM.timeEntries[i].Provider);
                        }
                    }
                }
                else
                {
                    
                    for (int p = 0; p < provList.Count();p++)
                    {
                        if (committeePayrollVM.timeEntries[i].Provider != provList[p])
                        {
                            found = false;
                        }
                        else
                        {
                            found = true;
                            break;
                        }

                    }
                    if(found == false)
                    {
                        r++;
                        ws.Range[r + 3, 1].Value = committeePayrollVM.timeEntries[i].Provider;
                        for (int z = 0; z < committeePayrollVM.timeEntries.Count(); z++)
                        {
                            double commTime = 0;

                            if (committeePayrollVM.timeEntries[i].Provider == committeePayrollVM.timeEntries[z].Provider)
                            {
                                if (committeePayrollVM.timeEntries[z].Status.ToString() == "C")
                                {
                                    sumofChairHours = sumofChairHours + Convert.ToDouble(committeePayrollVM.timeEntries[z].TimeInHours);
                                }
                                else
                                {
                                    sumOfMemHours = sumOfMemHours + Convert.ToDouble(committeePayrollVM.timeEntries[z].TimeInHours);
                                }

                                commTime = getCommitteeTimes(committeePayrollVM.timeEntries[z]);

                                totaltimeHours = totaltimeHours + Convert.ToDouble(committeePayrollVM.timeEntries[z].TimeInHours);

                                TimeinHoursTemp = 0;
                                for (int n = 0; n < committeePayrollVM.timeEntries.Count(); n++)
                                {
                                    if (committeePayrollVM.timeEntries[z].Committee == committeePayrollVM.timeEntries[n].Committee && committeePayrollVM.timeEntries[n].Provider == committeePayrollVM.timeEntries[z].Provider)
                                    {
                                        TimeinHoursTemp = TimeinHoursTemp + Convert.ToDouble(committeePayrollVM.timeEntries[z].TimeInHours);
                                        committeePayrollVM.timeEntries[z].TimeInHours = TimeinHoursTemp.ToString();

                                    }
                                }

                                for (int j = 0; j < committeesFound.Count(); j++)
                                {

                                    if (committeePayrollVM.timeEntries[z].Committee == committeesFound[j])
                                    {

                                        ws.Range[r + 3, j + 2].Value = commTime.ToString("#.##");


                                    }
                                }



                                provList.Add(committeePayrollVM.timeEntries[i].Provider);
                            }
                        }

                    }
                }

                if(found == true)
                {

                }
                else
                {
                    temp = ws.LastDataColumn;

                    ws.Range[r + 3, temp - 3].Value = (sumOfMemHours + sumofChairHours).ToString("#.##");
                    ws.Range[r + 3, temp - 3].ConvertToNumber();

                    gross = (sumOfMemHours * 175) + (sumofChairHours * 200);
                    string grossTemp = gross.ToString("$#,##0.00");
                    ws.Range[r + 3, temp - 2].Value = grossTemp;
                    ws.SetCaculateValue(grossTemp, r + 3, temp - 2);
                    
                    sumGross = gross + sumGross;
                    HoursSum = HoursSum + totaltimeHours;
                    MemberTotalHours = MemberTotalHours + sumOfMemHours;
                    ChairTotalHours = ChairTotalHours + sumofChairHours;

                    ws.Range[r + 3, temp - 1].Value = sumofChairHours.ToString("#.##");
                    ws.Range[r + 3, temp].Value = sumOfMemHours.ToString("#.##");
                    

                    
                    l = r;
                }

               

            }

            ws.Range[l + 4, 1].Value = "Totals:";



            temp = ws.LastDataColumn;

            ws.Range[l + 4, temp - 3].Value = HoursSum.ToString("#.##");
            string converter = sumGross.ToString("$#,##0.00");
            ws.Range[l + 4, temp - 2].Value = converter;
            ws.SetCaculateValue(converter, l + 4, temp - 2);




            ws.Range[l + 4, temp - 1].Value = ChairTotalHours.ToString("#.##");
            ws.Range[l + 4, temp].Value = MemberTotalHours.ToString("#.##");

            ws.Range[l + 5, temp - 2].Value = "Pay Rate:";
            ws.Range[l + 5, temp - 1].Value = "$200.00";
            ws.SetCaculateValue("$200.00", l + 5, temp - 1);
            ws.Range[l + 5, temp].Value = "$175.00";
            ws.SetCaculateValue("$175.00", l + 5, temp);

            ws.Range[l + 6, temp].Value = (MemberTotalHours * 175.00).ToString("#.##");
            ws.SetCaculateValue((MemberTotalHours * 175.00).ToString("$#,##0.00"), l + 6, temp);

            ws.Range[l + 6, temp - 1].Value = (ChairTotalHours * 200.00).ToString("#.##");
            ws.SetCaculateValue((ChairTotalHours * 175.00).ToString("$#,##0.00"), l + 6, temp - 1);

            ws.Range[l + 8, temp - 1].Value = "Committee Payment Total:";
            ws.Range[l + 8, temp].Value = ((MemberTotalHours * 175.00) + (ChairTotalHours * 200.00)).ToString("#.##");
            ws.SetCaculateValue(((MemberTotalHours * 175.00) + (ChairTotalHours * 200.00)).ToString("$#,##0.00"), l + 8, temp);


            workbook.Worksheets.Remove("Sheet2");
            workbook.Worksheets.Remove("Sheet3");

            
            workbook.SaveToFile($@"\\ps-nas\BackUpToDisk\development\CommitteePayroll\Test.xls");
            
            
        }

        public Provider getProviderEmail(string connection, string SMGID)
        {
            Provider prov = new Provider();

            string select = $@"SELECT * FROM ProviderEmailList WHERE SMG_HR_ID = '{SMGID}'";

            SqlCommand cmd = new SqlCommand();
            SqlConnection con = new SqlConnection(connection);
            cmd = new SqlCommand(select, con);
            int i = 0;


            

            con.Open();
            int l = cmd.ExecuteNonQuery();
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    prov.ProviderName = reader["ProviderName"].ToString();
                    prov.SMG_HR_ID = reader["SMG_HR_ID"].ToString();
                    prov.EmailAddress = reader["EmailAddress"].ToString();
                }

            }
            con.Close();


            return prov;

        }

        public void addEmailList(Provider prov,string committee, CommitteePayrollVM cm,string connection)
        {
            string insert = $@"INSERT INTO QuarterlyReport (SMG_HR_ID,ProviderName,Quarter,Committee,EmailAddress,EmailDate)"
                + $@"VALUES ('{prov.SMG_HR_ID}','{prov.ProviderName}','{cm.Qrt.QRT}','{committee}','{prov.EmailAddress}','{DateTime.Now}')";
            SqlCommand cmd = new SqlCommand();
            SqlConnection con = new SqlConnection(connection);
            cmd = new SqlCommand(insert, con);
            int i = 0;

            con.Open();
            i = cmd.ExecuteNonQuery();
            con.Close();


        }

        public List<EmailList> getEmailList(CommitteePayrollVM cm, string connection)
        {
            List<EmailList> q = new List<EmailList>();
            

            string select = @$"SELECT * FROM QuarterlyReport WHERE Quarter = '{cm.Qrt.QRT}'";


            SqlCommand cmd = new SqlCommand();
            SqlConnection con = new SqlConnection(connection);
            cmd = new SqlCommand(select, con);
            int i = 0;

            con.Open();
            int l = cmd.ExecuteNonQuery();
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    EmailList e = new EmailList();
                    e.Provider = reader["ProviderName"].ToString();
                    e.SMG_HR_ID = reader["SMG_HR_ID"].ToString();
                    e.Quarter = reader["Quarter"].ToString();
                    e.Committee = reader["Committee"].ToString();
                    e.Email = reader["EmailAddress"].ToString();

                    DateTime date = DateTime.Parse(reader["EmailDate"].ToString());
                    e.EmailDate = date.ToShortDateString();

                    q.Add(e);

                }

            }
            con.Close();



            return q;
        }

        public void UpdateData(TimeEntry e,string connection)
        {
            string update = $@"UPDATE TimeInputs SET [Provider] = '{e.Provider}',[Committee] = '{e.Committee}',[Status] = '{e.Status}',[Provider/Employee] = '{e.provider_Employee}',
                                [SMG_HR_ID] = '{e.SMG_HR_ID}',[TimeIN] = '{e.TimeIn}',[TimeOut] = '{e.TimeOut}',[AdditionalPay] = '{e.AdditionPay}',[TypeOfAdditionalPay] = '{e.TypeOfPay}',
                                    [TotalTime] = '{e.TotalTime}',[DateAdded] = '{e.DateAdded}',[Quarter] = '{e.Quarter}', [Rate] = '{e.Rate}' WHERE [Id] = '{e.Id}'";
            SqlCommand cmd = new SqlCommand();
            SqlConnection con = new SqlConnection(connection);
            cmd = new SqlCommand(update, con);
            int i = 0;

            con.Open();
            i = cmd.ExecuteNonQuery();
            con.Close();

        }

        public double getCommitteeTimes(TimeEntry c)
        {
            double cTime = 0;
#if DEBUG
            string connection = "Data Source = smg-sql01; Initial Catalog = CommitteePayroll; Persist Security Info=True; User ID = AppUser; Password=SoMm1t!@";
#else
    string connection = "Data Source = smg-sql01; Initial Catalog = CommitteePayroll; Persist Security Info=True; User ID = AppUser; Password=SoMm1t!@";

#endif

            string select = @$"SELECT * FROM TimeInputs WHERE Provider = '{c.Provider}' AND Committee = '{c.Committee}' AND Quarter = '{c.Quarter}' ORDER BY DateAdded ASC";


            SqlCommand cmd = new SqlCommand();
            SqlConnection con = new SqlConnection(connection);
            cmd = new SqlCommand(select, con);
            int i = 0;

            con.Open();
            int l = cmd.ExecuteNonQuery();
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    cTime = cTime + (Convert.ToDouble(reader["TotalTime"]) / 60) + (Convert.ToDouble(reader["AdditionalPay"]));

                }

            }
            con.Close();



            return cTime;
        }

       

    }
}
