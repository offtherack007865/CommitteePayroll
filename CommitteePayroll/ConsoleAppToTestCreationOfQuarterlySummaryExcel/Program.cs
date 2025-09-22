using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

using CommitteePayroll.Models;
using CommitteePayroll.Logic;


namespace ConsoleAppToTestCreationOfQuarterlySummaryExcel
{
    public class Program
    {
        public static string connection = "";
        public static SqlLogic sqlLogic = new SqlLogic();
        public static void Main(string[] args)
        {
            connection = "Data Source = smg-sql01; Initial Catalog = CommitteePayroll; Persist Security Info=True; User ID = AppUser; Password=SoMm1t!@";

            const decimal chairmanPayRate = 200;
            const decimal memberPayRate = 175;

            spQuarterlyTotalsReportOutput
                mySpQuarterlyTotalsReportOutput =
                    sqlLogic.executeSpQuarterlyTotsReport
                    (
                        "Q4 2023" //sqlLogic.getQuarter(connection) //string inputQuarter
                        , chairmanPayRate                               //, decimal inputChairmanPayRate
                        , memberPayRate                                //, decimal inputMemberPayRate
                        , connection                                         //, string inputConnectionString)
                    );

            if (mySpQuarterlyTotalsReportOutput.IsOk == true )
            {
                sqlLogic.createQuarterlySummaryReportExcel(mySpQuarterlyTotalsReportOutput.spQuarterlyTotalsReportOutputColumnsList);
            }

        }
    }
}
