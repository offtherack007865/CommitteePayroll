using System;
using System.IO;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.Compilation;
using System.Web.Mvc;
using Spire.Xls;
using System.Data.SqlClient;
using CommitteePayroll.Logic;
using CommitteePayroll.Models;
using System.Security.Principal;
using System.Drawing;
using Spire.Xls.Core;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using iText;
using iText.Kernel.Pdf;
using iText.Layout.Element;
using iText.Layout.Properties;
using iText.Layout;
using iText.Kernel.Pdf.Canvas.Draw;
using iText.Layout.Borders;
using CommitteePayroll.Data;
using Microsoft.Office.Interop.Outlook;

namespace CommitteePayroll.Controllers
{

    public class HomeController : Controller
    {
#if DEBUG
        string connection = "Data Source = smg-sql01; Initial Catalog = CommitteePayroll; Persist Security Info=True; User ID = AppUser; Password=SoMm1t!@";
#else
    string connection = "Data Source = smg-sql01; Initial Catalog = CommitteePayroll; Persist Security Info=True; User ID = AppUser; Password=SoMm1t!@";

#endif

        FileGeneration fg = new FileGeneration();
        SqlLogic sqlLogic = new SqlLogic();


        public ActionResult Index()
        {

            if (Request.Params["Qrt.QRT"] != null)
            {
                bool isThere;
                
                Quarter quarter = new Quarter();
                quarter.QRT = Request.Params["Qrt.QRT"].ToString();
               isThere = sqlLogic.getActiveQuarter(quarter.QRT, connection);

                if(isThere == false)
                {
                    sqlLogic.insertQuarter(quarter.QRT, connection);
                    TempData["Insert"] = "Inserted";
                }
                else
                {
                    TempData["Already"] = "Already Exists";
                }

                

            }

            if (TempData["End"] != null)
            {
                Quarter quarter = new Quarter();
                quarter.QRT = TempData["End"].ToString();

                sqlLogic.closeQuarter(quarter.QRT, connection);

                TempData["Closed"] = "Quarter Closed";

            }

            if (TempData["Non-Exist"] != null)
            {
                TempData["NoQuarter"] = "No Quarter";
            }

            if (TempData["File"] != null)
            {
                TempData["FileCreated"] = "File Created";
            }

                return View();
        }

        public ActionResult TimeInput()
        {
            CommitteePayrollVM CommitteePayrollVM = new CommitteePayrollVM();

            CommitteePayrollVM.committees = sqlLogic.GetCommittees(connection);
            CommitteePayrollVM.providers = sqlLogic.GetProviders(connection);

            return View(CommitteePayrollVM);
        }

        public ActionResult AddNewCommittee()
        {

            if (Request.Params["Name"] != null)
            {
                Committee committee = new Committee();
                committee.Name = Request.Params["Name"];

                sqlLogic.insertNewCommittee(committee, connection);


                TempData["Added"] = "added";
            }


            return View();
        }

        public ActionResult AddNewProvider()
        {

            if (Request.Params["ProviderName"] != null)
            {
                Provider provider = new Provider();
                provider.ProviderName = Request.Params["ProviderName"];
                provider.Position = (pos)Enum.Parse(typeof(pos), Request.Params["Position"].ToString());
                provider.SMG_HR_ID = Request.Params["SMG_HR_ID"];
                provider.HireDate = Convert.ToDateTime(Request.Params["HireDate"]);
                provider.EmailAddress = Request.Params["EmailAddress"];

                sqlLogic.insertProvider(provider, connection);

                TempData["added"] = "added";

            }


                return View();
        }

        public ActionResult AddNewTime()
        {

            if (Request.Form["Id"] != null)
            {
                TimeEntry timeEntry = new TimeEntry();
                timeEntry.Id = Convert.ToInt32(Request.Form["Id"]);
                timeEntry.Provider = Request.Params["Provider"].ToString();
                timeEntry.Committee = Request.Params["committees"].ToString();
                timeEntry.Status = (stat)Enum.Parse(typeof(stat), Request.Params["Status"]);

                string temp = Request.Params["pe"].ToString();
                if(temp != "")
                {
                    timeEntry.provider_Employee = (pe)Enum.Parse(typeof(pe), Request.Params["pe"]);
                }
                
                timeEntry.SMG_HR_ID = Request.Params["SMG_HR_ID"].ToString();
                timeEntry.TimeIn = Request.Params["TimeIn"].ToString();
                timeEntry.TimeOut = Request.Params["TimeOut"].ToString();
                timeEntry.AdditionPay = Request.Params["AdditionalPay"].ToString();

                timeEntry.TotalTime = sqlLogic.getTimeInMinutes(timeEntry, connection);
                timeEntry.TimeInHours = sqlLogic.getTimeInHours(timeEntry, connection);

                timeEntry.TotalTime = Request.Params["TotalTime"].ToString();
               
                timeEntry.TypeOfPay = (type)Enum.Parse(typeof(type), Request.Params["TypeOfPay"]);
                timeEntry.DateAdded = Convert.ToDateTime(Request.Params["DateAdded"]);
                timeEntry.Quarter = Request.Params["Quarter"].ToString();

                if (timeEntry.Status.ToString() == "C")
                {
                    timeEntry.Rate = 200;
                }
                else
                {
                    timeEntry.Rate = 175;
                }

                sqlLogic.UpdateData(timeEntry, connection);

            }
            else
            {
                if (Request.Params["providers"] != null)
                {
                    TimeEntry time = new TimeEntry();
                    Quarter qrt = new Quarter();
                    qrt = sqlLogic.getQuarter(connection);

                    time.Provider = Request.Params["providers"];
                    time.SMG_HR_ID = sqlLogic.selectSMGID(time, connection);
                    time.Committee = Request.Params["committees"];
                    time.Status = (stat)Enum.Parse(typeof(stat), Request.Params["timeEntry.Status"].ToString());
                    time.provider_Employee = (pe)Enum.Parse(typeof(pe), Request.Params["timeEntry.provider_Employee"].ToString());
                    time.TimeOut = Request.Params["timeEntry.TimeOut"];
                    time.TimeIn = Request.Params["timeEntry.TimeIn"];
                    time.AdditionPay = Request.Params["timeEntry.AdditionPay"];
                    time.TypeOfPay = (type)Enum.Parse(typeof(type), Request.Params["timeEntry.TypeOfPay"].ToString());
                    time.Quarter = qrt.QRT;
                    string temp = Request.Params["timeEntry.DateAdded"].ToString();
                    time.DateAdded = Convert.ToDateTime(temp);

                    if (time.AdditionPay == "")
                    {
                        time.AdditionPay = "0.0";
                    }

                    if (time.Status.ToString() == "C")
                    {
                        time.Rate = 200;
                    }
                    else
                    {
                        time.Rate = 175;
                    }


                    sqlLogic.insertData(time, connection);

                    TempData["Time"] = "timeadded";
                }
            }
            
            

            CommitteePayrollVM CommitteePayrollVM = new CommitteePayrollVM();

            CommitteePayrollVM.committees = sqlLogic.GetCommittees(connection);
            CommitteePayrollVM.providers = sqlLogic.GetProviders(connection);
            CommitteePayrollVM.Qrt = sqlLogic.getQuarter(connection);
            
            if(CommitteePayrollVM.Qrt.QRT == null)
            {
                TempData["Non-Exist"] = "Not there";
                return RedirectToAction("Index");
            }

            CommitteePayrollVM.timeEntries = sqlLogic.getQuarterEntries(CommitteePayrollVM, connection);

            for(int i = 0;i < CommitteePayrollVM.timeEntries.Count();i++)
            {

                CommitteePayrollVM.timeEntries[i] = sqlLogic.getTotalMinutes(CommitteePayrollVM, CommitteePayrollVM.timeEntries[i], connection);

            }



            return View(CommitteePayrollVM);
        }

        public ActionResult TotalInputs()
        {
            CommitteePayrollVM CommitteePayrollVM = new CommitteePayrollVM();
            CommitteePayrollVM.timeEntries = sqlLogic.getAllEntries(connection);


            return View(CommitteePayrollVM);
        }

        public ActionResult Finish()
        {
            TempData["End"] = Request.Params["Qrt.QRT"].ToString();


            return RedirectToAction("Index");
        }

        public ActionResult TimeSummary()
        {
            /**************   OLD CODE  *****************************/
            //CommitteePayrollVM committeePayrollVM = new CommitteePayrollVM();
            //committeePayrollVM.Qrt = sqlLogic.getQuarter(connection);
            //committeePayrollVM.timeEntries = sqlLogic.CallProvTotalHours(committeePayrollVM, connection);
            //committeePayrollVM.SumOfHours = 0;

            //sqlLogic.runExcel(committeePayrollVM);
            //TempData["File"] = "file";
            /**************   OLD CODE  *****************************/

            // Get Quarter class
            Quarter quart =
                sqlLogic.getQuarter(connection);


            const decimal chairmanPayRate = 200;
            const decimal memberPayRate = 175;

            spQuarterlyTotalsReportOutput
                mySpQuarterlyTotalsReportOutput =
                    sqlLogic.executeSpQuarterlyTotsReport
                    (
                        quart.QRT                                     //string inputQuarter
                        , chairmanPayRate                               //, decimal inputChairmanPayRate
                        , memberPayRate                                //, decimal inputMemberPayRate
                        , connection                                         //, string inputConnectionString)
                    );

            if (mySpQuarterlyTotalsReportOutput.IsOk == true)
            {
                sqlLogic.createQuarterlySummaryReportExcel(mySpQuarterlyTotalsReportOutput.spQuarterlyTotalsReportOutputColumnsList);
                TempData["File"] = "file";
            }
            return RedirectToAction("Index");
        }

        public ActionResult QuarterlyPayStubs()
        {
            if (TempData["File"] != null)
            {
                TempData["Open"] = "open";
            }

            if (TempData["INDV"] != null)
            {
                TempData["Indv"] = "open";
            }



            return View ();
        }

        public ActionResult AllProviderList()
        {

            fg.AllProviderStubs();

            TempData["File"] = "Open";
            return RedirectToAction("QuarterlyPayStubs");
        }

        public ActionResult IndividualPayStubs()
        {
            CommitteePayrollVM committeePayrollVM = new CommitteePayrollVM();
            committeePayrollVM.Qrt = sqlLogic.getQuarter(connection);
            committeePayrollVM.timeEntries = sqlLogic.CallProvTotalHours(committeePayrollVM, connection);
            committeePayrollVM.SumOfHours = 0;

            for (int i = 0; i < committeePayrollVM.timeEntries.Count(); i++)
            {
                
                    if (committeePayrollVM.timeEntries[i].Status.ToString() == "C")
                    {
                        committeePayrollVM.timeEntries[i].Rate = 200;
                    }
                    else
                    {
                        committeePayrollVM.timeEntries[i].Rate = 175;
                    }
                
            }

           
            List<string> list = new List<string>();


            for (int i = 0; i < committeePayrollVM.timeEntries.Count(); i++)
            {
                bool found = false;
                if (list.Count <= 0)
                {
                    committeePayrollVM.QuarterEntries = sqlLogic.getQuarterEntriesByProvider(committeePayrollVM, committeePayrollVM.timeEntries[i], connection);
                    committeePayrollVM.yearEntries = sqlLogic.getYearEntriesByProvider(committeePayrollVM, committeePayrollVM.timeEntries[i], connection);
                    string prov = committeePayrollVM.timeEntries[i].Provider;
                    string committee = committeePayrollVM.timeEntries[i].Committee;
                    fg.RunIndividualReport(committeePayrollVM, prov, committee);

                    list.Add(committeePayrollVM.timeEntries[i].Provider + committeePayrollVM.timeEntries[i].Committee);
                }
                else
                {
                    for(int j = 0; j < list.Count();j++)
                    {
                        if (committeePayrollVM.timeEntries[i].Provider + committeePayrollVM.timeEntries[i].Committee == list[j])
                        {
                            found = true;
                            break;
                        }
                    }

                    if(!found)
                    {
                        committeePayrollVM.QuarterEntries = sqlLogic.getQuarterEntriesByProvider(committeePayrollVM, committeePayrollVM.timeEntries[i], connection);
                        committeePayrollVM.yearEntries = sqlLogic.getYearEntriesByProvider(committeePayrollVM, committeePayrollVM.timeEntries[i], connection);
                        string prov = committeePayrollVM.timeEntries[i].Provider;
                        string committee = committeePayrollVM.timeEntries[i].Committee;
                        fg.RunIndividualReport(committeePayrollVM, prov, committee);

                        list.Add(committeePayrollVM.timeEntries[i].Provider + committeePayrollVM.timeEntries[i].Committee);
                    }
                    
                }
            }

            

            TempData["INDV"] = "indv";
            return RedirectToAction("QuarterlyPayStubs");
        }


        public ActionResult EmailReport()
        {
            CommitteePayrollVM cm = new CommitteePayrollVM();
            cm.Qrt = sqlLogic.getQuarter(connection);

            
            cm.email = sqlLogic.getEmailList(cm, connection);

            return View(cm);
        }

        public ActionResult ProofingQuery()
        {
            CommitteePayrollVM c = new CommitteePayrollVM();
            c.Qrt = sqlLogic.getQuarter(connection);
            c.timeEntries = sqlLogic.getQuarterEntries(c, connection);

           for(int i = 0; i <c.timeEntries.Count();i++)
            {
                DateTime D = Convert.ToDateTime(c.timeEntries[i].TimeIn);
                c.timeEntries[i].TimeIn = D.ToShortTimeString();

                D = Convert.ToDateTime(c.timeEntries[i].TimeOut);
                c.timeEntries[i].TimeOut = D.ToShortTimeString();

            }
            


            return View(c);
        }


    }
}