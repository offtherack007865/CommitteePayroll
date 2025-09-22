using System;
using System.IO;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using Spire.Xls;
using System.Data.SqlClient;
using CommitteePayroll.Logic;
using CommitteePayroll.Models;
using System.Security.Principal;
using System.Drawing;
using Spire.Xls.Core;
using iText;
using iText.Kernel.Pdf;
using iText.Layout.Element;
using iText.Layout.Properties;
using iText.Layout;
using iText.Kernel.Pdf.Canvas.Draw;
using iText.Layout.Borders;
using iText.Kernel.Geom;
using iText.Kernel.Pdf.Canvas.Parser.Listener;
using static System.Net.Mime.MediaTypeNames;
using System.Net.Mail;
using System.Net;
using iText.StyledXmlParser.Css.Media;
using CommitteePayroll.Logic;
using System.Windows.Controls;
using CallEmailWebApiFromDotNetFramework4;
using CallEmailWebApiFromDotNetFramework4.CallFrom4Dot8;
using CallEmailWebApiFromDotNetFramework4.Data;

namespace CommitteePayroll.Data
{


    
    public class FileGeneration
    {
#if DEBUG
        string connection = "Data Source = smg-sql01; Initial Catalog = CommitteePayroll; Persist Security Info=True; User ID = AppUser; Password=SoMm1t!@";
#else
        string connection = "Data Source = smg-sql01; Initial Catalog = CommitteePayroll; Persist Security Info=True; User ID = AppUser; Password=SoMm1t!@";

#endif
        SqlLogic sqlLogic = new SqlLogic();

        public void AllProviderStubs()
        {
            CommitteePayrollVM committeePayrollVM = new CommitteePayrollVM();
            committeePayrollVM.Qrt = sqlLogic.getQuarter(connection);
            committeePayrollVM.timeEntries = sqlLogic.CallProvTotalHours(committeePayrollVM, connection);
            committeePayrollVM.SumOfHours = 0;

            for (int i = 0; i < committeePayrollVM.timeEntries.Count(); i++)
            {
                if (committeePayrollVM.timeEntries[i].Rate == 0)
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


            }

            FileInfo file = new FileInfo($@"\\ps-nas\BackUpToDisk\development\CommitteePayroll\AllPaystubsReport.pdf");
            file.Directory.Create();
            PdfWriter writer = new PdfWriter($@"\\ps-nas\BackUpToDisk\development\CommitteePayroll\AllPaystubsReport.pdf");
            PdfDocument pdf = new PdfDocument(writer);
            Document document = new Document(pdf);
            List<string> temp = new List<string>();
            bool same = false;
            double gross = 0;
            for (int i = 0; i < committeePayrollVM.timeEntries.Count(); i++)
            {
                committeePayrollVM.QuarterEntries = sqlLogic.getQuarterEntriesByProvider(committeePayrollVM, committeePayrollVM.timeEntries[i], connection);
                committeePayrollVM.yearEntries = sqlLogic.getYearEntriesByProvider(committeePayrollVM, committeePayrollVM.timeEntries[i], connection);
                if (temp.Count == 0)
                {

                    Paragraph header = new Paragraph(committeePayrollVM.timeEntries[i].Provider);
                    header.Add(new Tab());
                    header.AddTabStops(new TabStop(1000, TabAlignment.RIGHT));
                    header.Add("YTD " + committeePayrollVM.Qrt.QRT + " Report").SetBold().SetFontSize(20);
                    document.Add(header);

                    header = new Paragraph(committeePayrollVM.timeEntries[i].Committee).SetBold()
           .SetTextAlignment(TextAlignment.CENTER)
           .SetFontSize(20);
                    document.Add(header);
                    header = new Paragraph("Effective Physician Leadership is Vital to Our Growth and Viability.")
            .SetTextAlignment(TextAlignment.RIGHT)
            .SetFontSize(10);

                    document.Add(header);
                    LineSeparator ls = new LineSeparator(new SolidLine());
                    document.Add(ls);


                    Paragraph quarterHours = new Paragraph("Quarterly Attendance by Month").SetBold();
                    document.Add(quarterHours);

                    document.Add(ls);


                    committeePayrollVM.SumOfHours = 0;


                    Table T = new Table(7);
                    T.SetWidth((UnitValue.CreatePercentValue(100)));
                    T.AddHeaderCell("Month");
                    T.AddHeaderCell("Date");
                    T.AddHeaderCell("Time in");
                    T.AddHeaderCell("Time Out");
                    T.AddHeaderCell("Hours Worked");
                    T.AddHeaderCell("Additional Hours");
                    T.AddHeaderCell("Total Hours");
                    for (int j = 0; j < committeePayrollVM.QuarterEntries.Count(); j++)
                    {
                        if (committeePayrollVM.QuarterEntries[j].Committee == committeePayrollVM.timeEntries[i].Committee)
                        {
                            if (committeePayrollVM.QuarterEntries[j].TimeIn == committeePayrollVM.QuarterEntries[j].TimeOut)
                            {
                                T.AddCell(committeePayrollVM.QuarterEntries[j].DateAdded.ToString("MMMM"));
                                T.AddCell(committeePayrollVM.QuarterEntries[j].DateAdded.ToString("MM-dd-yyyy"));
                                T.AddCell("");
                                T.AddCell("");
                                T.AddCell((Convert.ToDouble(committeePayrollVM.QuarterEntries[j].TotalTime) / 60).ToString("#0.00"));
                                T.AddCell(Convert.ToDouble(committeePayrollVM.QuarterEntries[j].AdditionPay).ToString("#0.00"));
                                double test = Convert.ToDouble(committeePayrollVM.QuarterEntries[j].TimeInHours);
                                T.AddCell(test.ToString("#0.00"));


                            }
                            else
                            {
                                T.AddCell(committeePayrollVM.QuarterEntries[j].DateAdded.ToString("MMMM"));
                                T.AddCell(committeePayrollVM.QuarterEntries[j].DateAdded.ToString("MM-dd-yyyy"));
                                T.AddCell(committeePayrollVM.QuarterEntries[j].TimeIn);
                                T.AddCell(committeePayrollVM.QuarterEntries[j].TimeOut);
                                T.AddCell((Convert.ToDouble(committeePayrollVM.QuarterEntries[j].TotalTime) / 60).ToString("#0.00"));
                                T.AddCell(Convert.ToDouble(committeePayrollVM.QuarterEntries[j].AdditionPay).ToString("#0.00"));
                                double test = Convert.ToDouble(committeePayrollVM.QuarterEntries[j].TimeInHours);
                                T.AddCell(test.ToString("#0.00"));
                            }



                            committeePayrollVM.SumOfHours = committeePayrollVM.SumOfHours + Convert.ToDouble(committeePayrollVM.QuarterEntries[j].TimeInHours);

                        }

                    }
                    document.Add(T);
                    document.Add(ls);
                    quarterHours = new Paragraph("Quarterly Total Hours: " + committeePayrollVM.SumOfHours.ToString("#.#0")).SetTextAlignment(TextAlignment.RIGHT).SetBold();
                    document.Add(quarterHours);
                    document.Add(ls);


                    quarterHours = new Paragraph("Quarterly Payments by Month").SetBold();
                    document.Add(quarterHours);
                    gross = 0;
                    document.Add(ls);


                    Table Table = new Table(5);
                    Table.SetWidth((UnitValue.CreatePercentValue(100)));
                    Table.AddHeaderCell("Month");
                    Table.AddHeaderCell("Date");
                    Table.AddHeaderCell("Total Hours");
                    Table.AddHeaderCell("Rate");
                    Table.AddHeaderCell("Total Pay");


                    for (int j = 0; j < committeePayrollVM.QuarterEntries.Count(); j++)
                    {
                        if (committeePayrollVM.QuarterEntries[j].Committee == committeePayrollVM.timeEntries[i].Committee)
                        {

                            if (committeePayrollVM.QuarterEntries[j].Status.ToString() == "C")
                            {
                                committeePayrollVM.QuarterEntries[j].Rate = 200;
                            }
                            else
                            {
                                committeePayrollVM.QuarterEntries[j].Rate = 175;
                            }


                            Table.AddCell(committeePayrollVM.QuarterEntries[j].DateAdded.ToString("MMMM"));
                            Table.AddCell(committeePayrollVM.QuarterEntries[j].DateAdded.ToString("MM-dd-yyyy"));
                            double letsSee = Convert.ToDouble(committeePayrollVM.QuarterEntries[j].TimeInHours);
                            Table.AddCell(letsSee.ToString("#0.00"));
                            Table.AddCell("$" + committeePayrollVM.QuarterEntries[j].Rate.ToString("##.00"));
                            Table.AddCell("$" + (committeePayrollVM.QuarterEntries[j].Rate * Convert.ToDouble(committeePayrollVM.QuarterEntries[j].TimeInHours)).ToString("#,###.#0"));


                            gross = gross + (committeePayrollVM.QuarterEntries[j].Rate * Convert.ToDouble(committeePayrollVM.QuarterEntries[j].TimeInHours));


                        }



                    }
                    document.Add(Table);
                    document.Add(ls);
                    quarterHours = new Paragraph("Quarterly Total Payments: " + "$" + gross.ToString("#,###.00")).SetTextAlignment(TextAlignment.RIGHT).SetBold();
                    document.Add(quarterHours);

                    List<TimeEntry> q1 = new List<TimeEntry>();
                    List<TimeEntry> q2 = new List<TimeEntry>();
                    List<TimeEntry> q3 = new List<TimeEntry>();
                    List<TimeEntry> q4 = new List<TimeEntry>();
                    List<TimeEntry> preProgram = new List<TimeEntry>();

                    string year = committeePayrollVM.Qrt.QRT.Substring(3, 4);

                    for (int j = 0; j < committeePayrollVM.yearEntries.Count(); j++)
                    {
                        if (committeePayrollVM.yearEntries[j].Status.ToString() == "C")
                        {
                            committeePayrollVM.yearEntries[j].Rate = 200;
                        }
                        else
                        {
                            committeePayrollVM.yearEntries[j].Rate = 175;
                        }
                        if (committeePayrollVM.yearEntries[j].Committee == committeePayrollVM.timeEntries[i].Committee)
                        {
                            if (committeePayrollVM.yearEntries[j].Quarter == "Q1 " + year)
                            {
                                q1.Add(committeePayrollVM.yearEntries[j]);
                            }
                            else if (committeePayrollVM.yearEntries[j].Quarter == "Q2 " + year)
                            {
                                q2.Add(committeePayrollVM.yearEntries[j]);
                            }
                            else if (committeePayrollVM.yearEntries[j].Quarter == "Q3 " + year)
                            {
                                q3.Add(committeePayrollVM.yearEntries[j]);
                            }
                            else if (committeePayrollVM.yearEntries[j].Quarter == "Q4 " + year)
                            {
                                q4.Add(committeePayrollVM.yearEntries[j]);
                            }
                            else
                            {
                                preProgram.Add(committeePayrollVM.yearEntries[j]);
                            }
                        }

                    }

                    document.Add(ls);


                    quarterHours = new Paragraph("Year To Date Payments by Quarter").SetBold();
                    document.Add(quarterHours);

                    document.Add(ls);

                    Table yearTable = new Table(4);
                    yearTable.SetWidth((UnitValue.CreatePercentValue(100)));
                    yearTable.AddHeaderCell("Quarter");
                    yearTable.AddHeaderCell("Total Hours");
                    yearTable.AddHeaderCell("Rate Per Hour");
                    yearTable.AddHeaderCell("Total Payments");
                    double quarter1hours = 0;
                    double quarter2hours = 0;
                    double quarter3hours = 0;
                    double quarter4hours = 0;
                    double quarter1TotalPay = 0;
                    double quarter2TotalPay = 0;
                    double quarter3TotalPay = 0;
                    double quarter4TotalPay = 0;
                    double yearTotalPayments = 0;

                    double tempRate = 0;
                    double yearTotalSum = 0;
                    double yearTotalHours = 0;

                    if (q1.Count() > 0)
                    {

                        for (int j = 0; j < q1.Count(); j++)
                        {
                            quarter1hours = quarter1hours + Convert.ToDouble(q1[j].TimeInHours);
                            quarter1TotalPay = quarter1TotalPay + (q1[j].Rate * Convert.ToDouble(q1[j].TimeInHours));
                            tempRate = q1[j].Rate;

                        }

                        yearTable.AddCell("Q1 " + year);
                        yearTable.AddCell(quarter1hours.ToString("##.00"));
                        yearTable.AddCell("$" + tempRate.ToString("##.00"));
                        yearTable.AddCell("$" + quarter1TotalPay.ToString("#,###.00"));
                    }



                    if (q2.Count() > 0)
                    {


                        for (int j = 0; j < q2.Count(); j++)
                        {
                            quarter2hours = quarter2hours + Convert.ToDouble(q2[j].TimeInHours);
                            quarter2TotalPay = quarter2TotalPay + (q2[j].Rate * Convert.ToDouble(q2[j].TimeInHours));
                            tempRate = q2[j].Rate;
                        }

                        yearTable.AddCell("Q2 " + year);
                        yearTable.AddCell(quarter2hours.ToString("##.00"));
                        yearTable.AddCell("$" + tempRate.ToString("##.00"));
                        yearTable.AddCell("$" + quarter2TotalPay.ToString("#,###.00"));
                    }


                    if (q3.Count() > 0)
                    {



                        for (int j = 0; j < q3.Count(); j++)
                        {
                            quarter3hours = quarter3hours + Convert.ToDouble(q3[j].TimeInHours);
                            quarter3TotalPay = quarter3TotalPay + (q3[j].Rate * Convert.ToDouble(q3[j].TimeInHours));
                            tempRate = q3[j].Rate;

                        }

                        yearTable.AddCell("Q3 " + year);
                        yearTable.AddCell(quarter3hours.ToString("##.00"));
                        yearTable.AddCell("$" + tempRate.ToString("##.00"));
                        yearTable.AddCell("$" + quarter3TotalPay.ToString("#,###.00"));

                    }

                    if (q4.Count() > 0)
                    {


                        for (int j = 0; j < q4.Count(); j++)
                        {
                            quarter4hours = quarter4hours + Convert.ToDouble(q4[j].TimeInHours);
                            quarter4TotalPay = quarter4TotalPay + (q4[j].Rate * Convert.ToDouble(q4[j].TimeInHours));
                            tempRate = q4[j].Rate;
                        }



                        yearTable.AddCell("Q4 " + year);
                        yearTable.AddCell(quarter4hours.ToString("##.00"));
                        yearTable.AddCell("$" + tempRate.ToString("##.00"));
                        yearTable.AddCell("$" + quarter4TotalPay.ToString("#,###.00"));
                    }
                    document.Add(yearTable);
                    yearTotalHours = quarter1hours + quarter2hours + quarter3hours + quarter4hours;
                    yearTotalPayments = quarter1TotalPay + quarter2TotalPay + quarter3TotalPay + quarter4TotalPay;


                    document.Add(ls);
                    quarterHours = new Paragraph("YTD Totals:" + "          " + yearTotalHours.ToString("##.00"));
                    quarterHours.Add(new Tab());
                    quarterHours.AddTabStops(new TabStop(1000, TabAlignment.RIGHT));
                    quarterHours.Add("YTD Payment Totals: " + "$" + yearTotalPayments.ToString("#,###.00")).SetBold();
                    document.Add(quarterHours);


                    document.Add(ls);

                    quarterHours = new Paragraph("Thank You for Your Continued Dedication to the Success of Summit Medical Group!").SetBold().SetFixedPosition(50, 15, 500);


                    document.Add(quarterHours);
                    document.Add(new AreaBreak());

                    temp.Add(committeePayrollVM.timeEntries[i].Provider + " " + committeePayrollVM.timeEntries[i].Committee);


                    same = true;
                }
                else
                {
                    for (int j = 0; j < temp.Count; j++)
                    {

                        if (committeePayrollVM.timeEntries[i].Provider + " " + committeePayrollVM.timeEntries[i].Committee == temp[j])
                        {
                            same = true;
                            break;
                            
                        }
                        else
                        {
                            same = false;
                        }

                    }

                }

                if (same == false)
                {
                    Paragraph header = new Paragraph(committeePayrollVM.timeEntries[i].Provider);
                    header.Add(new Tab());
                    header.AddTabStops(new TabStop(1000, TabAlignment.RIGHT));
                    header.Add("YTD " + committeePayrollVM.Qrt.QRT + " Report").SetBold().SetFontSize(20);
                    document.Add(header);

                    header = new Paragraph(committeePayrollVM.timeEntries[i].Committee).SetBold()
           .SetTextAlignment(TextAlignment.CENTER)
           .SetFontSize(20);
                    document.Add(header);
                    header = new Paragraph("Effective Physician Leadership is Vital to Our Growth and Viability.")
            .SetTextAlignment(TextAlignment.RIGHT)
            .SetFontSize(10);

                    document.Add(header);
                    LineSeparator ls = new LineSeparator(new SolidLine());
                    document.Add(ls);


                    Paragraph quarterHours = new Paragraph("Quarterly Attendance by Month").SetBold();
                    document.Add(quarterHours);

                    document.Add(ls);


                    committeePayrollVM.SumOfHours = 0;


                    Table T = new Table(7);
                    T.SetWidth((UnitValue.CreatePercentValue(100)));
                    T.AddHeaderCell("Month");
                    T.AddHeaderCell("Date");
                    T.AddHeaderCell("Time in");
                    T.AddHeaderCell("Time Out");
                    T.AddHeaderCell("Hours Worked");
                    T.AddHeaderCell("Additional Hours");
                    T.AddHeaderCell("Total Hours");
                    for (int j = 0; j < committeePayrollVM.QuarterEntries.Count(); j++)
                    {
                        if (committeePayrollVM.QuarterEntries[j].Committee == committeePayrollVM.timeEntries[i].Committee)
                        {
                            if (committeePayrollVM.QuarterEntries[j].TimeIn == committeePayrollVM.QuarterEntries[j].TimeOut)
                            {
                                T.AddCell(committeePayrollVM.QuarterEntries[j].DateAdded.ToString("MMMM"));
                                T.AddCell(committeePayrollVM.QuarterEntries[j].DateAdded.ToString("MM-dd-yyyy"));
                                T.AddCell("");
                                T.AddCell("");
                                T.AddCell((Convert.ToDouble(committeePayrollVM.QuarterEntries[j].TotalTime) / 60).ToString("#0.00"));
                                T.AddCell(Convert.ToDouble(committeePayrollVM.QuarterEntries[j].AdditionPay).ToString("#0.00"));
                                double test = Convert.ToDouble(committeePayrollVM.QuarterEntries[j].TimeInHours);
                                T.AddCell(test.ToString("#0.00"));


                            }
                            else
                            {
                                T.AddCell(committeePayrollVM.QuarterEntries[j].DateAdded.ToString("MMMM"));
                                T.AddCell(committeePayrollVM.QuarterEntries[j].DateAdded.ToString("MM-dd-yyyy"));
                                T.AddCell(committeePayrollVM.QuarterEntries[j].TimeIn);
                                T.AddCell(committeePayrollVM.QuarterEntries[j].TimeOut);
                                T.AddCell((Convert.ToDouble(committeePayrollVM.QuarterEntries[j].TotalTime) / 60).ToString("#0.00"));
                                T.AddCell(Convert.ToDouble(committeePayrollVM.QuarterEntries[j].AdditionPay).ToString("#0.00"));
                                double test = Convert.ToDouble(committeePayrollVM.QuarterEntries[j].TimeInHours);
                                T.AddCell(test.ToString("#0.00"));
                            }



                            committeePayrollVM.SumOfHours = committeePayrollVM.SumOfHours + Convert.ToDouble(committeePayrollVM.QuarterEntries[j].TimeInHours);

                        }

                    }
                    document.Add(T);
                    document.Add(ls);
                    quarterHours = new Paragraph("Quarterly Total Hours: " + committeePayrollVM.SumOfHours.ToString("#.#0")).SetTextAlignment(TextAlignment.RIGHT).SetBold();
                    document.Add(quarterHours);
                    document.Add(ls);


                    quarterHours = new Paragraph("Quarterly Payments by Month").SetBold();
                    document.Add(quarterHours);
                    gross = 0;
                    document.Add(ls);


                    Table Table = new Table(5);
                    Table.SetWidth((UnitValue.CreatePercentValue(100)));
                    Table.AddHeaderCell("Month");
                    Table.AddHeaderCell("Date");
                    Table.AddHeaderCell("Total Hours");
                    Table.AddHeaderCell("Rate");
                    Table.AddHeaderCell("Total Pay");


                    for (int j = 0; j < committeePayrollVM.QuarterEntries.Count(); j++)
                    {
                        if (committeePayrollVM.QuarterEntries[j].Committee == committeePayrollVM.timeEntries[i].Committee)
                        {

                            if (committeePayrollVM.QuarterEntries[j].Status.ToString() == "C")
                            {
                                committeePayrollVM.QuarterEntries[j].Rate = 200;
                            }
                            else
                            {
                                committeePayrollVM.QuarterEntries[j].Rate = 175;
                            }


                            Table.AddCell(committeePayrollVM.QuarterEntries[j].DateAdded.ToString("MMMM"));
                            Table.AddCell(committeePayrollVM.QuarterEntries[j].DateAdded.ToString("MM-dd-yyyy"));
                            double letsSee = Convert.ToDouble(committeePayrollVM.QuarterEntries[j].TimeInHours);
                            Table.AddCell(letsSee.ToString("#0.00"));
                            Table.AddCell("$" + committeePayrollVM.QuarterEntries[j].Rate.ToString("##.00"));
                            Table.AddCell("$" + (committeePayrollVM.QuarterEntries[j].Rate * Convert.ToDouble(committeePayrollVM.QuarterEntries[j].TimeInHours)).ToString("#,###.#0"));


                            gross = gross + (committeePayrollVM.QuarterEntries[j].Rate * Convert.ToDouble(committeePayrollVM.QuarterEntries[j].TimeInHours));


                        }



                    }
                    document.Add(Table);
                    document.Add(ls);
                    quarterHours = new Paragraph("Quarterly Total Payments: " + "$" + gross.ToString("#,###.00")).SetTextAlignment(TextAlignment.RIGHT).SetBold();
                    document.Add(quarterHours);

                    List<TimeEntry> q1 = new List<TimeEntry>();
                    List<TimeEntry> q2 = new List<TimeEntry>();
                    List<TimeEntry> q3 = new List<TimeEntry>();
                    List<TimeEntry> q4 = new List<TimeEntry>();
                    List<TimeEntry> preProgram = new List<TimeEntry>();
                    
                    string year = committeePayrollVM.Qrt.QRT.Substring(3, 4);
                    
                    for (int j = 0; j < committeePayrollVM.yearEntries.Count(); j++)
                    {
                        if (committeePayrollVM.yearEntries[j].Status.ToString() == "C")
                        {
                            committeePayrollVM.yearEntries[j].Rate = 200;
                        }
                        else
                        {
                            committeePayrollVM.yearEntries[j].Rate = 175;
                        }
                        if (committeePayrollVM.yearEntries[j].Committee == committeePayrollVM.timeEntries[i].Committee)
                        {
                            if (committeePayrollVM.yearEntries[j].Quarter == "Q1 " + year)
                            {
                                q1.Add(committeePayrollVM.yearEntries[j]);
                            }
                            else if (committeePayrollVM.yearEntries[j].Quarter == "Q2 " + year)
                            {
                                q2.Add(committeePayrollVM.yearEntries[j]);
                            }
                            else if (committeePayrollVM.yearEntries[j].Quarter == "Q3 " + year)
                            {
                                q3.Add(committeePayrollVM.yearEntries[j]);
                            }
                            else if (committeePayrollVM.yearEntries[j].Quarter == "Q4 " + year)
                            {
                                q4.Add(committeePayrollVM.yearEntries[j]);
                            }
                            else
                            {
                                preProgram.Add(committeePayrollVM.yearEntries[j]);
                            }
                        }

                    }

                    document.Add(ls);


                    quarterHours = new Paragraph("Year To Date Payments by Quarter").SetBold();
                    document.Add(quarterHours);

                    document.Add(ls);

                    Table yearTable = new Table(4);
                    yearTable.SetWidth((UnitValue.CreatePercentValue(100)));
                    yearTable.AddHeaderCell("Quarter");
                    yearTable.AddHeaderCell("Total Hours");
                    yearTable.AddHeaderCell("Rate Per Hour");
                    yearTable.AddHeaderCell("Total Payments");
                    double quarter1hours = 0;
                    double quarter2hours = 0;
                    double quarter3hours = 0;
                    double quarter4hours = 0;
                    double quarter1TotalPay = 0;
                    double quarter2TotalPay = 0;
                    double quarter3TotalPay = 0;
                    double quarter4TotalPay = 0;
                    double yearTotalPayments = 0;

                    double tempRate = 0;
                    double yearTotalSum = 0;
                    double yearTotalHours = 0;

                    if (q1.Count() > 0)
                    {

                        for (int j = 0; j < q1.Count(); j++)
                        {
                            quarter1hours = quarter1hours + Convert.ToDouble(q1[j].TimeInHours);
                            quarter1TotalPay = quarter1TotalPay + (q1[j].Rate * Convert.ToDouble(q1[j].TimeInHours));
                            tempRate = q1[j].Rate;

                        }

                        yearTable.AddCell("Q1 " + year);
                        yearTable.AddCell(quarter1hours.ToString("##.00"));
                        yearTable.AddCell("$" + tempRate.ToString("##.00"));
                        yearTable.AddCell("$" + quarter1TotalPay.ToString("#,###.00"));
                    }



                    if (q2.Count() > 0)
                    {


                        for (int j = 0; j < q2.Count(); j++)
                        {
                            quarter2hours = quarter2hours + Convert.ToDouble(q2[j].TimeInHours);
                            quarter2TotalPay = quarter2TotalPay + (q2[j].Rate * Convert.ToDouble(q2[j].TimeInHours));
                            tempRate = q2[j].Rate;
                        }

                        yearTable.AddCell("Q2 " + year);
                        yearTable.AddCell(quarter2hours.ToString("##.00"));
                        yearTable.AddCell("$" + tempRate.ToString("##.00"));
                        yearTable.AddCell("$" + quarter2TotalPay.ToString("#,###.00"));
                    }


                    if (q3.Count() > 0)
                    {



                        for (int j = 0; j < q3.Count(); j++)
                        {
                            quarter3hours = quarter3hours + Convert.ToDouble(q3[j].TimeInHours);
                            quarter3TotalPay = quarter3TotalPay + (q3[j].Rate * Convert.ToDouble(q3[j].TimeInHours));
                            tempRate = q3[j].Rate;

                        }

                        yearTable.AddCell("Q3 " + year);
                        yearTable.AddCell(quarter3hours.ToString("##.00"));
                        yearTable.AddCell("$" + tempRate.ToString("##.00"));
                        yearTable.AddCell("$" + quarter3TotalPay.ToString("#,###.00"));

                    }

                    if (q4.Count() > 0)
                    {


                        for (int j = 0; j < q4.Count(); j++)
                        {
                            quarter4hours = quarter4hours + Convert.ToDouble(q4[j].TimeInHours);
                            quarter4TotalPay = quarter4TotalPay + (q4[j].Rate * Convert.ToDouble(q4[j].TimeInHours));
                            tempRate = q4[j].Rate;
                        }



                        yearTable.AddCell("Q4 " + year);
                        yearTable.AddCell(quarter4hours.ToString("##.00"));
                        yearTable.AddCell("$" + tempRate.ToString("##.00"));
                        yearTable.AddCell("$" + quarter4TotalPay.ToString("#,###.00"));
                    }
                    document.Add(yearTable);
                    yearTotalHours = quarter1hours + quarter2hours + quarter3hours + quarter4hours;
                    yearTotalPayments = quarter1TotalPay + quarter2TotalPay + quarter3TotalPay + quarter4TotalPay;


                    document.Add(ls);
                    quarterHours = new Paragraph("YTD Totals:" + "          " + yearTotalHours.ToString("##.00"));
                    quarterHours.Add(new Tab());
                    quarterHours.AddTabStops(new TabStop(1000, TabAlignment.RIGHT));
                    quarterHours.Add("YTD Payment Totals: " + "$" + yearTotalPayments.ToString("#,###.00")).SetBold();
                    document.Add(quarterHours);


                    document.Add(ls);

                    quarterHours = new Paragraph("Thank You for Your Continued Dedication to the Success of Summit Medical Group!").SetBold().SetFixedPosition(50, 15, 500);


                    document.Add(quarterHours);
                    document.Add(new AreaBreak());

                    temp.Add(committeePayrollVM.timeEntries[i].Provider + " " + committeePayrollVM.timeEntries[i].Committee);


                }

               

            }

             document.Close();


            System.Diagnostics.Process.Start($@"\\ps-nas\BackUpToDisk\development\CommitteePayroll\AllPaystubsReport.pdf");
        }



        public void RunIndividualReport(CommitteePayrollVM cm, string prov, string committee)
        {

            string providerNoSpace = prov.Replace(",","");
            providerNoSpace = providerNoSpace.Replace(" ","");
            providerNoSpace = providerNoSpace.Replace(".", "");
            string committeeNoSpace = committee.Replace(" ","");
            committeeNoSpace = committeeNoSpace.Replace("&", "");
            
            FileInfo file = new FileInfo($@"\\ps-nas\BackUpToDisk\development\CommitteePayroll\INDV-{providerNoSpace}-{committeeNoSpace}.pdf");
            file.Directory.Create();
            PdfWriter writer = new PdfWriter($@"\\ps-nas\BackUpToDisk\development\CommitteePayroll\INDV-{providerNoSpace}-{committeeNoSpace}.pdf");
            PdfDocument pdf = new PdfDocument(writer);
            Document document = new Document(pdf);
            double gross = 0;

            Paragraph header = new Paragraph(prov);
            header.Add(new Tab());
            header.AddTabStops(new TabStop(1000, TabAlignment.RIGHT));
            header.Add("YTD " + cm.Qrt.QRT + " Report").SetBold().SetFontSize(20);
            document.Add(header);

            header = new Paragraph(committee).SetBold()
   .SetTextAlignment(TextAlignment.CENTER)
   .SetFontSize(20);
            document.Add(header);
            header = new Paragraph("Effective Physician Leadership is Vital to Our Growth and Viability.")
    .SetTextAlignment(TextAlignment.RIGHT)
    .SetFontSize(10);

            document.Add(header);
            LineSeparator ls = new LineSeparator(new SolidLine());
            document.Add(ls);


            Paragraph quarterHours = new Paragraph("Quarterly Attendance by Month").SetBold();
            document.Add(quarterHours);

            document.Add(ls);


            cm.SumOfHours = 0;


            Table T = new Table(7);
            T.SetWidth((UnitValue.CreatePercentValue(100)));
            T.AddHeaderCell("Month");
            T.AddHeaderCell("Date");
            T.AddHeaderCell("Time in");
            T.AddHeaderCell("Time Out");
            T.AddHeaderCell("Hours Worked");
            T.AddHeaderCell("Additional Hours");
            T.AddHeaderCell("Total Hours");
            for (int j = 0; j < cm.QuarterEntries.Count(); j++)
            {
                if (cm.QuarterEntries[j].Committee == committee)
                {
                    if (cm.QuarterEntries[j].TimeIn == cm.QuarterEntries[j].TimeOut)
                    {
                        T.AddCell(cm.QuarterEntries[j].DateAdded.ToString("MMMM"));
                        T.AddCell(cm.QuarterEntries[j].DateAdded.ToString("MM-dd-yyyy"));
                        T.AddCell("");
                        T.AddCell("");
                        T.AddCell((Convert.ToDouble(cm.QuarterEntries[j].TotalTime) / 60).ToString("#0.00"));
                        T.AddCell(Convert.ToDouble(cm.QuarterEntries[j].AdditionPay).ToString("#0.00"));
                        double test = Convert.ToDouble(cm.QuarterEntries[j].TimeInHours);
                        T.AddCell(test.ToString("#0.00"));


                    }
                    else
                    {
                        T.AddCell(cm.QuarterEntries[j].DateAdded.ToString("MMMM"));
                        T.AddCell(cm.QuarterEntries[j].DateAdded.ToString("MM-dd-yyyy"));
                        T.AddCell(cm.QuarterEntries[j].TimeIn);
                        T.AddCell(cm.QuarterEntries[j].TimeOut);
                        T.AddCell((Convert.ToDouble(cm.QuarterEntries[j].TotalTime) / 60).ToString("#0.00"));
                        T.AddCell(Convert.ToDouble(cm.QuarterEntries[j].AdditionPay).ToString("#0.00"));
                        double test = Convert.ToDouble(cm.QuarterEntries[j].TimeInHours);
                        T.AddCell(test.ToString("#0.00"));
                    }



                    cm.SumOfHours = cm.SumOfHours + Convert.ToDouble(cm.QuarterEntries[j].TimeInHours);

                }

            }
            document.Add(T);
            document.Add(ls);
            quarterHours = new Paragraph("Quarterly Total Hours: " + cm.SumOfHours.ToString("#.#0")).SetTextAlignment(TextAlignment.RIGHT).SetBold();
            document.Add(quarterHours);
            document.Add(ls);


            quarterHours = new Paragraph("Quarterly Payments by Month").SetBold();
            document.Add(quarterHours);
            gross = 0;
            document.Add(ls);


            Table Table = new Table(5);
            Table.SetWidth((UnitValue.CreatePercentValue(100)));
            Table.AddHeaderCell("Month");
            Table.AddHeaderCell("Date");
            Table.AddHeaderCell("Total Hours");
            Table.AddHeaderCell("Rate");
            Table.AddHeaderCell("Total Pay");


            for (int j = 0; j < cm.QuarterEntries.Count(); j++)
            {
                if (cm.QuarterEntries[j].Committee == committee)
                {

                    if (cm.QuarterEntries[j].Status.ToString() == "C")
                    {
                        cm.QuarterEntries[j].Rate = 200;
                    }
                    else
                    {
                        cm.QuarterEntries[j].Rate = 175;
                    }


                    Table.AddCell(cm.QuarterEntries[j].DateAdded.ToString("MMMM"));
                    Table.AddCell(cm.QuarterEntries[j].DateAdded.ToString("MM-dd-yyyy"));
                    double letsSee = Convert.ToDouble(cm.QuarterEntries[j].TimeInHours);
                    Table.AddCell(letsSee.ToString("#0.00"));
                    Table.AddCell("$" + cm.QuarterEntries[j].Rate.ToString("##.00"));
                    Table.AddCell("$" + (cm.QuarterEntries[j].Rate * Convert.ToDouble(cm.QuarterEntries[j].TimeInHours)).ToString("#,###.#0"));


                    gross = gross + (cm.QuarterEntries[j].Rate * Convert.ToDouble(cm.QuarterEntries[j].TimeInHours));


                }



            }
            document.Add(Table);
            document.Add(ls);
            quarterHours = new Paragraph("Quarterly Total Payments: " + "$" + gross.ToString("#,###.00")).SetTextAlignment(TextAlignment.RIGHT).SetBold();
            document.Add(quarterHours);

            List<TimeEntry> q1 = new List<TimeEntry>();
            List<TimeEntry> q2 = new List<TimeEntry>();
            List<TimeEntry> q3 = new List<TimeEntry>();
            List<TimeEntry> q4 = new List<TimeEntry>();
            List<TimeEntry> preProgram = new List<TimeEntry>();

            string year = cm.Qrt.QRT.Substring(3, 4);

            for (int j = 0; j < cm.yearEntries.Count(); j++)
            {
                if (cm.yearEntries[j].Status.ToString() == "C")
                {
                    cm.yearEntries[j].Rate = 200;
                }
                else
                {
                    cm.yearEntries[j].Rate = 175;
                }
                if (cm.yearEntries[j].Committee == committee)
                {
                    if (cm.yearEntries[j].Quarter == "Q1 " + year)
                    {
                        q1.Add(cm.yearEntries[j]);
                    }
                    else if (cm.yearEntries[j].Quarter == "Q2 " + year)
                    {
                        q2.Add(cm.yearEntries[j]);
                    }
                    else if (cm.yearEntries[j].Quarter == "Q3 " + year)
                    {
                        q3.Add(cm.yearEntries[j]);
                    }
                    else if (cm.yearEntries[j].Quarter == "Q4 " + year)
                    {
                        q4.Add(cm.yearEntries[j]);
                    }
                    else
                    {
                        preProgram.Add(cm.yearEntries[j]);
                    }
                }

            }

            document.Add(ls);


            quarterHours = new Paragraph("Year To Date Payments by Quarter").SetBold();
            document.Add(quarterHours);

            document.Add(ls);

            Table yearTable = new Table(4);
            yearTable.SetWidth((UnitValue.CreatePercentValue(100)));
            yearTable.AddHeaderCell("Quarter");
            yearTable.AddHeaderCell("Total Hours");
            yearTable.AddHeaderCell("Rate Per Hour");
            yearTable.AddHeaderCell("Total Payments");
            double quarter1hours = 0;
            double quarter2hours = 0;
            double quarter3hours = 0;
            double quarter4hours = 0;
            double quarter1TotalPay = 0;
            double quarter2TotalPay = 0;
            double quarter3TotalPay = 0;
            double quarter4TotalPay = 0;
            double yearTotalPayments = 0;

            double tempRate = 0;
            double yearTotalSum = 0;
            double yearTotalHours = 0;

            if (q1.Count() > 0)
            {

                for (int j = 0; j < q1.Count(); j++)
                {
                    quarter1hours = quarter1hours + Convert.ToDouble(q1[j].TimeInHours);
                    quarter1TotalPay = quarter1TotalPay + (q1[j].Rate * Convert.ToDouble(q1[j].TimeInHours));
                    tempRate = q1[j].Rate;

                }

                yearTable.AddCell("Q1 " + year);
                yearTable.AddCell(quarter1hours.ToString("##.00"));
                yearTable.AddCell("$" + tempRate.ToString("##.00"));
                yearTable.AddCell("$" + quarter1TotalPay.ToString("#,###.00"));
            }



            if (q2.Count() > 0)
            {


                for (int j = 0; j < q2.Count(); j++)
                {
                    quarter2hours = quarter2hours + Convert.ToDouble(q2[j].TimeInHours);
                    quarter2TotalPay = quarter2TotalPay + (q2[j].Rate * Convert.ToDouble(q2[j].TimeInHours));
                    tempRate = q2[j].Rate;
                }

                yearTable.AddCell("Q2 " + year);
                yearTable.AddCell(quarter2hours.ToString("##.00"));
                yearTable.AddCell("$" + tempRate.ToString("##.00"));
                yearTable.AddCell("$" + quarter2TotalPay.ToString("#,###.00"));
            }


            if (q3.Count() > 0)
            {



                for (int j = 0; j < q3.Count(); j++)
                {
                    quarter3hours = quarter3hours + Convert.ToDouble(q3[j].TimeInHours);
                    quarter3TotalPay = quarter3TotalPay + (q3[j].Rate * Convert.ToDouble(q3[j].TimeInHours));
                    tempRate = q3[j].Rate;

                }

                yearTable.AddCell("Q3 " + year);
                yearTable.AddCell(quarter3hours.ToString("##.00"));
                yearTable.AddCell("$" + tempRate.ToString("##.00"));
                yearTable.AddCell("$" + quarter3TotalPay.ToString("#,###.00"));

            }

            if (q4.Count() > 0)
            {


                for (int j = 0; j < q4.Count(); j++)
                {
                    quarter4hours = quarter4hours + Convert.ToDouble(q4[j].TimeInHours);
                    quarter4TotalPay = quarter4TotalPay + (q4[j].Rate * Convert.ToDouble(q4[j].TimeInHours));
                    tempRate = q4[j].Rate;
                }



                yearTable.AddCell("Q4 " + year);
                yearTable.AddCell(quarter4hours.ToString("##.00"));
                yearTable.AddCell("$" + tempRate.ToString("##.00"));
                yearTable.AddCell("$" + quarter4TotalPay.ToString("#,###.00"));
            }
            document.Add(yearTable);
            yearTotalHours = quarter1hours + quarter2hours + quarter3hours + quarter4hours;
            yearTotalPayments = quarter1TotalPay + quarter2TotalPay + quarter3TotalPay + quarter4TotalPay;


            document.Add(ls);
            quarterHours = new Paragraph("YTD Totals:" + "          " + yearTotalHours.ToString("##.00"));
            quarterHours.Add(new Tab());
            quarterHours.AddTabStops(new TabStop(1000, TabAlignment.RIGHT));
            quarterHours.Add("YTD Payment Totals: " + "$" + yearTotalPayments.ToString("#,###.00")).SetBold();
            document.Add(quarterHours);


            document.Add(ls);

            quarterHours = new Paragraph("Thank You for Your Continued Dedication to the Success of Summit Medical Group!").SetBold().SetFixedPosition(50, 15, 500);


            document.Add(quarterHours);




            document.Close();

            Provider emailList = sqlLogic.getProviderEmail(connection, cm.QuarterEntries[0].SMG_HR_ID);

            string mySubject = @$"Level 4: Attendance Report for {committee} - {cm.Qrt.QRT}";
            List<string> myBodyLineList = new List<string>();
            myBodyLineList.Add("<br>");

            myBodyLineList.Add($"Dear Physician,");
            myBodyLineList.Add("<br>");
            myBodyLineList.Add($"Please find attached the Quarterly Committee Attendance Report for the {committee}.");
            myBodyLineList.Add("<br>");
            myBodyLineList.Add("Karen Orange, (865) 584 - 4747");


            List<string> myEmailAddressList = new List<string>();
            myEmailAddressList.Add(@$"{emailList.EmailAddress}");
            myEmailAddressList.Add("korange@summithealthcare.com");

            string myFromEmailAddress = "korange@summithealthcare.com";
            string myEmailWebApiBaseUrl = "http://webservices:8081/api/EmailWebApi/SendEmailWithHtmlStringInput";

            List<string> myAttachmentList = new List<string>();
            myAttachmentList.Add(@$"\\ps-nas\BackUpToDisk\development\CommitteePayroll\INDV-{providerNoSpace}-{committeeNoSpace}.pdf");


            CallFrom4Dot8Class
                myCallFrom4Dot8Class =
                    new CallFrom4Dot8Class
                    (
                        mySubject // string inputEemailSubject
                        , myBodyLineList // List<string> inputEmailBodyLineList
                        , myEmailAddressList // List<string> inputEmailAddressList
                        , myFromEmailAddress // string inputFromEmailAddress
                        , myEmailWebApiBaseUrl // string inputEmailWebApiBaseUrl
                        , myAttachmentList // List<string> inputAttachmentList
                    );

            EmailSendWithHtmlStringOutput
                myEmailSendWithHtmlStringOutput =
                    myCallFrom4Dot8Class
                    .CallIHtmlStringBody();
            if (!myEmailSendWithHtmlStringOutput.IsOk)
            {
                Console.WriteLine($"Error:  {myEmailSendWithHtmlStringOutput.ErrorMessage}");
            }


            sqlLogic.addEmailList(emailList,committee, cm, connection);




        }

       

    }
}