using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CommitteePayroll.Models
{
    public class spQuarterlyTotalsReportOutput
    {
        public spQuarterlyTotalsReportOutput()
        {
            IsOk = true;
            ErrorMessage = string.Empty;
            spQuarterlyTotalsReportOutputColumnsList =
                new List<spQuarterlyTotalsReportOutputColumns>();
        }
        public bool IsOk { get; set; }
        public string ErrorMessage { get; set; }
        public List<spQuarterlyTotalsReportOutputColumns> spQuarterlyTotalsReportOutputColumnsList { get; set;}

    }
}
