using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CommitteePayroll.Models
{
    public class CommitteePayrollVM
    {
        public List<Committee> committees { get ; set;} 
        public List<Provider> providers { get ; set;}
        public TimeEntry timeEntry { get ; set;}
        public List<TimeEntry> timeEntries { get ; set;}
        public Quarter Qrt { get ; set;}
        public double SumOfHours { get ; set;}
        public List<TimeEntry> QuarterEntries { get ; set;}

        public List<TimeEntry> yearEntries { get ; set;}

        public List<EmailList> email { get ; set;}


    }
}
