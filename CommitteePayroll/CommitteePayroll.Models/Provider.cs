using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CommitteePayroll.Models
{
    public class Provider
    {
        public string ProviderName { get; set; }
        public string SMG_HR_ID { get; set; }
        public pos Position { get; set; }
        public string Status { get; set; }
        public DateTime HireDate { get; set; }
        public string EmailAddress { get; set;}
    }

    public enum pos
    {
        Managing_Partner,
        Med_Dir_SMG_Wellness_OCC,
        Partner,
        Physician_Employee,
        Regional_Medical_Director
    }
}
