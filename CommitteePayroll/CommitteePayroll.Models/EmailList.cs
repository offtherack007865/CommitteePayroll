using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CommitteePayroll.Models
{
    public class EmailList
    {
        public string Provider { get; set; }
        public string SMG_HR_ID { get; set; }
        public string Quarter { get; set; }
        public string Committee { get; set; }
        public string Email { get; set; }
        public string EmailDate { get; set; }
    }
}
