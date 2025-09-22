using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CommitteePayroll.Models
{
    public class TimeEntry
    {
        public string Provider { get; set; }
        public string Committee { get; set; }
        public stat Status { get; set; }  
        public pe provider_Employee { get; set; }
        public string SMG_HR_ID { get; set; }
        public DateTime DateAdded { get; set; }
        public string TimeIn { get; set; }
        public string TimeOut { get; set; }
        public string AdditionPay { get; set; }
        public type TypeOfPay { get; set; }
        public string Quarter { get; set; }
        public string TotalTime { get; set; }
        public string TimeInHours { get; set; }
        public double Rate { get; set; }
        public int Id { get; set; }

    }

    public enum stat
    {
        M,
        C
    }

    public enum pe
    {
        P,
        E
    }
    public enum type
    {
        PreMeeting,
        TravelTime,
        Na

    }
}
