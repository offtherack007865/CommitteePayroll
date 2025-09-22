using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CommitteePayroll.Models
{
    public class spQuarterlyTotalsReportOutputColumns
    {
        public string ProviderName { get; set; }
        public string Quarter { get; set; }

        public string ComplianceCommitteeTotalHours { get; set; }
        public string ComplianceCommitteeReimbursement { get; set; }
        public string ComplianceCommitteeTotalChairmanHours { get; set; }
        public string ComplianceCommitteeTotalMemberHours { get; set; }

        public string SMGFinanceCommitteeTotalHours { get; set; }
        public string SMGFinanceCommitteeReimbursement { get; set; }
        public string SMGFinanceCommitteeTotalChairmanHours { get; set; }
        public string SMGFinanceCommitteeTotalMemberHours { get; set; }

        public string SMGQualityCommitteeTotalHours { get; set; }
        public string SMGQualityCommitteeReimbursement { get; set; }
        public string SMGQualityCommitteeTotalChairmanHours { get; set; }
        public string SMGQualityCommitteeTotalMemberHours { get; set; }

        public string ManagedCareAndContractingCommitteeTotalHours { get; set; }
        public string ManagedCareAndContractingCommitteeReimbursement { get; set; }
        public string ManagedCareAndContractingCommitteeTotalChairmanHours { get; set; }
        public string ManagedCareAndContractingCommitteeTotalMemberHours { get; set; }

        public string PediatricCommitteeTotalHours { get; set; }
        public string PediatricCommitteeReimbursement { get; set; }
        public string PediatricCommitteeTotalChairmanHours { get; set; }
        public string PediatricCommitteeTotalMemberHours { get; set; }

        public string TotalHours { get; set; }

        public string TotalReimbursement { get; set; }

        public string TotalChairmanHours { get; set; }

        public string TotalMemberHours { get; set; }

        public string GrandTotalHours { get; set; }
        public string GrandTotalReimbursement { get; set; }
        public string GrandTotalChairmanHours { get; set; }
        public string GrandTotalMemberHours { get; set; }
        public string ChairmanPayRate { get; set; }
        public string MemberPayRate { get; set; }
        public string GrandTotalChairmanReimbursement { get; set; }
        public string GrandTotalMemberReimbursement { get; set; }
        public string GrandTotalCommitteePayment { get; set; }
    }
}
