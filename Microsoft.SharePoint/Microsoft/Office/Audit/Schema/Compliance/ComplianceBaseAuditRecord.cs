using System.Runtime.Serialization;

namespace Microsoft.Office.Audit.Schema.Compliance;

[DataContract]
public abstract class ComplianceBaseAuditRecord : AuditRecord
{
	protected ComplianceBaseAuditRecord()
	{
		base.Workload = WorkloadType.Compliance.ToString();
	}

	public override void Initialize()
	{
		base.Initialize();
	}

	public override void Validate()
	{
		base.Validate();
	}
}
