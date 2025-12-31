using System;
using System.Collections.Generic;
using System.Runtime.Serialization;

namespace Microsoft.Office.Audit.Schema.SLAPI.Compliance;

[DataContract]
public abstract class ComplianceDLPBaseAuditRecord : ComplianceBaseAuditRecord
{
	[DataMember(IsRequired = true)]
	public Guid PolicyId { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string PolicyName { get; set; }

	[DataMember(IsRequired = true)]
	public Guid RuleId { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public List<string> SensitiveTypes { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public List<string> Actions { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string Severity { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string RuleMode { get; set; }

	[DataMember(EmitDefaultValue = false, Name = "<OverrideReason>")]
	public string OverrideReason { get; set; }

	[DataMember(EmitDefaultValue = false, Name = "<OverrideBy>")]
	public string OverrideBy { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string OverrideType { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string Source { get; set; }

	[DataMember(EmitDefaultValue = false, Name = "<ItemLastModifiedBy>")]
	public string ItemLastModifiedBy { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public DateTime? ItemCreationTime { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public DateTime? ItemLastModifiedTime { get; set; }

	public override void Initialize()
	{
		base.Initialize();
	}

	public override void Validate()
	{
		base.Validate();
	}
}
