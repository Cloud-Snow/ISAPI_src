using System.Runtime.Serialization;

namespace Microsoft.Office.Audit.Schema.Compliance;

[DataContract]
public class ComplianceDLPSharePointAuditRecord : ComplianceDLPBaseAuditRecord
{
	[DataMember(EmitDefaultValue = false)]
	public long? FileSize { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string FileName { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string FilePathUrl { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string FileOwner { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string ItemId { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public bool? IsViewableByExternalUsers { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string Scope { get; set; }

	public ComplianceDLPSharePointAuditRecord()
	{
		base.RecordType = AuditLogRecordType.ComplianceDLPSharePoint;
	}

	public override void Initialize()
	{
		base.Initialize();
	}

	public override void Validate()
	{
		base.Validate();
	}

	public override void Visit(IAuditRecordVisitor visitor)
	{
		visitor.Visit(this);
	}

	[OnDeserializing]
	private void OnDeserializing(StreamingContext context)
	{
		Initialize();
	}
}
