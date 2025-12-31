using System.Runtime.Serialization;

namespace Microsoft.Office.Audit.Schema.SharePoint;

[DataContract]
public class SharePointFileOperationAuditRecord : SharePointBaseAuditRecord
{
	[DataMember(EmitDefaultValue = false, IsRequired = true)]
	public string SiteUrl { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string SourceRelativeUrl { get; set; }

	[DataMember(EmitDefaultValue = false, IsRequired = true)]
	public string SourceFileName { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string SourceFileExtension { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string DestinationRelativeUrl { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string DestinationFileName { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string DestinationFileExtension { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string UserSharedWith { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string SharingType { get; set; }

	public SharePointFileOperationAuditRecord()
	{
		base.RecordType = AuditLogRecordType.SharePointFileOperation;
	}

	public override void Initialize()
	{
		base.Initialize();
	}

	public override void Validate()
	{
		base.Validate();
		if (string.IsNullOrEmpty(SiteUrl))
		{
			throw new ExpectedValueException("SharePointFileOperationAuditRecord", "SiteUrl");
		}
		if (string.IsNullOrEmpty(SourceFileName))
		{
			throw new ExpectedValueException("SharePointFileOperationAuditRecord", "SourceFileName");
		}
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
