using System.Collections.Generic;
using System.Runtime.Serialization;

namespace Microsoft.Office.Audit.Schema.SLAPI.SharePoint;

[DataContract]
public class SharePointAuditRecord : SharePointBaseAuditRecord
{
	[DataMember(EmitDefaultValue = false)]
	public string CustomEvent { get; set; }

	[DataMember(EmitDefaultValue = false, Name = "<EventData>")]
	public string EventData { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public List<ModifiedProperty> ModifiedProperties { get; set; }

	public SharePointAuditRecord()
	{
		base.RecordType = AuditLogRecordType.SharePoint;
	}

	public override void Initialize()
	{
		base.Initialize();
	}

	public override void Validate()
	{
		base.Validate();
	}

	[OnDeserializing]
	private void OnDeserializing(StreamingContext context)
	{
		Initialize();
	}
}
