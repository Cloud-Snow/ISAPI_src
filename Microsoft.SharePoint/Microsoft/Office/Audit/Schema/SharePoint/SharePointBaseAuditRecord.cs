using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Audit.Schema.SharePoint;

[DataContract]
public abstract class SharePointBaseAuditRecord : AuditRecord
{
	[DataMember(EmitDefaultValue = false)]
	public Guid? Site { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string ItemType { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string EventSource { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string SourceName { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string UserAgent { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string MachineDomainInfo { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string MachineId { get; set; }

	protected SharePointBaseAuditRecord()
	{
		base.Workload = WorkloadType.SharePoint.ToString();
	}

	public override void Initialize()
	{
		base.Initialize();
	}

	public override void Validate()
	{
		base.Validate();
		if (!Enum.TryParse<SharePointAuditOperation>(base.Operation, ignoreCase: false, out var _))
		{
			throw new InvalidAuditOperationException(base.RecordType, base.Operation);
		}
		if (!string.IsNullOrEmpty(ItemType) && !Enum.TryParse<ItemType>(ItemType, ignoreCase: false, out var _))
		{
			throw new EnumStringValidationException(base.RecordType, "ItemType", ItemType);
		}
		if (!string.IsNullOrEmpty(EventSource) && !Enum.TryParse<EventSource>(EventSource, ignoreCase: false, out var _))
		{
			throw new EnumStringValidationException(base.RecordType, "EventSource", EventSource);
		}
	}
}
