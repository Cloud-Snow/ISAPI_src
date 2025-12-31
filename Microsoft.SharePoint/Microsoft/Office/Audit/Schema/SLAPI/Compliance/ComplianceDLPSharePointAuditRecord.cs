using System.Runtime.Serialization;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Audit.Schema.SLAPI.Compliance;

[DataContract]
public class ComplianceDLPSharePointAuditRecord : ComplianceDLPBaseAuditRecord
{
	private const string DlpUserId = "DLPAgent";

	private const string DlpUserKey = "DLPAgent";

	[DataMember(EmitDefaultValue = false)]
	public long? FileSize { get; set; }

	[DataMember(EmitDefaultValue = false, Name = "<FileName>")]
	public string FileName { get; set; }

	[DataMember(EmitDefaultValue = false, Name = "<FilePathUrl>")]
	public string FilePathUrl { get; set; }

	[DataMember(EmitDefaultValue = false, Name = "<FileOwner>")]
	public string FileOwner { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string ItemId { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public bool? IsViewableByExternalUsers { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string Scope { get; set; }

	public void UpdateProperties()
	{
		base.ObjectId = SPUrlUtility.CombineUrl(FilePathUrl, FileName);
		base.UserId = "DLPAgent";
		base.UserKey = "DLPAgent";
		base.UserType = UserType.System;
	}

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

	[OnDeserializing]
	private void OnDeserializing(StreamingContext context)
	{
		Initialize();
	}
}
