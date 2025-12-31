using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.SiteProvisioning;

[Serializable]
internal class SiteMasterProvisioningContext : Microsoft.Office.Server.SiteProvisioning.SiteProvisioningContext
{
	internal Guid ContentDatabaseId { get; set; }

	protected byte SMProvCtxVersion { get; set; }

	internal SiteMasterProvisioningContext()
	{
	}

	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		base.GetObjectData(info, context);
		if (info != null)
		{
			info.AddValue("smProvCtxVersion", 1, typeof(byte));
			info.AddValue("contentDatabaseId", ContentDatabaseId, typeof(Guid));
		}
	}

	public SiteMasterProvisioningContext(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		if (info != null)
		{
			SMProvCtxVersion = (byte)info.GetValue("smProvCtxVersion", typeof(byte));
			ContentDatabaseId = (Guid)info.GetValue("contentDatabaseId", typeof(Guid));
		}
	}
}
