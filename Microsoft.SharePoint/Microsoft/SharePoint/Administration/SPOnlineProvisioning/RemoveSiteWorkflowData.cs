using System;

namespace Microsoft.SharePoint.Administration.SPOnlineProvisioning;

[Serializable]
public class RemoveSiteWorkflowData
{
	public Guid TenantCompanyId { get; set; }

	public string SiteUrl { get; set; }

	public bool Restorable { get; set; }

	public bool CreateAfterRemove { get; set; }

	public string CallerInfo { get; set; }

	public RemoveSiteWorkflowData()
	{
		CreateAfterRemove = false;
	}
}
