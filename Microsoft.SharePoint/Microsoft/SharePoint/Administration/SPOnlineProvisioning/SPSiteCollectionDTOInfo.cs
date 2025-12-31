using System;

namespace Microsoft.SharePoint.Administration.SPOnlineProvisioning;

[Serializable]
public class SPSiteCollectionDTOInfo
{
	public Guid TenantCompanyId { get; set; }

	public bool CreateRequest { get; set; }

	public string Url { get; set; }

	public string PublicUrl { get; set; }

	public string Title { get; set; }

	public int Tag { get; set; }

	public string Owner { get; set; }

	public long StorageLimitMB { get; set; }

	public long StorageWarningMB { get; set; }

	public double ResourceUsageLimit { get; set; }

	public double ResourceUsageWarning { get; set; }

	public string Template { get; set; }

	public int LocaleId { get; set; }

	public int TimeZoneId { get; set; }

	public DateTime CreatedTime { get; set; }

	public DateTime LastUpdate { get; set; }

	public string CallerInfo { get; set; }

	public string LockState { get; set; }

	public string SecondaryOwner { get; set; }

	public bool IsMigrating { get; set; }

	public bool RemoveFirst { get; set; }

	public string SiteCollectionType { get; set; }

	public int CompatibilityLevel { get; set; }

	public SPSiteCollectionDTOInfo()
	{
		LockState = "UnLock";
		SecondaryOwner = string.Empty;
		IsMigrating = false;
		RemoveFirst = false;
		SiteCollectionType = "DefaultSite";
		CompatibilityLevel = 15;
	}
}
