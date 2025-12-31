using System;

namespace Microsoft.SharePoint.Administration.SPOnlineProvisioning;

[Serializable]
public class SPTenantInfo
{
	public Guid MSOnlineProvisioningStamp { get; set; }

	public Guid CompanyId { get; set; }

	public Guid SiteSubscriptionId { get; set; }

	public string AdOU { get; set; }

	public string DsFqdn { get; set; }

	public string DisplayName { get; set; }

	public string PreferredLanguage { get; set; }

	public string TenantVersion { get; set; }

	public long StorageLimitMB { get; set; }

	public double ResourceUsageLimit { get; set; }

	public double AppSeatsQuota { get; set; }

	public double AppInstanceCountQuota { get; set; }

	public double WebSpaceQuota { get; set; }

	public string SyntheticContext { get; set; }

	public int ExpectedUserLicenses { get; set; }

	public string FeaturePack { get; set; }

	public long BandwidthLimitMB { get; set; }

	public string[] TenantLicenses { get; set; }

	public TenantLicense[] AllTenantLicenses { get; set; }

	public bool Migrating { get; set; }

	public int ProjectDBLimit { get; set; }

	public int ProjectDBSizeQuota { get; set; }

	public string SpoDedicatedVanityDomainRoot { get; set; }

	public bool PendingDeletion { get; set; }

	public string LicenseType { get; set; }

	public string LicenseStatus { get; set; }

	public VerifiedDomainInfo[] VerifiedDomains { get; set; }

	public DateTime CreatedTime { get; set; }

	public string RoutingTag { get; set; }

	public string ReleaseTrack { get; set; }

	public string TenantTypeTag { get; set; }

	public bool EdgeEnabled { get; set; }

	public string[] AssignedPlans { get; set; }

	public bool HasMultipleInstances { get; set; }

	public Guid InstanceId { get; set; }
}
