using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPSiteInfo
{
	public Guid WebApplicationId { get; internal set; }

	public Guid DatabaseId { get; internal set; }

	public Guid SiteSubscriptionId { get; internal set; }

	public Guid SiteId { get; internal set; }

	public string Path { get; internal set; }

	public long DiskQuota { get; internal set; }

	public long DiskUsed { get; internal set; }

	public int TemplateId { get; internal set; }

	public DateTime TimeCreated { get; internal set; }

	public DateTime LastContentChange { get; internal set; }

	public string PlatformVersion { get; internal set; }

	internal uint SiteFlags { get; set; }

	public string SiteOwnerLogin { get; internal set; }

	public string SiteOwnerSystemUserKey { get; internal set; }

	public int AuditFlags { get; internal set; }

	public bool TrimAuditLog { get; internal set; }

	public string SiteSecondaryOwnerLogin { get; internal set; }

	public string SiteOwnerName { get; internal set; }

	public string SiteSecondaryOwnerName { get; internal set; }

	public SPStorageMetrics StorageMetrics { get; private set; }

	internal SPSiteInfo()
	{
		StorageMetrics = new SPStorageMetrics();
	}
}
