using System;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;

namespace Microsoft.SharePoint;

internal sealed class SPSiteCopyParameters
{
	public string NewSiteUrl { get; set; }

	public bool HostHeaderAsSiteName { get; set; }

	public SPContentDatabase TargetDb { get; set; }

	public SPDatabaseSnapshot Snapshot { get; set; }

	public Guid? NewSiteId { get; set; }

	public bool IgnoreSnapshot { get; set; }

	public bool CopyingFromSiteMaster { get; set; }

	public string DenyPermMaskGroupId { get; set; }
}
