using System;

namespace Microsoft.SharePoint.Administration;

public sealed class SPSiteQuery
{
	public Guid? SiteSubscriptionId { get; set; }

	public string PathFilter { get; set; }

	public int? TemplateId { get; set; }

	public Guid DatabaseIdStart { get; set; }

	public Guid SiteIdStart { get; set; }

	internal SPWebApplication WebApplication { get; set; }

	internal SPContentDatabase ContentDatabase { get; set; }

	public SPSiteQuery(SPWebApplication wa)
	{
		WebApplication = wa;
	}

	public SPSiteQuery(SPContentDatabase db)
	{
		ContentDatabase = db;
	}

	public SPSiteInfoCollection Execute()
	{
		if (ContentDatabase == null && string.IsNullOrEmpty(PathFilter) && !SiteSubscriptionId.HasValue)
		{
			throw new InvalidOperationException(SPResource.GetString("SiteInfoQuery_InvalidQuery"));
		}
		return new SPSiteInfoCollection(this);
	}
}
