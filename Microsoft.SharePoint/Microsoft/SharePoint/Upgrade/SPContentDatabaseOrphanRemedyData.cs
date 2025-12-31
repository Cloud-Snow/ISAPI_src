using System;
using System.Globalization;

namespace Microsoft.SharePoint.Upgrade;

internal sealed class SPContentDatabaseOrphanRemedyData
{
	private SPContentDatabaseTestResultRemedy m_remedyAction;

	internal SPContentDatabaseTestResultRemedy RemedyAction
	{
		get
		{
			return m_remedyAction;
		}
		set
		{
			m_remedyAction = value;
		}
	}

	internal Guid DatabaseId { get; set; }

	internal Guid SiteId { get; set; }

	internal Guid SiteIdOther { get; set; }

	internal string Path { get; set; }

	internal int HoursSinceRowAdded { get; set; }

	internal bool OkToRemedy => HoursSinceRowAdded > 24;

	internal bool ConfirmOrphanDeleteStatus(Guid dbIdCurrent, SPLog log)
	{
		if (SiteIdOther == Guid.Empty)
		{
			return false;
		}
		bool result = false;
		try
		{
			using (SPSite sPSite = new SPSite(SiteIdOther, SPUserToken.SystemAccount))
			{
				SPSite.InvalidateCacheEntry(new Uri(sPSite.Url), sPSite.ID);
			}
			using SPSite sPSite2 = new SPSite(SiteIdOther, SPUserToken.SystemAccount);
			_ = sPSite2.Flags;
			if (SiteIdOther != SiteId)
			{
				result = true;
			}
			else if (sPSite2.ContentDatabase.Id != dbIdCurrent)
			{
				result = true;
			}
		}
		catch (Exception ex)
		{
			log?.ErrorTag(6066386u, string.Format(CultureInfo.InvariantCulture, "Exception while verifying other site existence. Site: (Id = [{0}], Url = [{1}]) Exception: {2}", new object[3]
			{
				SiteIdOther.ToString(),
				Path,
				ex.ToString()
			}));
		}
		return result;
	}
}
