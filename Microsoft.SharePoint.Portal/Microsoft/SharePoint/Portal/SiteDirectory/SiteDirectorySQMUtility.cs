using System;
using System.Reflection;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.Administration;

namespace Microsoft.SharePoint.Portal.SiteDirectory;

[Obfuscation(Exclude = true, ApplyToMembers = false)]
internal sealed class SiteDirectorySQMUtility
{
	[Obfuscation(Exclude = true)]
	internal static void RegisterDataPoints()
	{
		RegisterNumberOfCategoriesInMasterSiteDirectory();
	}

	internal static void RegisterNumberOfCategoriesInMasterSiteDirectory()
	{
		uint num = 0u;
		PortalService portalService = SPFarm.Local.Services.GetValue<PortalService>(string.Empty);
		if (portalService == null)
		{
			portalService = new PortalService(string.Empty, SPFarm.Local);
		}
		string masterSiteDirectoryLocation = SiteDirectoryUtil.GetMasterSiteDirectoryLocation(portalService);
		Guid SiteId = Guid.Empty;
		Guid WebId = Guid.Empty;
		SiteDirectoryUtil.GetSiteDirectoryIds(masterSiteDirectoryLocation, out SiteId, out WebId);
		if (SiteId == Guid.Empty || WebId == Guid.Empty)
		{
			SQM.AddTo1WideStream(SQMDP.DATAID_SITEDIRECTORYNUMCATS, num);
			return;
		}
		using (SPSite sPSite = new SPSite(SiteId))
		{
			using SPWeb currentWeb = sPSite.OpenWeb(WebId);
			SPList siteDirectoryList = SiteDirectoryUtil.GetSiteDirectoryList(currentWeb);
			if (siteDirectoryList == null)
			{
				SQM.AddTo1WideStream(SQMDP.DATAID_SITEDIRECTORYNUMCATS, num);
				return;
			}
			foreach (SPField field in siteDirectoryList.Fields)
			{
				if (field.Type == SPFieldType.Choice || field.Type == SPFieldType.MultiChoice)
				{
					num = checked(num + 1);
				}
			}
		}
		SQM.AddTo1WideStream(SQMDP.DATAID_SITEDIRECTORYNUMCATS, num);
	}
}
