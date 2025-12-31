using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Portal.SiteAdmin;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class LocalSiteDirCaptureFeatureHandler : SPFeatureReceiver
{
	private static Guid featureGuid = new Guid("{8F15B342-80B1-4508-8641-0751E2B55CA6}");

	private static string LocalSiteDirectoryLocation = "DefaultSiteDirectoryLocation";

	private static string SiteDir_EnforceNewSitesListing = LocalSiteDirectoryConstants.EnforceNewListingForSites.ToString();

	private static string SiteDir_EntryRequirements = "SiteDirectoryEntryRequirements";

	private static string SiteDir_SiteCategoriesOptional = SiteDirectoryEntryRequirements.SiteDirectoryCatsOptional.ToString();

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static Guid FeatureGuid => featureGuid;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ErrorUtils_ExceptionMessage_NullString), "properties");
		}
		if (properties.Feature == null)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ErrorUtils_ExceptionMessage_NullString), "properties.Feature");
		}
		ULS.SendTraceTag(959473766u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "LocalSiteDirectory: Capture Meta Data feature activated...");
		if (properties.Feature.Parent is SPWeb sPWeb)
		{
			SPWeb sPWeb2 = (sPWeb.IsRootWeb ? sPWeb : sPWeb.Site.RootWeb);
			if (!sPWeb2.AllProperties.ContainsKey(LocalSiteDirectoryLocation) && !sPWeb2.AllProperties.ContainsKey("DefaultSiteDirectorySiteId") && !sPWeb2.AllProperties.ContainsKey("DefaultSiteDirectoryWebId"))
			{
				sPWeb2.AllProperties.Add("DefaultSiteDirectorySiteId", sPWeb.Site.ID.ToString("D", CultureInfo.InvariantCulture));
				sPWeb2.AllProperties.Add("DefaultSiteDirectoryWebId", sPWeb.ID.ToString("D", CultureInfo.InvariantCulture));
				sPWeb2.AllProperties.Add(SiteDir_EnforceNewSitesListing, "false");
				sPWeb2.AllProperties.Add(SiteDir_EntryRequirements, SiteDir_SiteCategoriesOptional);
				sPWeb2.Update();
				ULS.SendTraceTag(926508912u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "LocalSiteDirectory: RootWeb property set to site directory location:" + sPWeb.ServerRelativeUrl);
			}
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(926508913u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "LocalSiteDirectory: MetaData capture feature deactivating...");
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(926508914u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "LocalSiteDirectory: MetaData capture feature uninstalling...");
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public LocalSiteDirCaptureFeatureHandler()
	{
	}
}
