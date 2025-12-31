using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>This class is embedded in "/_controlstemplates/VariationsRootLanding.ascx" to render some default run-time text when Variations Root Landing logic in the ascx file did not redirect user to a Variation subsite.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public sealed class VariationsRootLandingRunTime : WebControl
{
	protected override void Render(HtmlTextWriter output)
	{
		if (!SPUtility.IsDesignTimeRender())
		{
			bool spawnedHierarchies = false;
			string siteUrl = SPContext.Current.Site.Url;
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite site = new SPSite(siteUrl);
				using VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(site);
				spawnedHierarchies = variationSettings.SpawnedLabels.Count > 0;
			});
			if (spawnedHierarchies)
			{
				SPUtility.TransferToErrorPage(Resources.GetString("VariationsRootErrorNoAppropriateSite"));
			}
			else
			{
				SPUtility.TransferToErrorPage(Resources.GetString("VariationsRootErrorNoSpawnedSites"));
			}
		}
		base.Render(output);
	}

	/// <summary>Initializes a new instance of the VariationsRootLandingRunTime object.</summary>
	public VariationsRootLandingRunTime()
	{
	}
}
