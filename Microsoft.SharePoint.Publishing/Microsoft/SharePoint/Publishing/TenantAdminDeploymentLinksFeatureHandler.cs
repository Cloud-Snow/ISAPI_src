using System.Security.Permissions;
using Microsoft.SharePoint.Publishing.Administration;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class TenantAdminDeploymentLinksFeatureHandler : SPFeatureReceiver
{
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		CmsSecurityUtilities.EnsureFarmAdministrator();
		if (properties == null || properties.Feature == null || !(properties.Feature.Parent is SPWeb))
		{
			throw new SPException(Resources.GetString("TATenantAdminContentDeploymentLinksFeatureRequiresTASite"));
		}
		SPWeb sPWeb = (SPWeb)properties.Feature.Parent;
		if (SPAdministrationSiteType.TenantAdministration != sPWeb.Site.AdministrationSiteType)
		{
			throw new SPException(Resources.GetFormattedString("NonTenantAdministrationSite"));
		}
		SPFeature sPFeature = null;
		sPFeature = sPWeb.Features[TenantAdminContentDeploymentUtils.TenantAdminLinksFeatureGuid];
		if (sPFeature == null)
		{
			throw new SPException(Resources.GetFormattedString("TATenantAdminFeatureNotActivated", Resources.GetString("TATenantAdminLinksFeatureTitle")));
		}
	}
}
