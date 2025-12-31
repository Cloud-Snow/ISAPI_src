using System.Security.Permissions;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public sealed class PublishingPageUnpublishHandler : UnpublishCommandHandler, IPostBackEventHandler
{
	public override string IsEnabledHandler => "Pub.Ribbon.PubCommands.unpublishEnabled();";

	public override string HandlerCommand => base.DefaultPostbackHandlerCommand;

	public PublishingPageUnpublishHandler(SPPageStateControl psc)
		: base(psc)
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaiseCallbackEvent(string evtHandler)
	{
	}

	private void Unpublish(SPListItem listItem)
	{
		try
		{
			if (listItem != null && listItem.File != null)
			{
				listItem.File.UnPublish(string.Empty);
				ULS.SendTraceTag(1701601588u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "unpublished page : {0}", parentStateControl.ContextUri);
				ConsoleUtilities.CleanRedirect(parentStateControl.ContextUri, encodeUrl: false, endResponse: true);
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(1701601589u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Failed to unpublish page ({0}) : {1}", parentStateControl.ContextUri, ex.Message);
			SetGenericErrorMessage(ex);
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == ClientSideCommandId))
		{
			return;
		}
		SPListItem contextualListItem = ConsoleUtilities.ContextualListItem;
		ICacheManager managerForContextSite = CacheManagerFactory.GetManagerForContextSite();
		ICachedPage pageForCurrentItem = managerForContextSite.ObjectFactory.GetPageForCurrentItem();
		if (pageForCurrentItem != null && pageForCurrentItem.IsLocked)
		{
			SPSite site = SPContext.Current.Site;
			SPWeb web = SPContext.Current.Web;
			string listItemUrl = contextualListItem.Url;
			CommonUtilities.RunWithElevatedSiteAndWebEx(site, web, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite siteElev, SPWeb webElev, bool isNewUserToken)
			{
				SPListItem listItemFromWeb = CommonUtilities.GetListItemFromWeb(webElev, listItemUrl);
				CommonUtilities.BypassLocks(listItemFromWeb, Unpublish);
			});
		}
		else
		{
			Unpublish(contextualListItem);
		}
	}
}
