using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public sealed class PublishingPageSaveHandler : SaveCommandHandler
{
	public override string HandlerCommand => PublishingPageStateControl.PrependNotificationCode(base.DefaultPostbackHandlerCommand, "SP.Publishing.Resources.notificationMessageSaving");

	public PublishingPageSaveHandler(SPPageStateControl psc)
		: base(psc)
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		try
		{
			if (eventArgument == ClientSideCommandId)
			{
				PublishingPage currentPage = PublishingPage.GetPublishingPage(SPContext.Current.ListItem);
				PublishingPageStateControl publishingPageStateControl = parentStateControl as PublishingPageStateControl;
				bool wasRouted = false;
				if (publishingPageStateControl.SaveAndRouteIfNecessary(eventArgument, ref currentPage, saveOnly: true, out wasRouted))
				{
					SPUtility.Redirect(ConsoleUtilities.DesignModeUrl(PublishingPageStateControl.GetRedirectUrlForCurrentPage(currentPage, wasRouted: false)), SPRedirectFlags.Default, HttpContext.Current);
				}
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(294989u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Failed to checkin page ({0}) : {1}", parentStateControl.ContextUri, ex.Message);
			SetGenericErrorMessage(ex);
		}
	}
}
