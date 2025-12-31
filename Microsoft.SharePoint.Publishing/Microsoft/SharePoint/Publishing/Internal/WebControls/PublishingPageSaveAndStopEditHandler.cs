using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public sealed class PublishingPageSaveAndStopEditHandler : SaveAndStopEditCommandHandler
{
	public override string HandlerCommand => PublishingPageStateControl.PrependNotificationCode(base.DefaultPostbackHandlerCommand, "SP.Publishing.Resources.notificationMessageSaving");

	public PublishingPageSaveAndStopEditHandler(SPPageStateControl psc)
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
					ConsoleUtilities.CleanRedirect(PublishingPageStateControl.GetRedirectUrlForCurrentPage(currentPage, wasRouted), encodeUrl: true, endResponse: true);
				}
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(1579210u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Failed to checkin page ({0}) : {1}", parentStateControl.ContextUri, ex.Message);
			SetGenericErrorMessage(ex);
		}
	}
}
