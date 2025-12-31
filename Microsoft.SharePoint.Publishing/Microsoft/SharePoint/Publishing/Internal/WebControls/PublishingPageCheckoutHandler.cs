using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public sealed class PublishingPageCheckoutHandler : CheckoutCommandHandler, IPostBackEventHandler
{
	public override string HandlerCommand => base.DefaultPostbackHandlerCommand;

	public PublishingPageCheckoutHandler(SPPageStateControl psc)
		: base(psc)
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == ClientSideCommandId))
		{
			return;
		}
		SPListItem listItem = SPContext.Current.ListItem;
		try
		{
			if (listItem == null || listItem.File == null)
			{
				return;
			}
			if (!ConsoleUtilities.IsCheckedOutToCurrentUser() && !ConsoleUtilities.IsCheckedOutByOtherUser())
			{
				listItem.File.CheckOut();
				if (!parentStateControl.EnsureItemSavedIfEditMode(forceSave: false))
				{
					listItem.File.UndoCheckOut();
					return;
				}
				ULS.SendTraceTag(1714973555u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Checked out current page: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
				parentStateControl.OnPageStateChanged();
				string contextUri = parentStateControl.ContextUri;
				if (ConsoleUtilities.GetContextualControlMode(Page) == SPControlMode.Edit)
				{
					SPUtility.Redirect(ConsoleUtilities.DesignModeUrl(contextUri), SPRedirectFlags.DoNotEndResponse | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
				}
				else
				{
					ConsoleUtilities.CleanRedirect(contextUri, encodeUrl: false, endResponse: true);
				}
			}
			else
			{
				SetGenericBlockingMessage(SPResource.GetString(CultureInfo.CurrentCulture, "PageStatePageCheckedOutBySomebodyElse"));
			}
		}
		catch (SPException genericErrorMessage)
		{
			SetGenericErrorMessage(genericErrorMessage);
		}
	}
}
