using System.Security.Permissions;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public sealed class PublishingPageApproveHandler : ApproveCommandHandler
{
	public override string HandlerCommand => base.DefaultPostbackHandlerCommand;

	public PublishingPageApproveHandler(SPPageStateControl psc)
		: base(psc)
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == ClientSideCommandId))
		{
			return;
		}
		PublishingPageStateControl publishingPageStateControl = parentStateControl as PublishingPageStateControl;
		if (publishingPageStateControl.EnsureSchedulingStateIsValid())
		{
			if (base.WorkflowPostbackCommand != null)
			{
				base.RaisePostBackEvent(eventArgument);
				return;
			}
			ApproveFileWithComments();
			ConsoleUtilities.CleanRedirect(parentStateControl.ContextUri, encodeUrl: false, endResponse: true);
		}
	}
}
