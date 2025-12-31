using System.Security.Permissions;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public sealed class PublishingPageUpdatePageStateHandler : UpdatePageStateCommandHandler
{
	public PublishingPageUpdatePageStateHandler(SPPageStateControl psc)
		: base(psc)
	{
		waitScreenTitle = Resources.GetString("SchedulingWaitScreenTitle");
		waitScreenText = Resources.GetString("SchedulingWaitScreenText");
	}
}
