using System.Security.Permissions;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Discovery;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class CaseDeleteEventReceiver : SPWebEventReceiver
{
	public override void SiteDeleting(SPWebEventProperties properties)
	{
		base.SiteDeleting(properties);
		HandleDeleteEvent(properties);
	}

	public override void WebDeleting(SPWebEventProperties properties)
	{
		base.WebDeleting(properties);
		HandleDeleteEvent(properties);
	}

	private void HandleDeleteEvent(SPWebEventProperties properties)
	{
		if (properties.Web != null)
		{
			Case obj = new Case(properties.Web);
			if (obj.BlockDelete)
			{
				properties.ErrorMessage = obj.BlockDeleteMessage;
				properties.Status = SPEventReceiverStatus.CancelWithError;
			}
		}
	}
}
