using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IPublishingPageRouter
{
	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	/// <param name="originalPage"></param>
	/// <param name="checkinComment"></param>
	/// <param name="finalDestination"></param>
	bool RoutePublishingPage(PublishingPage originalPage, string checkinComment, out string finalDestination);
}
