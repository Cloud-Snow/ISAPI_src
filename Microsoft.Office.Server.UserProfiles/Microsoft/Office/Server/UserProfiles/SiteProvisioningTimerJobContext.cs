using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.UserProfiles;

internal class SiteProvisioningTimerJobContext
{
	internal SPContentDatabase ContentDatabase { get; set; }

	internal string DisplayName { get; set; }

	internal SPSite RootSite { get; set; }

	internal Microsoft.Office.Server.UserProfiles.MySiteInstantiationProperties MySiteInstantiationProperties { get; set; }

	internal SPUser User { get; set; }

	internal SPWorkItem WorkItem { get; set; }

	internal SPWorkItemCollection WorkItemCollection { get; set; }

	internal UserProfile UserProfile { get; set; }
}
