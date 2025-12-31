using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.Portal;

[ClientCallableType(ServerTypeId = "{C09C0277-E627-420C-B0EF-B3443E6DBE07}", ValueObject = true)]
internal class GroupSiteInfo
{
	[ClientCallable]
	internal GroupSiteStatus SiteStatus { get; set; }

	[ClientCallable]
	internal string SiteUrl { get; set; }

	[ClientCallable]
	internal string ErrorMessage { get; set; }
}
