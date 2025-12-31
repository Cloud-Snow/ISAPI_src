using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialFeedSortOrder", ServerTypeId = "836552A3-5549-4FA9-8D0A-2F19F0ECDB99", ValueObject = true)]
public enum SPSocialFeedSortOrder
{
	ByModifiedTime,
	ByCreatedTime
}
