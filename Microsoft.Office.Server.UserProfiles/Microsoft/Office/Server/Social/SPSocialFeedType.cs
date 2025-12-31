using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialFeedType", ServerTypeId = "1C6A56D5-2C6B-49DA-91C9-3EEDD262A0A7", ValueObject = true)]
public enum SPSocialFeedType
{
	Personal,
	News,
	Timeline,
	Likes,
	Everyone
}
