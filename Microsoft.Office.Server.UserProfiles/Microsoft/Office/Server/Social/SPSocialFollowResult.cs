using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialFollowResult", ServerTypeId = "132E3B83-14D2-4BEA-BE9D-C480CD3C6B5B", ValueObject = true)]
public enum SPSocialFollowResult
{
	OK,
	AlreadyFollowing,
	LimitReached,
	InternalError
}
