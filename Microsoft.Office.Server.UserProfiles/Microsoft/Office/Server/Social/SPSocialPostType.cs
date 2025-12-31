using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialPostType", ServerTypeId = "0EE0068E-B2F6-4410-A722-BB1A323A168C", ValueObject = true)]
public enum SPSocialPostType
{
	Root,
	Reply
}
