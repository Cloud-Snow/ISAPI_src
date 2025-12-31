using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialThreadType", ServerTypeId = "0FDAE697-D11A-464E-9838-28B089EF50E2", ValueObject = true)]
public enum SPSocialThreadType
{
	Normal,
	LikeReference,
	ReplyReference,
	MentionReference,
	TagReference
}
