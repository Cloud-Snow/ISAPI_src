using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialDataItemType", ServerTypeId = "1571CA1D-3876-435A-8309-E362614EA8D6", ValueObject = true)]
public enum SPSocialDataItemType
{
	User,
	Document,
	Site,
	Tag,
	Link
}
