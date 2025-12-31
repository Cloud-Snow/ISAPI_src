using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialPostDefinitionDataItemType", ServerTypeId = "311778F0-FB66-4649-A313-F8010FCADD17", ValueObject = true)]
public enum SPSocialPostDefinitionDataItemType
{
	Text,
	User,
	Document,
	Site,
	Tag,
	Link
}
