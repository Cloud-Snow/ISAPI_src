using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialActorType", ServerTypeId = "3544C5D3-C619-4056-A619-41380A7F0B69", ValueObject = true)]
public enum SPSocialActorType
{
	User,
	Document,
	Site,
	Tag
}
