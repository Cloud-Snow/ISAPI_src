using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialAttachmentKind", ServerTypeId = "622C31D2-76C3-46DE-AA21-2557E9F227FB", ValueObject = true)]
public enum SPSocialAttachmentKind
{
	Image,
	Video,
	Document
}
