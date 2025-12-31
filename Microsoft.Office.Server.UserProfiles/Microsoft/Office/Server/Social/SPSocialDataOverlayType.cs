using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialDataOverlayType", ServerTypeId = "64C251CB-A190-4B86-9ADD-4CF476A549C6", ValueObject = true)]
public enum SPSocialDataOverlayType
{
	Link,
	Actors
}
