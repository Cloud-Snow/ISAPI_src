using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedLinkType", ServerTypeId = "BC1760DD-0AB3-45E1-B06E-8A75B55A09B5", ValueObject = true)]
public enum SPMicrofeedLinkType
{
	None,
	Image,
	Webpage,
	Movie,
	Audio,
	CustomAction,
	Document
}
