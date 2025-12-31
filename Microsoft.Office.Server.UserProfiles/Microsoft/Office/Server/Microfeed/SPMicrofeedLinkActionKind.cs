using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedLinkActionKind", ServerTypeId = "326A836D-B46D-4AE3-AA02-A54E66F1AAFF", ValueObject = true)]
public enum SPMicrofeedLinkActionKind
{
	Navigate,
	AdHocAction
}
