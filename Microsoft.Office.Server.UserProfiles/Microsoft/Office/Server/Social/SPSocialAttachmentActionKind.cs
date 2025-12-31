using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialAttachmentActionKind", ServerTypeId = "EDAD9511-182D-4145-9873-88176401B6A0", ValueObject = true)]
public enum SPSocialAttachmentActionKind
{
	Navigate,
	AdHocAction
}
