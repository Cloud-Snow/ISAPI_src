using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialPostAttributes", ServerTypeId = "4269E77F-3C81-4703-B49C-A27DADBE661D", ValueObject = true)]
[Flags]
public enum SPSocialPostAttributes
{
	None = 0,
	CanLike = 1,
	CanDelete = 2,
	UseAuthorImage = 4,
	UseSmallImage = 8,
	CanFollowUp = 0x10
}
