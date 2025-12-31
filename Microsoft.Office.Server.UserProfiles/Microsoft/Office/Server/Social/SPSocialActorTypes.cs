using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialActorTypes", ServerTypeId = "8328337E-79DF-4140-B55D-AEE273926BC1", ValueObject = true)]
[Flags]
public enum SPSocialActorTypes
{
	None = 0,
	Users = 1,
	Documents = 2,
	Sites = 4,
	Tags = 8,
	ExcludeContentWithoutFeeds = 0x10000000,
	All = 0xF
}
