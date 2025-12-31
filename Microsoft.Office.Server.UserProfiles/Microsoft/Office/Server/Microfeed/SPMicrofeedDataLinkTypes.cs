using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedDataLinkType", ServerTypeId = "4C9D359D-1C49-40B1-B602-FD01EB16FFCF", ValueObject = true)]
[Flags]
[Obsolete("Please use SPSocialPostDefinitionDataItemType instead", false)]
public enum SPMicrofeedDataLinkTypes
{
	None = 0,
	Uri = 1,
	String = 2,
	DocumentLibrary = 4,
	FollowedContentUri = 8,
	DateTime = 0x20,
	NumericString = 0x40,
	Document = 0x80,
	Tag = 0x100,
	Interest = 0x200,
	User = 0x400
}
