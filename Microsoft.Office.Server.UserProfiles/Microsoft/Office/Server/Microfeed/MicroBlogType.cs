using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(ServerTypeId = "A9CAE1CA-EDEA-4818-AD49-665E5177ED71", ValueObject = true)]
[Flags]
public enum MicroBlogType
{
	None = 0,
	MBEProfile = 1,
	RootPost = 2,
	ReplyPost = 4,
	RefLike = 8,
	RefMention = 0x10,
	RefReply = 0x20,
	ActivityEventRootPost = 0x40,
	RefTag = 0x80,
	Reference = 0x100,
	NonRefPosts = 0x46,
	RefPosts = 0x1B8,
	MyRootPosts = 0x1FA,
	MyAllPosts = 0x1FE,
	TheirRootPosts = 0x1EA,
	TheirAllPosts = 0x1EE,
	All = 0x1FE
}
