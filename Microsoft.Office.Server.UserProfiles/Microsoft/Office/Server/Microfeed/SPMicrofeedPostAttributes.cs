using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedPostAttributes", ServerTypeId = "CF0E3B4C-E872-416B-83B1-6467284678C9", ValueObject = true)]
[Flags]
public enum SPMicrofeedPostAttributes
{
	None = 0,
	IsPrivate = 1,
	IsDefault = 2,
	IsEnabled = 4,
	IsUserPost = 8,
	CanReply = 0x10,
	CanDelete = 0x20,
	CanLike = 0x40,
	EnablePeopleList = 0x80,
	CanLock = 0x100,
	CanHaveAttachments = 0x200,
	RenderPostAuthorImage = 0x400,
	SmallImageSizePreferred = 0x800,
	PersistToPublishedFeed = 0x1000,
	PersistToCache = 0x2000,
	IsNotification = 0x4000,
	CanFollowUp = 0x8000
}
