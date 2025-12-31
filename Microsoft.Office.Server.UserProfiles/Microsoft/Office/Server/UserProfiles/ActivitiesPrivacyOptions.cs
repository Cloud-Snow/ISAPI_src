using System;

namespace Microsoft.Office.Server.UserProfiles;

[Flags]
internal enum ActivitiesPrivacyOptions
{
	None = 0,
	FollowPerson = 1,
	FollowContent = 2,
	FollowTag = 4,
	TagItem = 8,
	BirthdayCelebration = 0x10,
	JobTitleChange = 0x20,
	WorkplaceAnniversary = 0x40,
	AskMeAboutUpdate = 0x80,
	NoteBoardPost = 0x100,
	RatingItem = 0x200,
	BlogPost = 0x400,
	DiscussionPost = 0x800,
	All = 0xFFF
}
