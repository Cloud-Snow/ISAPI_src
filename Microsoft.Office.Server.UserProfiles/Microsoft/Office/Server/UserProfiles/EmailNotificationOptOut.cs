using System;

namespace Microsoft.Office.Server.UserProfiles;

[Flags]
internal enum EmailNotificationOptOut
{
	None = 0,
	Noteboard = 1,
	AddColleagues = 2,
	Suggestion = 4,
	Mention = 8,
	ReplyToMe = 0x10,
	ReplyToReply = 0x20,
	ReplyToDiscussions = 0x40,
	All = 0x7E
}
