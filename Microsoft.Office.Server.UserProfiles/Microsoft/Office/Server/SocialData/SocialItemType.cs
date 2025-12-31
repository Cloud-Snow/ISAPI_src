using System;

namespace Microsoft.Office.Server.SocialData;

[Flags]
internal enum SocialItemType : ulong
{
	None = 0uL,
	Tag = 1uL,
	NoteBoard = 2uL,
	Rating = 4uL
}
