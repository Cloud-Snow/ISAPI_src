using System;

namespace Microsoft.SharePoint.Client.UserProfiles;

[Flags]
public enum ChangeTypes
{
	None = 0,
	Add = 1,
	Modify = 2,
	Remove = 4,
	Metadata = 8,
	All = 0xF
}
