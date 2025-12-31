using System;

namespace Microsoft.SharePoint;

[Flags]
internal enum AzureContainerPermission
{
	Add = 1,
	List = 2,
	ProcessMessage = 4,
	Read = 8,
	Update = 0x10,
	Write = 0x20
}
