using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

[ClientCallableType]
[Flags]
public enum UserSharingCapabilities
{
	None = 0,
	CanShareInternally = 1,
	CanShareExternally = 2,
	CanUseReadonlyLink = 4,
	CanManageReadonlyLink = 8,
	CanUseReadWriteLink = 0x10,
	CanManageReadWriteLink = 0x20,
	CanUseOrganizationReadonlyLink = 0x40,
	CanManageOrganizationReadonlyLink = 0x80,
	CanUseOrganizationReadWriteLink = 0x100,
	CanManageOrganizationReadWriteLink = 0x200
}
