using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace Microsoft.SharePoint.Internal;

[Guid("78d8b21f-87e3-43d1-9fbf-f2352722a49a")]
public static class SPKillSwitch
{
	public static bool IsActivated(Guid id, string lastModifiedDate, string label)
	{
		return false;
	}

	public static IReadOnlyCollection<Guid> GetActivatedKillSwitches()
	{
		return new Guid[0];
	}
}
