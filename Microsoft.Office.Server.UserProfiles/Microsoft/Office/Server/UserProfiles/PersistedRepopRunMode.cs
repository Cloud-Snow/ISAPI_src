using System;
using System.Runtime.InteropServices;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.UserProfiles;

[Guid("A7F29C44-7C66-43EA-A26F-7D1B21C6858D")]
internal class PersistedRepopRunMode : SPPersistedObject
{
	[Persisted]
	internal bool ShouldRun;

	public PersistedRepopRunMode()
	{
	}

	internal PersistedRepopRunMode(string name, SPPersistedObject parent)
		: base(name, parent)
	{
	}

	internal PersistedRepopRunMode(string name, SPPersistedObject parent, Guid id)
		: base(name, parent, id)
	{
	}
}
