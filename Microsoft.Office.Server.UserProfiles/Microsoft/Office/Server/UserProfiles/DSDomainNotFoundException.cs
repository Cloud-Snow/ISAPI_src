using System;

namespace Microsoft.Office.Server.UserProfiles;

internal class DSDomainNotFoundException : Microsoft.Office.Server.UserProfiles.DSException
{
	public DSDomainNotFoundException(string msg)
		: base(msg)
	{
	}

	public DSDomainNotFoundException(string msg, Exception e)
		: base(msg, e)
	{
	}
}
