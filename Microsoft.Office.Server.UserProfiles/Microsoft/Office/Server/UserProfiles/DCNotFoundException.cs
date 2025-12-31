using System;

namespace Microsoft.Office.Server.UserProfiles;

internal class DCNotFoundException : Microsoft.Office.Server.UserProfiles.DSException
{
	public DCNotFoundException(string msg)
		: base(msg)
	{
	}

	public DCNotFoundException(string msg, Exception e)
		: base(msg, e)
	{
	}
}
