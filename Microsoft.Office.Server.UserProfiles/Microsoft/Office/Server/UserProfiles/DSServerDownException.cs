using System;

namespace Microsoft.Office.Server.UserProfiles;

internal class DSServerDownException : Microsoft.Office.Server.UserProfiles.DSException
{
	public DSServerDownException(string msg)
		: this(msg, null)
	{
	}

	public DSServerDownException(string msg, Exception e)
		: base(msg, e)
	{
	}
}
