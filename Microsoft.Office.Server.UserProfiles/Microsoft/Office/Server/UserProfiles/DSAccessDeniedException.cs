using System;

namespace Microsoft.Office.Server.UserProfiles;

internal class DSAccessDeniedException : Microsoft.Office.Server.UserProfiles.DSException
{
	public DSAccessDeniedException(string msg)
		: this(msg, null)
	{
	}

	public DSAccessDeniedException(string msg, Exception e)
		: base(msg, e)
	{
	}
}
