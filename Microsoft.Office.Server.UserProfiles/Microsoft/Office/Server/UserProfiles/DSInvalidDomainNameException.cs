using System;

namespace Microsoft.Office.Server.UserProfiles;

internal class DSInvalidDomainNameException : Microsoft.Office.Server.UserProfiles.DSException
{
	public DSInvalidDomainNameException(string msg)
		: base(msg)
	{
	}

	public DSInvalidDomainNameException(string msg, Exception e)
		: base(msg, e)
	{
	}
}
