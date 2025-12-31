using System;
using System.Reflection;
using System.Security.Permissions;

namespace Microsoft.Office.Server.UserProfiles;

internal class DSException : ApplicationException
{
	public DSException(string msg)
		: this(msg, null)
	{
	}

	[FileIOPermission(SecurityAction.Assert, AllFiles = FileIOPermissionAccess.PathDiscovery)]
	public DSException(string msg, Exception e)
		: base(msg, e)
	{
		base.Source = Assembly.GetAssembly(GetType()).GetName().Name;
	}
}
