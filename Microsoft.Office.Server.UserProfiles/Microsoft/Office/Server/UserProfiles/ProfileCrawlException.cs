using System;
using System.Reflection;
using System.Security.Permissions;

namespace Microsoft.Office.Server.UserProfiles;

internal class ProfileCrawlException : ApplicationException
{
	[FileIOPermission(SecurityAction.Assert, AllFiles = FileIOPermissionAccess.PathDiscovery)]
	public ProfileCrawlException(string Message)
		: base(Message)
	{
		base.Source = Assembly.GetAssembly(GetType()).GetName().Name;
	}

	[FileIOPermission(SecurityAction.Assert, AllFiles = FileIOPermissionAccess.PathDiscovery)]
	public ProfileCrawlException(string Message, Exception e)
		: base(Message, e)
	{
		base.Source = Assembly.GetAssembly(GetType()).GetName().Name;
	}
}
