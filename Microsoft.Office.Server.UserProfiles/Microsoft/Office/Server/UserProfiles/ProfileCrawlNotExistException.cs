using System;
using System.Reflection;
using System.Security.Permissions;

namespace Microsoft.Office.Server.UserProfiles;

internal class ProfileCrawlNotExistException : ApplicationException
{
	[FileIOPermission(SecurityAction.Assert, AllFiles = FileIOPermissionAccess.PathDiscovery)]
	public ProfileCrawlNotExistException(string Message)
		: base(Message)
	{
		base.Source = Assembly.GetAssembly(GetType()).GetName().Name;
	}

	[FileIOPermission(SecurityAction.Assert, AllFiles = FileIOPermissionAccess.PathDiscovery)]
	public ProfileCrawlNotExistException(string Message, Exception e)
		: base(Message, e)
	{
		base.Source = Assembly.GetAssembly(GetType()).GetName().Name;
	}
}
