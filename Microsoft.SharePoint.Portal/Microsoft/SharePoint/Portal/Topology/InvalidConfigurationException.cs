using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class InvalidConfigurationException : ApplicationException
{
	internal InvalidConfigurationException()
		: this(null)
	{
	}

	internal InvalidConfigurationException(Exception innerException)
		: base("The default configuration database setting is not defined.", innerException)
	{
	}
}
