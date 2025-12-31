using System;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Runtime;

/// <summary>Provides a base class for all system filters in the Business Data Catalog.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SystemFilter : FilterBase
{
	/// <summary>Creates a SystemFilter object.</summary>
	/// <param name="fd">A FilterDescriptor object.</param>
	protected SystemFilter(FilterDescriptor fd)
		: base(fd)
	{
	}

	internal virtual void SetValue()
	{
	}
}
