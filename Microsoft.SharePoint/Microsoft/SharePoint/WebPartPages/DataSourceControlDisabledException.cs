using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>This class and its members are reserved for internal use and are not intended to be used directly from your code.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class DataSourceControlDisabledException : SPException
{
	/// <summary>Reserved for internal use only.</summary>
	public DataSourceControlDisabledException()
	{
	}

	/// <summary>Reserved for internal use only.</summary>
	/// <param name="s"></param>
	public DataSourceControlDisabledException(string s)
		: base(s)
	{
	}

	/// <summary>Reserved for internal use only.</summary>
	/// <param name="info"></param>
	/// <param name="context"></param>
	public DataSourceControlDisabledException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}

	/// <summary>Reserved for internal use only.</summary>
	/// <param name="s"></param>
	/// <param name="inner"></param>
	public DataSourceControlDisabledException(string s, Exception inner)
		: base(s, inner)
	{
	}
}
