using System;
using System.Configuration.Provider;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Security;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class LdapProviderException : ProviderException
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public LdapProviderException()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="msg"></param>
	public LdapProviderException(string msg)
		: this(msg, null)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="msg"></param>
	/// <param name="e"></param>
	public LdapProviderException(string msg, Exception e)
		: base(msg, e)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="i"></param>
	/// <param name="c"></param>
	protected LdapProviderException(SerializationInfo i, StreamingContext c)
		: base(i, c)
	{
	}
}
