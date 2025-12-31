using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.SiteDirectory;

/// <summary>Represents the exception that is thrown by the broken links checker.</summary>
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class LinksCheckerException : Exception
{
	/// <summary>Creates an instance of the exception.</summary>
	public LinksCheckerException()
	{
	}

	/// <summary>Creates an instance of the exception.</summary>
	/// <param name="message"></param>
	public LinksCheckerException(string message)
		: base(message)
	{
	}

	/// <summary>Creates an instance of the exception.</summary>
	/// <param name="s"></param>
	/// <param name="inner"></param>
	public LinksCheckerException(string s, Exception inner)
		: base(s, inner)
	{
	}

	/// <summary>Creates an instance of the exception.</summary>
	/// <param name="si"></param>
	/// <param name="sc"></param>
	protected LinksCheckerException(SerializationInfo si, StreamingContext sc)
		: base(si, sc)
	{
	}
}
