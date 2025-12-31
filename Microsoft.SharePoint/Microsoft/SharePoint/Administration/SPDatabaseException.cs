using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a database exception that is thrown when Microsoft SQL Server returns an error of any kind, including errors that occur in Windows SharePoint Services business logic that is running in SQL Server.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPDatabaseException : Exception
{
	internal int ErrorCode => base.HResult;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPDatabaseException" /> class.</summary>
	/// <param name="message">A string containing the message that explains the reason for the exception.</param>
	public SPDatabaseException(string message)
		: base(message)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPDatabaseException" /> class.</summary>
	public SPDatabaseException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPDatabaseException" /> class based on the specified error string and exception.</summary>
	/// <param name="error">A string containing the message that explains the reason for the exception.</param>
	/// <param name="e">A System.Exception object that represents the cause of the exception.</param>
	public SPDatabaseException(string error, Exception e)
		: base(error, e)
	{
	}

	internal SPDatabaseException(string message, int hr)
		: base(message)
	{
		base.HResult = hr;
	}
}
