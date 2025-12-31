using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Represents an upgrade exception.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPUpgradeException : Exception
{
	public SPUpgradeException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Upgrade.SPUpgradeException" /> class with the specified error message.</summary>
	/// <param name="msg">A string that contains the message.</param>
	public SPUpgradeException(string msg)
		: base(msg)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Upgrade.SPUpgradeException" /> class with the specified error message and root cause exception.</summary>
	/// <param name="msg">A string that contains the message.</param>
	/// <param name="rootCause">A System.Exception object that represents the exception.</param>
	public SPUpgradeException(string msg, Exception rootCause)
		: base(msg, rootCause)
	{
	}

	protected SPUpgradeException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
