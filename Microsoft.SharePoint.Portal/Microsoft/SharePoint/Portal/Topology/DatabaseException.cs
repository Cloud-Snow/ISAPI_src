using System;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class DatabaseException : Exception
{
	private const string m_DefaultMessage = "Data error.";

	private string m_Message;

	private int m_Number;

	/// <summary>Obsolete.</summary>
	/// <returns>An integer that reports the error number.</returns>
	public int Number => m_Number;

	/// <summary>Obsolete.</summary>
	/// <returns>A string that contains a description of the error condition.</returns>
	public override string Message => m_Message;

	/// <summary>Obsolete.</summary>
	/// <param name="message">The description of the exception.</param>
	public DatabaseException(string message)
		: this(message, 0, null)
	{
	}

	/// <summary>Obsolete.</summary>
	/// <param name="message">The description of the exception.</param>
	/// <param name="number">The error number associated with the exception.</param>
	public DatabaseException(string message, int number)
		: this(message, number, null)
	{
	}

	/// <summary>Obsolete.</summary>
	/// <param name="message">The description of the exception. </param>
	/// <param name="number">The error number associated with the exception.</param>
	/// <param name="innerException">The underlying exception that caused the DatabaseException exception to be thrown.</param>
	public DatabaseException(string message, int number, Exception innerException)
		: base(null, innerException)
	{
		m_Number = number;
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.AppendFormat("{0} ({1})", (message == null) ? "Data error." : message, number);
		m_Message = stringBuilder.ToString();
	}
}
