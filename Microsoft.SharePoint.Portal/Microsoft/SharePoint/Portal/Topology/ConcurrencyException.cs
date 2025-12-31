using System;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ConcurrencyException : DatabaseException
{
	private const string m_DefaultMessage = "Concurrency error.";

	private string m_Message;

	private Guid m_ObjectId = Guid.Empty;

	/// <summary>Obsolete.</summary>
	/// <returns>A GUID for the <see cref="N:Microsoft.SharePoint.Portal.Topology" /> object that raised the database concurrency exception.</returns>
	public Guid ObjectId => m_ObjectId;

	/// <summary>Obsolete.</summary>
	/// <returns>A string that describes the database concurrency exception.</returns>
	public override string Message => m_Message;

	internal ConcurrencyException()
		: this(null, 0, Guid.Empty, null)
	{
	}

	internal ConcurrencyException(Exception innerException)
		: this(null, 0, Guid.Empty, innerException)
	{
	}

	internal ConcurrencyException(string message)
		: this(message, 0, Guid.Empty, null)
	{
	}

	internal ConcurrencyException(string message, int number)
		: this(message, number, Guid.Empty, null)
	{
	}

	internal ConcurrencyException(string message, int number, Guid objectId)
		: this(message, number, objectId, null)
	{
	}

	internal ConcurrencyException(string message, int number, Guid objectId, Exception innerException)
		: base(null, number, innerException)
	{
		m_ObjectId = objectId;
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.AppendFormat("{0} ({1}) ({2})", (message == null) ? "Concurrency error." : message, number, objectId);
		m_Message = stringBuilder.ToString();
	}
}
