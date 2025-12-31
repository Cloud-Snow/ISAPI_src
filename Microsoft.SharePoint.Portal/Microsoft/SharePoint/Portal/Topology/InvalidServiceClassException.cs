using System;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class InvalidServiceClassException : Exception
{
	private string m_Message;

	private Guid m_ActualClassId = Guid.Empty;

	private Guid m_ExpectedClassId = Guid.Empty;

	/// <summary>Obsolete.</summary>
	/// <returns>The actual class ID that caused the exception.</returns>
	public Guid ActualClassId => m_ActualClassId;

	/// <summary>Obsolete.</summary>
	/// <returns>The expected service class ID.</returns>
	public Guid ExpectedClassId => m_ExpectedClassId;

	/// <summary>Obsolete.</summary>
	/// <returns>An error message that reports the actual and expected service class ID values.</returns>
	public override string Message => m_Message;

	internal InvalidServiceClassException(Guid actualClassId, Guid expectedClassId)
	{
		m_ActualClassId = actualClassId;
		m_ExpectedClassId = expectedClassId;
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.AppendFormat("Invalid service class '{0}'. Expected class '{1}'", actualClassId, expectedClassId);
		m_Message = stringBuilder.ToString();
	}
}
