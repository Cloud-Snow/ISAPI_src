using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Represents a message header for an e-mail message.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPEmailHeader
{
	private string m_Name;

	private string m_Value;

	/// <summary>Gets the name of the e-mail message header.</summary>
	/// <returns>A string that contains the name.</returns>
	public string Name => m_Name;

	/// <summary>Gets the value of the e-mail message header.</summary>
	/// <returns>A string that contains the value.</returns>
	public string Value => m_Value;

	internal SPEmailHeader(string name, string val)
	{
		m_Name = name;
		m_Value = val;
	}
}
