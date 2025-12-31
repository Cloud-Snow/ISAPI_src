using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents an exception that is thrown for invalid properties in a property bag. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPInvalidPropertyException : SPException
{
	private string m_PropertyName;

	/// <summary>Gets the name of the property for which the exception is thrown.</summary>
	/// <returns>A string that contains the name of the property.</returns>
	public string PropertyName => m_PropertyName;

	internal SPInvalidPropertyException(string strMessage, string strPropertyName)
		: base(strMessage)
	{
		m_PropertyName = strPropertyName;
	}
}
