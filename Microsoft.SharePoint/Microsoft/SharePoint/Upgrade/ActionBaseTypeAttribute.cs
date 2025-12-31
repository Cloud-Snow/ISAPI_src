using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Provides a definition for an attribute that can be used to define the type of the base <see cref="T:Microsoft.SharePoint.Upgrade.SPAction" /> object for a particular sequence.</summary>
[AttributeUsage(AttributeTargets.Class)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ActionBaseTypeAttribute : Attribute
{
	private Type m_type;

	/// <summary>Gets the base type of the action.</summary>
	/// <returns>A System.Type object that represents the base type.</returns>
	public Type ActionBaseType => m_type;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Upgrade.ActionBaseTypeAttribute" /> class based on the specified system type.</summary>
	/// <param name="type">A System.Type object that represents the type.</param>
	public ActionBaseTypeAttribute(Type type)
	{
		m_type = type;
	}
}
