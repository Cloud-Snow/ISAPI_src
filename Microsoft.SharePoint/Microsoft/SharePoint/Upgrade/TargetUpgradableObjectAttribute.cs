using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Provides a definition for an attribute that can be used to define the System.Type of the upgradeable object for a particular sequence. </summary>
[AttributeUsage(AttributeTargets.Class)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class TargetUpgradableObjectAttribute : Attribute
{
	private Type m_type;

	/// <summary>Gets the type of the upgradeable object.</summary>
	/// <returns>A System.Type object that represents the type.</returns>
	public Type TargetUpgradableObjectType => m_type;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Upgrade.TargetUpgradableObjectAttribute" /> class based on the specified type.</summary>
	/// <param name="type">A System.Type object that represents the type.</param>
	public TargetUpgradableObjectAttribute(Type type)
	{
		m_type = type;
	}
}
