using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Provides a definition for an attribute that can be used to define an owner for a specific class.</summary>
[AttributeUsage(AttributeTargets.Class)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class OwnerAttribute : Attribute
{
	private string m_strOwner;

	/// <summary>Gets a string that contains the name of the owner.</summary>
	/// <returns>A string that contains the name of the owner.</returns>
	public string Owner => m_strOwner;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Upgrade.OwnerAttribute" /> class, based on the specified owner.</summary>
	/// <param name="owner">A string that contains the name of the owner.</param>
	public OwnerAttribute(string owner)
	{
		m_strOwner = owner;
	}
}
