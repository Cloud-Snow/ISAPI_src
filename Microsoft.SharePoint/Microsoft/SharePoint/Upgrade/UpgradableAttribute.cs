using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Represents a class that can participate in the Windows SharePoint Services extensible upgrade infrastructure.</summary>
[AttributeUsage(AttributeTargets.Class)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class UpgradableAttribute : Attribute
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Upgrade.UpgradableAttribute" /> class.</summary>
	public UpgradableAttribute()
	{
	}
}
