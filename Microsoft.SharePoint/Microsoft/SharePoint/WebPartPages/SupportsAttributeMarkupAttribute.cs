using System;
using System.Security.Permissions;
using System.Web;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Enables an appropriate Web Part to be serialized into page markup using standard control attribute markup.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AttributeUsage(AttributeTargets.Class, AllowMultiple = false)]
public sealed class SupportsAttributeMarkupAttribute : Attribute
{
	private bool _supportsAttributeMarkup;

	public bool SupportsAttributeMarkup => _supportsAttributeMarkup;

	/// <param name="supportsAttributeMarkup"></param>
	public SupportsAttributeMarkupAttribute(bool supportsAttributeMarkup)
	{
		_supportsAttributeMarkup = supportsAttributeMarkup;
	}

	public SupportsAttributeMarkupAttribute()
	{
		_supportsAttributeMarkup = true;
	}
}
