using System;
using System.Security.Permissions;
using System.Web;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Indicates a property that should be processed.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AttributeUsage(AttributeTargets.Property, AllowMultiple = false)]
public sealed class ManagedLinkAttribute : Attribute
{
	private bool m_fixup;

	private bool m_convertServerLinksToRelative;

	/// <summary>Gets or sets a value that determines if the link should be fixed.</summary>
	/// <returns>true if the link should be fixed; otherwise, false.</returns>
	public bool Fixup
	{
		get
		{
			return m_fixup;
		}
		set
		{
			m_fixup = value;
		}
	}

	public bool ConvertServerLinksToRelative
	{
		get
		{
			return m_convertServerLinksToRelative;
		}
		set
		{
			m_convertServerLinksToRelative = value;
		}
	}

	public ManagedLinkAttribute()
	{
		m_fixup = true;
		m_convertServerLinksToRelative = true;
	}
}
