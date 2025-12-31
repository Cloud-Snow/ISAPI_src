using System;

namespace Microsoft.SharePoint.Portal.Search.PortalCrawl;

/// <summary>Obsolete.</summary>
public struct _PortalItem
{
	/// <summary>Obsolete.</summary>
	public string ID;

	/// <summary>Obsolete.</summary>
	public DateTime LastModified;

	/// <summary>Obsolete.</summary>
	/// <param name="p1"></param>
	/// <param name="p2"></param>
	public static bool operator !=(_PortalItem p1, _PortalItem p2)
	{
		return !(p1 == p2);
	}

	/// <summary>Obsolete.</summary>
	/// <param name="p1"></param>
	/// <param name="p2"></param>
	public static bool operator ==(_PortalItem p1, _PortalItem p2)
	{
		if (p1.ID != p2.ID || p1.LastModified != p2.LastModified)
		{
			return false;
		}
		return true;
	}

	/// <summary>Obsolete.</summary>
	public override int GetHashCode()
	{
		return base.GetHashCode();
	}

	/// <summary>Obsolete.</summary>
	/// <param name="obj"></param>
	public override bool Equals(object obj)
	{
		return this == (_PortalItem)obj;
	}
}
