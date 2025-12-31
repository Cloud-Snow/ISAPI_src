namespace Microsoft.SharePoint.Portal.Search.PortalCrawl;

/// <summary>Obsolete.</summary>
public struct _PortalPropValue
{
	/// <summary>Obsolete.</summary>
	public string URI;

	/// <summary>Obsolete.</summary>
	public string Value;

	/// <summary>Obsolete.</summary>
	public string Type;

	/// <summary>Obsolete.</summary>
	public int Count;

	/// <summary>Obsolete.</summary>
	public bool UseLCID;

	/// <summary>Obsolete.</summary>
	public uint LCID;

	/// <summary>Obsolete.</summary>
	/// <param name="p1"></param>
	/// <param name="p2"></param>
	public static bool operator !=(_PortalPropValue p1, _PortalPropValue p2)
	{
		return !(p1 == p2);
	}

	/// <summary>Obsolete.</summary>
	/// <param name="p1"></param>
	/// <param name="p2"></param>
	public static bool operator ==(_PortalPropValue p1, _PortalPropValue p2)
	{
		if (p1.URI != p2.URI || p1.Value != p2.Value || p1.Type != p2.Type || p1.Count != p2.Count || p1.LCID != p2.LCID || p1.UseLCID != p2.UseLCID)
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
		return this == (_PortalPropValue)obj;
	}
}
