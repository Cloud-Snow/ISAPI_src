namespace Microsoft.SharePoint.Portal.Search.PortalCrawl;

/// <summary>Obsolete.</summary>
public struct _PortalSite
{
	/// <summary>Obsolete.</summary>
	public string strSiteId;

	/// <summary>Obsolete.</summary>
	public string strPortalUrl;

	/// <summary>Obsolete.</summary>
	public string strPortalUrlLastModified;

	/// <summary>Obsolete.</summary>
	public int iLocale;

	/// <summary>Obsolete.</summary>
	public string strSiteName;

	public string strApplicationId;

	public string strPartitionId;

	/// <summary>Obsolete.</summary>
	/// <param name="p1"></param>
	/// <param name="p2"></param>
	public static bool operator !=(_PortalSite p1, _PortalSite p2)
	{
		return !(p1 == p2);
	}

	/// <summary>Obsolete.</summary>
	/// <param name="p1"></param>
	/// <param name="p2"></param>
	public static bool operator ==(_PortalSite p1, _PortalSite p2)
	{
		if (p1.iLocale != p2.iLocale || p1.strPortalUrl != p2.strPortalUrl || p1.strPortalUrlLastModified != p2.strPortalUrlLastModified || p1.strSiteId != p2.strSiteId || p1.strApplicationId != p2.strApplicationId || p1.strPartitionId != p2.strPartitionId || p1.strSiteName != p2.strSiteName)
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
		return this == (_PortalSite)obj;
	}
}
