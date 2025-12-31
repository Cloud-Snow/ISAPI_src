namespace Microsoft.SharePoint.Portal.WebControls;

public struct CategoryGroup
{
	public string Title;

	public int Order;

	public int CatId;

	/// <param name="p1"></param>
	/// <param name="p2"></param>
	public static bool operator !=(CategoryGroup p1, CategoryGroup p2)
	{
		return !(p1 == p2);
	}

	/// <param name="p1"></param>
	/// <param name="p2"></param>
	public static bool operator ==(CategoryGroup p1, CategoryGroup p2)
	{
		if (p1.Title != p2.Title || p1.Order != p2.Order || p1.CatId != p2.CatId)
		{
			return false;
		}
		return true;
	}

	public override int GetHashCode()
	{
		return base.GetHashCode();
	}

	/// <param name="obj"></param>
	public override bool Equals(object obj)
	{
		return this == (CategoryGroup)obj;
	}
}
