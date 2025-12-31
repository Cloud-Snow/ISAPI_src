using System.Collections.Generic;

namespace Microsoft.Office.Server.Microfeed;

internal class MicroBlogEntityComparer : IEqualityComparer<MicroBlogEntity>
{
	public bool Equals(MicroBlogEntity x, MicroBlogEntity y)
	{
		if (x.IsUser(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No) && y.IsUser(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
		{
			return x.AccountName == y.AccountName;
		}
		if (x.IsContent(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No) && y.IsContent(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
		{
			if (x.SiteID == y.SiteID && x.WebID == y.WebID)
			{
				return x.UniqueID == y.UniqueID;
			}
			return false;
		}
		return false;
	}

	public int GetHashCode(MicroBlogEntity obj)
	{
		return obj.AccountName.GetHashCode();
	}
}
