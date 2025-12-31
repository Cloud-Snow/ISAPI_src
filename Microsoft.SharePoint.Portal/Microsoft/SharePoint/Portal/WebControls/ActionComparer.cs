using System.Collections;
using System.Collections.Generic;
using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.SharePoint.Portal.WebControls;

internal class ActionComparer : IComparer, IComparer<IAction>
{
	public int Compare(object x, object y)
	{
		return Compare((IAction)x, (IAction)y);
	}

	public int Compare(IAction x, IAction y)
	{
		string localizedName = BdcUtility.GetLocalizedName(x);
		string localizedName2 = BdcUtility.GetLocalizedName(y);
		return localizedName.CompareTo(localizedName2);
	}
}
