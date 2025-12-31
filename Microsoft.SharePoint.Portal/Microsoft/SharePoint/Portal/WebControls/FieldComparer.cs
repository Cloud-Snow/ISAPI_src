using System.Collections;
using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.SharePoint.Portal.WebControls;

internal class FieldComparer : IComparer
{
	public int Compare(object x, object y)
	{
		string localizedName = BdcUtility.GetLocalizedName((IField)x);
		string localizedName2 = BdcUtility.GetLocalizedName((IField)y);
		return localizedName.CompareTo(localizedName2);
	}
}
