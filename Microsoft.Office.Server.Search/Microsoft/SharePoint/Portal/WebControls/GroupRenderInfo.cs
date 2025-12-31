using System.Collections;

namespace Microsoft.SharePoint.Portal.WebControls;

internal class GroupRenderInfo
{
	internal int index;

	internal Microsoft.SharePoint.Portal.WebControls.GroupKeyInfo gki;

	internal int cTotalNumberOfItems;

	internal int cTotalPreviewedItems;

	internal bool bIgnorePreviewLimit;

	internal string strHTMLGroupTitle;

	internal int iHighestIndex;

	internal int iLowestIndex;

	internal ArrayList rgItems;

	internal GroupRenderInfo()
	{
		index = -1;
		cTotalNumberOfItems = 0;
		strHTMLGroupTitle = string.Empty;
		iHighestIndex = (iLowestIndex = -1);
		gki = new Microsoft.SharePoint.Portal.WebControls.GroupKeyInfo();
		rgItems = new ArrayList();
		bIgnorePreviewLimit = false;
	}

	internal void AddOneItem(int iIndexOfRItem, bool fInsert)
	{
		if (cTotalNumberOfItems == 0)
		{
			iHighestIndex = iIndexOfRItem;
		}
		cTotalNumberOfItems++;
		if (fInsert)
		{
			rgItems.Insert(0, iIndexOfRItem);
		}
		else
		{
			rgItems.Add(iIndexOfRItem);
		}
		if (iLowestIndex > iIndexOfRItem)
		{
			iLowestIndex = iIndexOfRItem;
		}
	}
}
