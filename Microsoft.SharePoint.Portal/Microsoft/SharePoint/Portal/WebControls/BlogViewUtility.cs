namespace Microsoft.SharePoint.Portal.WebControls;

internal class BlogViewUtility
{
	internal static SPList GetList(SPWeb web, SPListTemplateType type)
	{
		foreach (SPList list in web.Lists)
		{
			if (list.BaseTemplate == type)
			{
				return list;
			}
		}
		return null;
	}
}
