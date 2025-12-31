using System;
using System.Collections.Generic;
using System.Web.UI.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

internal static class DashboardHelper
{
	internal static void PopulateFieldDropDown(DropDownList dd, Guid selectedValue, SPList list)
	{
		dd.Items.Clear();
		if (list == null)
		{
			return;
		}
		string text = selectedValue.ToString("D");
		dd.Items.Add(new ListItem(string.Empty, Guid.Empty.ToString("D")));
		SortedDictionary<string, ListItem> sortedDictionary = new SortedDictionary<string, ListItem>(StringComparer.CurrentCulture);
		foreach (SPField field in list.Fields)
		{
			if (!SharePointFilterUtil.IgnoreField(field) && field.Filterable && !sortedDictionary.ContainsKey(field.Title))
			{
				sortedDictionary.Add(field.Title, new ListItem(field.Title, field.Id.ToString("D")));
			}
		}
		foreach (ListItem value in sortedDictionary.Values)
		{
			dd.Items.Add(value);
		}
		if (!string.IsNullOrEmpty(text) && dd.Items.FindByValue(text) != null)
		{
			dd.SelectedValue = text;
		}
	}

	internal static string FindDataConnectionLibrary()
	{
		return FindList("0x010100629D00608F814dd6AC8A86903AEE72AA")?.DefaultViewUrl;
	}

	internal static string FindReportsLibraryUrl()
	{
		return FindList("0x01010058DDEB47312E4967BFC1576B96E8C3D4")?.DefaultViewUrl;
	}

	private static SPList FindList(string contentType)
	{
		SPContentTypeId contentTypeId = new SPContentTypeId(contentType);
		return FindList(contentTypeId);
	}

	private static SPList FindList(SPContentTypeId contentTypeId)
	{
		SPList sPList = null;
		foreach (SPList list in SPContext.Current.Web.Lists)
		{
			foreach (SPContentType contentType in list.ContentTypes)
			{
				if (contentType.Id.IsChildOf(contentTypeId))
				{
					sPList = list;
					break;
				}
			}
			if (sPList != null)
			{
				break;
			}
		}
		return sPList;
	}
}
