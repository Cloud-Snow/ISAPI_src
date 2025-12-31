using System;
using System.Collections.Specialized;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public abstract class BasePageSettingsPage : BaseListItemPublishingPage
{
	protected const string RootFolder = "RootFolder";

	protected Label parentUrlLabel;

	protected DropDownListWithDetails pageTemplatePicker;

	protected string PageListRoot => "/" + base.CurrentPublishingWeb.PagesList.RootFolder.Url + "/";

	internal abstract PageLayout[] GetAvailableLayouts();

	internal override void LoadValues()
	{
		SetParentUrlLabel();
		LoadLayoutValues();
	}

	internal void SetParentUrlLabel()
	{
		string text = PageListRoot;
		NameValueCollection queryString = HttpContext.Current.Request.QueryString;
		string text2 = queryString.Get("RootFolder");
		checked
		{
			if (!string.IsNullOrEmpty(text2))
			{
				text2 = CommonUtilities.EnsureUrlStartsAndEndsWithSlash(text2);
				int num = text2.IndexOf(text, StringComparison.CurrentCulture);
				if (num >= 0 && num < text2.Length - 1)
				{
					text = text2.Substring(num + 1);
				}
			}
			parentUrlLabel.Text = SPHttpUtility.HtmlEncode(text);
		}
	}

	internal virtual void LoadLayoutValues()
	{
		PageLayout[] availableLayouts = GetAvailableLayouts();
		pageTemplatePicker.DataList = DropDownListWithDetails.ItemInfo.PopulateDataList(availableLayouts, base.Site);
	}

	internal PageLayout GetCurrentlySelectedLayout()
	{
		int layoutItemId = Convert.ToInt32(pageTemplatePicker.SelectedValue, CultureInfo.InvariantCulture);
		return FindLayoutById(layoutItemId);
	}

	internal void SetCurrentLayoutInUI(PageLayout layout)
	{
		pageTemplatePicker.SetSelectionByValue(layout.ListItem.ID.ToString(CultureInfo.InvariantCulture));
	}

	internal PageLayout FindLayoutById(int layoutItemId)
	{
		SPList catalog = base.CurrentPublishingWeb.Web.Site.RootWeb.GetCatalog(SPListTemplateType.MasterPageCatalog);
		SPListItem itemById = catalog.GetItemById(layoutItemId);
		if (itemById != null)
		{
			return new PageLayout(itemById);
		}
		return null;
	}

	internal static bool HandlePageNameExceptions(SPException exception)
	{
		bool result = false;
		if (exception.ErrorCode == -2130575257)
		{
			result = true;
			throw new SPException(Resources.GetString("ErrorPageAlreadyExists"));
		}
		if (exception.ErrorCode == -2130575312 || exception.ErrorCode == -2130245264)
		{
			result = true;
			throw new SPException(Resources.GetString("ErrorInvalidCharactersInPageName"));
		}
		return result;
	}
}
