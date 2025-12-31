using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class SpListFilterValuesPickerUI : ListFilterValuesPickerUIBase<SpListFilterValuesPickerContext>
{
	protected override void PopulateListItems()
	{
		base.SortItems = true;
		SPSite site;
		SPList listFromUrl = SpListFilterWebPart.GetListFromUrl(base.Configuration.ListUrl, out site);
		if (listFromUrl == null)
		{
			return;
		}
		using (site)
		{
			Guid guid = base.Configuration.DescriptionFieldGuid;
			if (guid == Guid.Empty)
			{
				guid = base.Configuration.ValueFieldGuid;
			}
			SPView sPView = SpListFilterWebPart.GetSelectedView(listFromUrl, base.Configuration.ViewGuid);
			try
			{
				SPField sPField = listFromUrl.Fields[base.Configuration.ValueFieldGuid];
				SPField sPField2 = listFromUrl.Fields[guid];
				if (sPView == null)
				{
					sPView = listFromUrl.DefaultView;
				}
				SPQuery sPQuery = new SPQuery(sPView);
				sPQuery.ViewFields = "<FieldRef Name=\"" + sPField.InternalName + "\"/><FieldRef Name=\"" + sPField2.InternalName + "\"/>";
				sPQuery.Folder = KPIHelper.GetFolderFromURL(base.Configuration.ListUrl);
				sPQuery.DatesInUtc = true;
				sPQuery.RowLimit = 2000u;
				SPListItemCollection sPListItemCollection = listFromUrl.GetItems(sPQuery);
				foreach (SPListItem item in sPListItemCollection)
				{
					string text = sPField.GetFieldValueAsText(item[base.Configuration.ValueFieldGuid]);
					string text2 = sPField2.GetFieldValueAsText(item[guid]);
					if ((!string.IsNullOrEmpty(text) || !string.IsNullOrEmpty(text2)) && sPField is SPFieldUrl)
					{
						string[] array = PersonalSpaceGlobal.SplitUrlProperty(text);
						text = array[0];
						if (sPField == sPField2)
						{
							text2 = text;
						}
						else
						{
							string[] array2 = PersonalSpaceGlobal.SplitUrlProperty(text2);
							text2 = array2[0];
						}
					}
					AddListItem(text, text2);
				}
			}
			catch (ArgumentException)
			{
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.SharePointListFilter_ColumnNotFoundErrorMessage));
			}
			catch (NullReferenceException)
			{
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_SelectedViewNotExists_SpKpiError_Text));
			}
		}
	}

	protected override void PopulateUI()
	{
		if (base.Configuration.ShowEmptyValue)
		{
			AddListItem(null, StringResourceManager.GetString(LocStringId.Filters_EmptyValueLabel));
		}
		PopulateListItems();
		List<FilterValuePair> list = GetSortedItems();
		string[] array = FilterValues.PairsToValues(PreSelectedItems);
		if (array != null)
		{
			Array.Sort(array);
		}
		int num = 0;
		foreach (FilterValuePair item in list)
		{
			CheckBox checkBox = null;
			if (base.Configuration.MultiValue)
			{
				checkBox = new CheckBox();
			}
			else
			{
				checkBox = new RadioButton();
				((RadioButton)checkBox).GroupName = ClientID + "_grp";
			}
			checkBox.Attributes.Add("onclick", "OnItemClick(this)");
			checkBox.Text = SPHttpUtility.HtmlEncode(item.Description);
			string value = (string.IsNullOrEmpty(item.Value) ? FilterValues.EmptyValue : SPHttpUtility.UrlKeyValueEncode(item.Value));
			checkBox.InputAttributes.Add("filterValue", value);
			checkBox.LabelAttributes.Add("style", "padding-left:4px");
			checkBox.ID = num.ToString(CultureInfo.InvariantCulture);
			num = checked(num + 1);
			checkBox.Checked = array != null && Array.BinarySearch(array, item.Value) >= 0;
			if (string.IsNullOrEmpty(item.Value))
			{
				checkBox.Checked = array != null && Array.BinarySearch(array, null) >= 0;
			}
			if (checkBox.Checked)
			{
				SPPageContentManager.RegisterStartupScript(base.Page, GetType(), "Prepop" + num.ToString(CultureInfo.InvariantCulture), "clickedItems[clickedItems.length]=document.getElementById('" + checkBox.ClientID + "');");
			}
			AddCheckBox(checkBox);
		}
		if (list.Count == 0)
		{
			ShowWarningMessageAfterListItems();
		}
	}
}
