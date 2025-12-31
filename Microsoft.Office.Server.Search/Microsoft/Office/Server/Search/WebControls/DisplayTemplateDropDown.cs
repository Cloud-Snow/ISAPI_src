using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.WebControls;

public class DisplayTemplateDropDown : DropDownList
{
	internal const string DisplayTemplateCAMLQueryFormat = "<View Scope=\"RecursiveAll\">\r\n  <ViewFields>\r\n    <FieldRef Name=\"ID\"/>\r\n    <FieldRef Name=\"ManagedPropertyMapping\"/>\r\n    <FieldRef Name=\"CompatibleSearchDataTypes\"/>\r\n    <FieldRef Name=\"CompatibleManagedProperties\"/>\r\n    <FieldRef Name=\"Title\"/>\r\n  </ViewFields>\r\n  <Query>\r\n    <Where>\r\n      <And>\r\n        <Eq>\r\n          <FieldRef Name=\"TemplateHidden\" />\r\n          <Value Type=\"Boolean\">0</Value>\r\n        </Eq>\r\n        <And>\r\n          <Eq>\r\n            <FieldRef Name=\"DisplayTemplateLevel\" />\r\n            <Value Type=\"Text\">{0}</Value>\r\n          </Eq>\r\n          <Eq>\r\n            <FieldRef Name=\"TargetControlType\" />\r\n            <Value Type=\"Text\">{1}</Value>\r\n          </Eq>\r\n        </And>\r\n      </And>\r\n    </Where>\r\n\r\n    <OrderBy>\r\n      <FieldRef Name=\"Title\" Ascending=\"TRUE\"/>\r\n    </OrderBy>\r\n  </Query>\r\n  <RowLimit Paged=\"TRUE\">500</RowLimit>\r\n  <Aggregations Value=\"Off\" />\r\n</View>";

	public const string TemplateLevel_Filter = "Filter";

	public const string TemplateLevel_Item = "Item";

	public const string TemplateLevel_Control = "Control";

	public const string TargetControlType_CBS = "CBS";

	public const string TargetControlType_ContentWebParts = "Content Web Parts";

	public const string TargetControlType_Refinement = "Refinement";

	public const string TargetControlType_SearchResults = "SearchResults";

	public const string TargetControlType_SearchBox = "SearchBox";

	private string _targetControlType = "Content Web Parts";

	private string _templateLevel = "Item";

	private bool _includeSiteScopeTemplates = true;

	private static Guid ManagedPropertyMappingsFieldId = new Guid("a0dd6c22-0988-453e-b3e2-77479dc9f014");

	public string TemplateLevel
	{
		get
		{
			return _templateLevel;
		}
		set
		{
			_templateLevel = value;
		}
	}

	public string TargetControlType
	{
		get
		{
			return _targetControlType;
		}
		set
		{
			_targetControlType = value;
		}
	}

	public bool IncludeSiteScopeTemplates
	{
		get
		{
			return _includeSiteScopeTemplates;
		}
		set
		{
			_includeSiteScopeTemplates = value;
		}
	}

	public DisplayTemplateDropDown()
	{
	}

	public DisplayTemplateDropDown(string targetControlType, string templateLevel)
	{
		_targetControlType = targetControlType;
		_templateLevel = templateLevel;
	}

	internal bool FillTemplateDropDown(string currentlySelectedTemplate)
	{
		bool flag = false;
		SPListItemCollection applicableDisplayTemplates = GetApplicableDisplayTemplates(_targetControlType, _templateLevel);
		SPListItemCollection sPListItemCollection = null;
		if (IncludeSiteScopeTemplates)
		{
			sPListItemCollection = GetApplicableDisplayTemplates(_targetControlType, _templateLevel, querySPWebScope: true);
		}
		SPListItemCollection sPListItemCollection2 = null;
		if (_targetControlType.Equals("Content Web Parts", StringComparison.OrdinalIgnoreCase))
		{
			sPListItemCollection2 = GetApplicableDisplayTemplates("CBS", _templateLevel);
		}
		Items.Clear();
		if (sPListItemCollection != null)
		{
			foreach (SPListItem item in sPListItemCollection)
			{
				ListItem dropListItem = GetDropListItem(item, useSPWebScope: true);
				string a = item[SPBuiltInFieldId.FileLeafRef] as string;
				if (dropListItem != null)
				{
					Items.Add(dropListItem);
					if (string.Equals(dropListItem.Value, currentlySelectedTemplate) || string.Equals(a, currentlySelectedTemplate + ".js"))
					{
						dropListItem.Selected = true;
						flag = true;
					}
				}
			}
		}
		if (sPListItemCollection2 != null)
		{
			foreach (SPListItem item2 in sPListItemCollection2)
			{
				ListItem dropListItem2 = GetDropListItem(item2, useSPWebScope: false);
				string a2 = item2[SPBuiltInFieldId.FileLeafRef] as string;
				if (dropListItem2 != null)
				{
					Items.Add(dropListItem2);
					if (string.Equals(dropListItem2.Value, currentlySelectedTemplate) || string.Equals(a2, currentlySelectedTemplate + ".js"))
					{
						dropListItem2.Selected = true;
						flag = true;
					}
				}
			}
		}
		if (applicableDisplayTemplates != null)
		{
			foreach (SPListItem item3 in applicableDisplayTemplates)
			{
				ListItem dropListItem3 = GetDropListItem(item3, useSPWebScope: false);
				string a3 = item3[SPBuiltInFieldId.FileLeafRef] as string;
				if (dropListItem3 != null)
				{
					Items.Add(dropListItem3);
					if (string.Equals(dropListItem3.Value, currentlySelectedTemplate) || string.Equals(a3, currentlySelectedTemplate + ".js"))
					{
						dropListItem3.Selected = true;
						flag = true;
					}
				}
			}
		}
		if (!flag && !string.IsNullOrEmpty(currentlySelectedTemplate) && currentlySelectedTemplate.EndsWith(".js"))
		{
			ListItem listItem = new ListItem(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.CBS_DisplayTemplate_External), currentlySelectedTemplate);
			listItem.Selected = true;
			Items.Add(listItem);
		}
		return flag;
	}

	internal static SPListItemCollection GetApplicableDisplayTemplates(string targetControlType, string templateLevel)
	{
		return GetApplicableDisplayTemplates(targetControlType, templateLevel, querySPWebScope: false);
	}

	internal static SPListItemCollection GetApplicableDisplayTemplates(string targetControlType, string templateLevel, bool querySPWebScope)
	{
		SPList currentMasterpageGallery = GetCurrentMasterpageGallery(querySPWebScope);
		SPListItemCollection result = null;
		if (currentMasterpageGallery != null)
		{
			result = GetApplicableDisplayTemplatesFromGallery(targetControlType, templateLevel, currentMasterpageGallery);
		}
		return result;
	}

	internal static SPListItemCollection GetApplicableDisplayTemplatesFromGallery(string targetControlType, string templateLevel, SPList masterPageGallery)
	{
		SPField sPField = TryGetField(masterPageGallery, ManagedPropertyMappingsFieldId);
		SPListItemCollection result = null;
		if (sPField != null)
		{
			SPQuery sPQuery = new SPQuery();
			sPQuery.ViewXml = string.Format(CultureInfo.InvariantCulture, "<View Scope=\"RecursiveAll\">\r\n  <ViewFields>\r\n    <FieldRef Name=\"ID\"/>\r\n    <FieldRef Name=\"ManagedPropertyMapping\"/>\r\n    <FieldRef Name=\"CompatibleSearchDataTypes\"/>\r\n    <FieldRef Name=\"CompatibleManagedProperties\"/>\r\n    <FieldRef Name=\"Title\"/>\r\n  </ViewFields>\r\n  <Query>\r\n    <Where>\r\n      <And>\r\n        <Eq>\r\n          <FieldRef Name=\"TemplateHidden\" />\r\n          <Value Type=\"Boolean\">0</Value>\r\n        </Eq>\r\n        <And>\r\n          <Eq>\r\n            <FieldRef Name=\"DisplayTemplateLevel\" />\r\n            <Value Type=\"Text\">{0}</Value>\r\n          </Eq>\r\n          <Eq>\r\n            <FieldRef Name=\"TargetControlType\" />\r\n            <Value Type=\"Text\">{1}</Value>\r\n          </Eq>\r\n        </And>\r\n      </And>\r\n    </Where>\r\n\r\n    <OrderBy>\r\n      <FieldRef Name=\"Title\" Ascending=\"TRUE\"/>\r\n    </OrderBy>\r\n  </Query>\r\n  <RowLimit Paged=\"TRUE\">500</RowLimit>\r\n  <Aggregations Value=\"Off\" />\r\n</View>", new object[2] { templateLevel, targetControlType });
			try
			{
				result = masterPageGallery.GetItems(sPQuery);
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(825250u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "SPQuery Failed to retrieve search display templates from the masterpage gallery with error: {0}", ex.ToString());
			}
			catch (COMException ex2)
			{
				ULS.SendTraceTag(825251u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "SPQuery Failed to retrieve search display templates from the masterpage gallery with error: {0}", ex2.ToString());
			}
		}
		return result;
	}

	internal static SPList GetCurrentMasterpageGallery()
	{
		return GetCurrentMasterpageGallery(querySPWebScope: false);
	}

	internal static SPList GetCurrentMasterpageGallery(bool querySPWebScope)
	{
		SPList result = null;
		if (SPContext.Current != null && SPContext.Current.Site != null)
		{
			if (querySPWebScope && SPContext.Current.Web != null && !SPContext.Current.Web.IsRootWeb)
			{
				result = SPContext.Current.Web.GetCatalog(SPListTemplateType.MasterPageCatalog);
			}
			else if (!querySPWebScope)
			{
				result = SPContext.Current.Site.GetCatalog(SPListTemplateType.MasterPageCatalog);
			}
		}
		return result;
	}

	private ListItem GetDropListItem(SPListItem displayTemplate, bool useSPWebScope)
	{
		if (displayTemplate == null)
		{
			return null;
		}
		string text = (useSPWebScope ? SPUtility.WebRelativeUrlPrefix : SPUtility.SiteRelativeUrlPrefix);
		text += displayTemplate.Url;
		string text2 = TryGetStringFieldValue(displayTemplate, SPBuiltInFieldId.Title);
		if (string.IsNullOrEmpty(text2))
		{
			text2 = text;
		}
		ListItem listItem = new ListItem(text2, text);
		listItem.Attributes["PropertyMappings"] = GetPropertyMappings(displayTemplate);
		listItem.Attributes["CompatibleSearchDataTypes"] = GetCompatibleSearchDataTypes(displayTemplate);
		listItem.Attributes["CompatibleManagedProperties"] = GetCompatibleManagedProperties(displayTemplate);
		return listItem;
	}

	internal static string GetPropertyMappings(SPListItem displayTemplate)
	{
		return TryGetStringFieldValue(displayTemplate, new Guid("a0dd6c22-0988-453e-b3e2-77479dc9f014"));
	}

	internal static string GetCompatibleSearchDataTypes(SPListItem displayTemplate)
	{
		return TryGetStringFieldValue(displayTemplate, new Guid("dcb8e2a9-42d1-495f-9fda-4bf9c706bc46"));
	}

	internal static string GetCompatibleManagedProperties(SPListItem displayTemplate)
	{
		return TryGetStringFieldValue(displayTemplate, new Guid("bab0a619-d1ec-40d7-847b-3e4408080c17"));
	}

	internal static string TryGetStringFieldValue(SPListItem item, Guid fieldId)
	{
		string empty = string.Empty;
		try
		{
			empty = item[fieldId] as string;
			if (string.IsNullOrEmpty(empty))
			{
				empty = string.Empty;
			}
		}
		catch (ArgumentException)
		{
			empty = string.Empty;
		}
		return empty;
	}

	internal static SPField TryGetField(SPList list, Guid fieldId)
	{
		SPField sPField = null;
		try
		{
			return list.Fields[fieldId];
		}
		catch (ArgumentException)
		{
			return null;
		}
	}
}
