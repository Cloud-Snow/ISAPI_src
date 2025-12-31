using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SpListFilterWebPart : MultiValuedUserInputFilterWebPart
{
	private PersistableSharePointUri listUri;

	private Guid valueFieldGuid;

	private Guid descriptionFieldGuid;

	private Guid viewGuid;

	private SpListFilterValuesPicker picker;

	[Browsable(false)]
	[WebPartStorage(Storage.None)]
	protected override bool AutoPostBack
	{
		get
		{
			EnsureChildControls();
			return picker.AutoPostBack;
		}
		set
		{
			EnsureChildControls();
			picker.AutoPostBack = value;
		}
	}

	[ManagedLink]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	[WebPartStorage(Storage.Shared)]
	public string ListUrl
	{
		get
		{
			if (listUri != null)
			{
				return listUri.PersistableUrl.ToString();
			}
			return string.Empty;
		}
		set
		{
			listUri = PersistableSharePointUri.Create(value);
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	[WebPartStorage(Storage.Shared)]
	public Guid ValueFieldGuid
	{
		get
		{
			return valueFieldGuid;
		}
		set
		{
			valueFieldGuid = value;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	[WebPartStorage(Storage.Shared)]
	public Guid ViewGuid
	{
		get
		{
			return viewGuid;
		}
		set
		{
			viewGuid = value;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	[WebPartStorage(Storage.Shared)]
	public Guid DescriptionFieldGuid
	{
		get
		{
			return descriptionFieldGuid;
		}
		set
		{
			descriptionFieldGuid = value;
		}
	}

	public override bool FilterConfigured
	{
		get
		{
			if (listUri != null && valueFieldGuid != Guid.Empty)
			{
				return base.FilterConfigured;
			}
			return false;
		}
	}

	protected override string UpdateSelectedValuesScript
	{
		get
		{
			EnsureChildControls();
			return picker.UpdatePickerValuesScriptFunction;
		}
	}

	public override void ClearCachedState()
	{
		EnsureChildControls();
		picker.SelectedItems.Clear();
		base.ClearCachedState();
	}

	internal static SPView GetSelectedView(SPList list, Guid viewId)
	{
		foreach (SPView view in list.Views)
		{
			if (view.ID == viewId)
			{
				return view;
			}
		}
		return null;
	}

	protected override void AddCustomEditorControls(ICustomEditorPart customEditorPart)
	{
		base.AddCustomEditorControls(customEditorPart);
		ControlCollection controlCollection = customEditorPart.EnsureGrouping(string.Empty);
		ListUrlEditor listUrlEditor = new ListUrlEditor();
		ListViewEditor listViewEditor = new ListViewEditor(listUrlEditor);
		controlCollection.Add(listUrlEditor);
		controlCollection.Add(listViewEditor);
		controlCollection.Add(new ListValueColumnEditor(listViewEditor));
		controlCollection.Add(new ListDescriptionColumnEditor(listViewEditor));
		ControlCollection controlCollection2 = customEditorPart.EnsureGrouping(StringResourceManager.GetString(LocStringId.Filters_AdvancedFilterOptionsCategoryLabel));
		controlCollection2.Add(new DefaultValueEditor());
		controlCollection2.Add(new ShowEmptyEditor());
		controlCollection2.Add(new AllowMultipleSelectionsEditor());
	}

	protected override string[] GetUserSelectedValues()
	{
		EnsureChildControls();
		return FilterValues.PairsToValues(picker.SelectedItems);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		picker = new SpListFilterValuesPicker();
		picker.ID = "SpListPicker";
		picker.OnValueChangedClientScript = "SetApplyFiltersToActiveIfPresent();";
		base.Controls.Add(picker);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		EnsureChildControls();
		if (FilterConfigured)
		{
			picker.Width = base.FilterMainControlWidth;
			SpListFilterValuesPickerContext configuration = picker.Configuration;
			configuration.ListUrl = listUri.AlternateAccessUrl.ToString();
			configuration.ViewGuid = ViewGuid;
			configuration.ValueFieldGuid = ValueFieldGuid;
			configuration.DescriptionFieldGuid = DescriptionFieldGuid;
			configuration.ShowEmptyValue = ShowEmptyValue;
			configuration.MultiValue = AllowMultipleSelections;
			EnsureDefaultPickerValues(picker.SelectedItems);
		}
		base.OnPreRender(e);
	}

	protected override ResolutionResult GetResolutionValueProvider(out ResolutionValueProvider provider)
	{
		provider = null;
		SPSite site;
		SPList listFromUrl = GetListFromUrl(ListUrl, out site);
		if (listFromUrl == null)
		{
			return ResolutionResult.Error;
		}
		try
		{
			Guid displayGuid = DescriptionFieldGuid;
			if (displayGuid == Guid.Empty)
			{
				displayGuid = ValueFieldGuid;
			}
			SPField valueField = listFromUrl.Fields[ValueFieldGuid];
			SPField displayField = listFromUrl.Fields[displayGuid];
			SPView selectedView = GetSelectedView(listFromUrl, ViewGuid);
			IEnumerable enumerable = null;
			if (selectedView == null)
			{
				SPField[] fields = ((valueField != displayField) ? new SPField[2] { valueField, displayField } : new SPField[1] { valueField });
				enumerable = GetListItems(listFromUrl, fields);
			}
			else
			{
				enumerable = listFromUrl.GetItems(selectedView);
			}
			IEnumerator e = enumerable.GetEnumerator();
			provider = delegate(out string value, out string description)
			{
				if (e.MoveNext())
				{
					SPListItem sPListItem = (SPListItem)e.Current;
					value = valueField.GetFieldValueAsText(sPListItem[ValueFieldGuid]);
					description = displayField.GetFieldValueAsText(sPListItem[displayGuid]);
					return true;
				}
				value = (description = null);
				return false;
			};
			return ResolutionResult.Success;
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(930642540u, ULSCat.msoulscat_SPS_BusinessData, ex);
			return ResolutionResult.Error;
		}
		finally
		{
			site.Close();
		}
	}

	internal static List<SPListItem> GetListItems(SPList kpiList, params SPField[] fields)
	{
		if (kpiList == null)
		{
			return null;
		}
		List<SPListItem> list = new List<SPListItem>();
		if (kpiList.ItemCount >= 0)
		{
			SPQuery sPQuery = new SPQuery();
			StringBuilder stringBuilder = new StringBuilder();
			foreach (SPField sPField in fields)
			{
				stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "<FieldRef Name=\"{0}\"/>", new object[1] { sPField.InternalName }));
			}
			sPQuery.ViewFields = stringBuilder.ToString();
			sPQuery.RowLimit = 200u;
			sPQuery.ViewAttributes = "Scope=\"Recursive\"";
			string query = "<OrderBy Override=\"TRUE\"><FieldRef Name=\"ID\"/></OrderBy>";
			sPQuery.Query = query;
			int num = 200;
			while (num == 200)
			{
				SPListItemCollection items = kpiList.GetItems(sPQuery);
				sPQuery.ListItemCollectionPosition = items.ListItemCollectionPosition;
				foreach (SPListItem item in items)
				{
					list.Add(item);
				}
				num = items.Count;
			}
		}
		return list;
	}

	protected override string SerializeConfiguration()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("ListUrl=" + ListUrl + ";");
		stringBuilder.Append(string.Concat("DescriptionFieldGuid=", DescriptionFieldGuid, ";"));
		stringBuilder.Append(string.Concat("ValueFieldGuid=", ValueFieldGuid, ";"));
		return stringBuilder.ToString();
	}

	internal static SPList GetListFromUrl(string url, out SPSite site)
	{
		site = null;
		SPList sPList = null;
		Exception ex = null;
		if (!string.IsNullOrEmpty(url))
		{
			SPWeb sPWeb = null;
			try
			{
				PersistableSharePointUri persistableSharePointUri = PersistableSharePointUri.Create(url);
				site = new SPSite(persistableSharePointUri.AlternateAccessUrl.ToString());
				sPWeb = site.OpenWeb();
				try
				{
					sPList = sPWeb.GetList(url);
				}
				catch (Exception ex2)
				{
					ex = ex2;
					try
					{
						sPList = sPWeb.GetListFromUrl(url);
					}
					catch
					{
						object obj2 = sPWeb.GetObject(url);
						if (obj2 != null)
						{
							if (obj2 is SPList)
							{
								sPList = (SPList)obj2;
							}
							else if (obj2 is SPFolder)
							{
								sPList = sPWeb.Lists[((SPFolder)obj2).ContainingDocumentLibrary];
							}
							else if (obj2 is SPListItem)
							{
								sPList = ((SPListItem)obj2).ParentList;
							}
							else if (obj2 is SPFile)
							{
								sPList = ((SPFile)obj2).Item.ParentList;
							}
						}
					}
				}
			}
			catch (Exception ex3)
			{
				ex = ex3;
			}
			if (sPList == null)
			{
				if (site != null)
				{
					site.Close();
					site = null;
				}
				string text = "Could not get the list for URL " + url;
				if (ex != null)
				{
					text = text + " -- an exception occurred: " + ex.ToString();
				}
				ULS.SendTraceTag(930642541u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Monitorable, text);
			}
		}
		return sPList;
	}
}
