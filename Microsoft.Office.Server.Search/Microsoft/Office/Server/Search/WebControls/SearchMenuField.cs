using System;
using System.ComponentModel;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.WebControls;

public class SearchMenuField : SPMenuField
{
	private PropertyDescriptor prefixHtmlPropertyDescriptor;

	private PropertyDescriptor suffixHtmlPropertyDescriptor;

	public string MenuPrefixHtmlField
	{
		get
		{
			object obj = base.ViewState["MenuPrefixHtmlField"];
			if (obj != null)
			{
				return (string)obj;
			}
			return string.Empty;
		}
		set
		{
			base.ViewState["MenuPrefixHtmlField"] = value;
			OnFieldChanged();
		}
	}

	public string MenuSuffixHtmlField
	{
		get
		{
			object obj = base.ViewState["MenuSuffixHtmlField"];
			if (obj != null)
			{
				return (string)obj;
			}
			return string.Empty;
		}
		set
		{
			base.ViewState["MenuSuffixHtmlField"] = value;
			OnFieldChanged();
		}
	}

	protected override DataControlField CreateField()
	{
		return new SearchMenuField();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void InitializeCell(DataControlFieldCell cell, DataControlCellType cellType, DataControlRowState rowState, int rowIndex)
	{
		base.InitializeCell(cell, cellType, rowState, rowIndex);
		if (cellType != DataControlCellType.DataCell || (rowState & DataControlRowState.Insert) != DataControlRowState.Normal || string.IsNullOrEmpty(MenuPrefixHtmlField))
		{
			return;
		}
		foreach (Control control in cell.Controls)
		{
			if (control is Microsoft.SharePoint.WebControls.Menu menu)
			{
				menu.DataBinding += SearchDataBindingEventHandler;
			}
		}
	}

	private void SearchDataBindingEventHandler(object sender, EventArgs e)
	{
		Microsoft.SharePoint.WebControls.Menu menu = (Microsoft.SharePoint.WebControls.Menu)sender;
		if (menu.NamingContainer == null)
		{
			throw new InvalidOperationException("No naming container");
		}
		object dataItem = DataBinder.GetDataItem(menu.NamingContainer);
		if (dataItem == null)
		{
			throw new InvalidOperationException("Data Item not found");
		}
		if (prefixHtmlPropertyDescriptor == null)
		{
			PropertyDescriptorCollection properties = TypeDescriptor.GetProperties(dataItem);
			prefixHtmlPropertyDescriptor = Microsoft.Office.Server.Search.WebControls.DataBindingControlUtilities.GetProperty(properties, MenuPrefixHtmlField);
		}
		if (suffixHtmlPropertyDescriptor == null)
		{
			PropertyDescriptorCollection properties2 = TypeDescriptor.GetProperties(dataItem);
			suffixHtmlPropertyDescriptor = Microsoft.Office.Server.Search.WebControls.DataBindingControlUtilities.GetProperty(properties2, MenuSuffixHtmlField);
		}
		string empty = string.Empty;
		if (prefixHtmlPropertyDescriptor != null)
		{
			empty = Microsoft.Office.Server.Search.WebControls.DataBindingControlUtilities.GetPropertyValue(dataItem, prefixHtmlPropertyDescriptor.Name);
			menu.PrefixHtml = empty;
		}
		string empty2 = string.Empty;
		if (suffixHtmlPropertyDescriptor != null)
		{
			empty2 = Microsoft.Office.Server.Search.WebControls.DataBindingControlUtilities.GetPropertyValue(dataItem, suffixHtmlPropertyDescriptor.Name);
			menu.SuffixHtml = empty2;
		}
	}
}
