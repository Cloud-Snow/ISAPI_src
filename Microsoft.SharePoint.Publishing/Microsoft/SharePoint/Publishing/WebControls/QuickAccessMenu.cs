using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>User interface (UI) component that displays common actions that can be performed by authors in Microsoft SharePoint Foundation Publishing.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class QuickAccessMenu : WebControl
{
	private const string JavascriptHead = "javascript:";

	private const string SeparatorImage = "/_layouts/images/blank.gif";

	private string dataSourceId;

	private string separatorClass;

	/// <summary>The DataSource used to populate this control, with appropriate actions.</summary>
	/// <returns>A string that represents the DataSource that is used to generate the menus rendered on the page.</returns>
	public string DataSourceId
	{
		get
		{
			return dataSourceId;
		}
		set
		{
			dataSourceId = value;
		}
	}

	/// <summary>The SeparatorClass is the cascading style sheet (CSS) class that is applied to the SPAN tag placed between menus.</summary>
	/// <returns>A string that represents the CSS class that is applied to the SPAN tag between menus.</returns>
	public string SeparatorClass
	{
		get
		{
			return separatorClass;
		}
		set
		{
			separatorClass = value;
		}
	}

	/// <summary>Creates an instance of the QuickAccessMenu with no properties set.</summary>
	public QuickAccessMenu()
	{
		base.Attributes.Add("ControlType", GetType().Name);
	}

	/// <param name="e"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		if (FindControl(dataSourceId) is IHierarchicalDataSource hierarchicalDataSource)
		{
			HierarchicalDataSourceView hierarchicalView = hierarchicalDataSource.GetHierarchicalView("");
			IHierarchicalEnumerable hierarchicalEnumerable = hierarchicalView.Select();
			SortedList sortedList = new SortedList();
			foreach (object item in hierarchicalEnumerable)
			{
				ConsoleHierarchyData data = hierarchicalEnumerable.GetHierarchyData(item) as ConsoleHierarchyData;
				QuickAccessMenuButton quickAccessMenuButton = new QuickAccessMenuButton(data, item);
				try
				{
					if (quickAccessMenuButton != null)
					{
						sortedList.Add(quickAccessMenuButton.Sequence, quickAccessMenuButton);
					}
				}
				catch (ArgumentException)
				{
					ConsoleError currentError = new ConsoleError(Resources.GetFormattedString("ConsoleDuplicateSequenceErrorMessage", quickAccessMenuButton.ID, quickAccessMenuButton.Sequence.ToString(CultureInfo.InvariantCulture)));
					ConsoleUtilities.SetCurrentError(currentError);
				}
			}
			bool flag = true;
			foreach (object value in sortedList.Values)
			{
				if (value is QuickAccessMenuButton child)
				{
					if (!flag)
					{
						Controls.Add(new LiteralControl("</td><td class=ms-separator></td><td class=\"ms-consoletoolbar\">"));
					}
					else
					{
						Controls.Add(new LiteralControl("<table style=\"margin-left: 3px;\" cellpadding=\"2\" cellspacing=\"0\" border=\"0\" id=\"" + HttpEncodingUtility.HtmlAttributeEncode(ID) + "\" ><tr><td class=\"ms-consoletoolbar\">"));
					}
					Controls.Add(child);
					flag = false;
				}
			}
			if (!flag)
			{
				Controls.Add(new LiteralControl("</td></tr></table>"));
			}
		}
		base.OnPreRender(e);
	}
}
