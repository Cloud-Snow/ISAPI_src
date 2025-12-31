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
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>A user interface (UI) component that displays several actions that can be performed by authors in Microsoft SharePoint Foundation Publishing.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PublishingMenu : WebControl
{
	private const string JavascriptHead = "javascript:";

	private const string SeparatorImage = "/_layouts/images/blank.gif";

	private PublishingMenuDisplayStyle displayStyle;

	private string dataSourceId;

	private string text;

	private string navigateUrl;

	private string separatorClass;

	private string separatorString;

	private bool enableHoverClasses = true;

	private MenuFormat menuFormat;

	private MenuAlignment menuAlignment;

	/// <summary>Not used in the PublishingMenu class.</summary>
	public string Text
	{
		get
		{
			return text;
		}
		set
		{
			text = value;
		}
	}

	/// <summary>MenuAlignment for the menus contained within this PublishingMenu. Alignment can be Left, Right, or Default.</summary>
	public MenuAlignment MenuAlignment
	{
		get
		{
			return menuAlignment;
		}
		set
		{
			menuAlignment = value;
		}
	}

	/// <summary>Not used in the PublishingMenu class.</summary>
	public string NavigateUrl
	{
		get
		{
			return navigateUrl;
		}
		set
		{
			navigateUrl = value;
		}
	}

	/// <summary> Data source used to populate this control, including appropriate actions.</summary>
	/// <returns>A string that represents the data source used to generate the menus that are rendered on the page.</returns>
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

	/// <summary>Style in which the PublishingMenu will be displayed. SingleMenu style is not supported.</summary>
	/// <returns>A PublishingMenuDisplayStyle value that represents the style that will be used to render this PublishingMenu.</returns>
	public PublishingMenuDisplayStyle DisplayStyle
	{
		get
		{
			return displayStyle;
		}
		set
		{
			displayStyle = value;
		}
	}

	/// <summary>MenuFormat for the menus contained within this PublishingMenu.</summary>
	public MenuFormat MenuFormat
	{
		get
		{
			return menuFormat;
		}
		set
		{
			menuFormat = value;
		}
	}

	/// <summary>The cascading style sheet class that is applied to the span placed between menus.</summary>
	/// <returns>A string that represents the cascading style sheet (CSS) class that is applied to the SPAN tag between top-level menus.</returns>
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

	/// <summary>String that separates each menu item from the separator class.</summary>
	/// <returns>A string that represents the text that is rendered between each menu item displayed and the SPAN tag that separates it.</returns>
	public string SeparatorString
	{
		get
		{
			return separatorString;
		}
		set
		{
			separatorString = value;
		}
	}

	/// <summary>Gets or sets the value that indicates whether the menus should have hover-over styles.</summary>
	public bool EnableHoverClasses
	{
		get
		{
			return enableHoverClasses;
		}
		set
		{
			enableHoverClasses = value;
		}
	}

	/// <summary>Creates an instance of the PublishingMenu class with no properties set.</summary>
	public PublishingMenu()
	{
		base.Attributes.Add("ControlType", GetType().Name);
		menuAlignment = MenuAlignment.Left;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		if (FindControl(dataSourceId) is IHierarchicalDataSource hierarchicalDataSource)
		{
			HierarchicalDataSourceView hierarchicalView = hierarchicalDataSource.GetHierarchicalView("");
			IHierarchicalEnumerable hierarchicalEnumerable = hierarchicalView.Select();
			int num = 0;
			foreach (object item in hierarchicalEnumerable)
			{
				_ = item;
				num = checked(num + 1);
			}
			bool flag = true;
			SortedList sortedList = new SortedList();
			foreach (object item2 in hierarchicalEnumerable)
			{
				if (!(hierarchicalEnumerable.GetHierarchyData(item2) is ConsoleHierarchyData data))
				{
					continue;
				}
				PublishingMenuItem publishingMenuItem = new PublishingMenuItem(data, item2);
				try
				{
					if (publishingMenuItem != null)
					{
						sortedList.Add(publishingMenuItem.Sequence, publishingMenuItem);
					}
				}
				catch (ArgumentException)
				{
					ConsoleError currentError = new ConsoleError(Resources.GetFormattedString("ConsoleDuplicateSequenceErrorMessage", publishingMenuItem.ID, publishingMenuItem.Sequence.ToString(CultureInfo.InvariantCulture)));
					ConsoleUtilities.SetCurrentError(currentError);
				}
			}
			foreach (object value in sortedList.Values)
			{
				if (!(value is PublishingMenuItem publishingMenuItem2))
				{
					continue;
				}
				IHierarchyData originalData = publishingMenuItem2.OriginalData;
				_ = publishingMenuItem2.OriginalItem;
				Microsoft.SharePoint.WebControls.Menu menu = new Microsoft.SharePoint.WebControls.Menu();
				PublishingMenuTemplate publishingMenuTemplate = new PublishingMenuTemplate();
				if (originalData == null || originalData.GetChildren() == null)
				{
					continue;
				}
				PublishingMenuTemplate.addChildrenRecursive(publishingMenuTemplate, originalData.GetChildren(), menu);
				menu.Template = publishingMenuTemplate;
				menu.MenuFormat = menuFormat;
				menu.MenuAlignment = menuAlignment;
				if (!EnableHoverClasses)
				{
					menu.HoverCellActiveCssClass = "";
					menu.HoverCellInActiveCssClass = "";
				}
				menu.Text = publishingMenuItem2.DisplayText;
				menu.ToolTip = publishingMenuItem2.DisplayText;
				menu.ID = publishingMenuItem2.ID;
				menu.AccessKey = publishingMenuItem2.AccessKey;
				menu.NavigateUrl = publishingMenuItem2.NavigateUrl;
				if (publishingMenuItem2.Enabled)
				{
					if (!flag)
					{
						Controls.Add(new LiteralControl("</td><td class=ms-separator><img src=\"" + SPHttpUtility.HtmlUrlAttributeEncode("/_layouts/images/blank.gif") + "\" width=1 height=1 alt=\"\"></td><td nowrap class=\"ms-consoletoolbar\">"));
					}
					else if (num > 0)
					{
						Controls.Add(new LiteralControl("<table style=\"margin-left: 3px;\" cellpadding=\"2\" cellspacing=\"0\" border=\"0\" id=\"" + HttpEncodingUtility.HtmlAttributeEncode(ID) + "\" ><tr><td nowrap class=\"ms-consoletoolbar\">"));
					}
					Controls.Add(publishingMenuTemplate);
					Controls.Add(menu);
					flag = false;
				}
			}
			foreach (object item3 in hierarchicalEnumerable)
			{
				_ = item3;
			}
			if (!flag && num > 0)
			{
				Controls.Add(new LiteralControl("</td></tr></table>"));
			}
		}
		base.OnPreRender(e);
	}
}
