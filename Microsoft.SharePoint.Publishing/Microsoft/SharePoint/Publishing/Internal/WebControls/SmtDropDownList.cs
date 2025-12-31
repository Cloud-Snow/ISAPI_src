using System;
using System.ComponentModel;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

[DefaultProperty("ItemCollection")]
[ParseChildren(true, "ItemCollection")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class SmtDropDownList : WebControl, IPostBackEventHandler
{
	public delegate void SelectedIndexChangedEventHandler(object sender, EventArgs e);

	private const string SmtDropDownListTemplateId = "SmtDropDownListTemplate";

	private const string TextKey = "SmtDropDownListText";

	private const string SelectedValueKey = "SmtDropDownListSelectedValue";

	private MenuFormat menuFormat = MenuFormat.ArrowAlwaysVisible;

	private ListItemCollection listitems;

	private Microsoft.SharePoint.WebControls.Menu ecbmenu;

	private MenuTemplate ecbmenutemplate;

	private string hovercellactive;

	private string hovercellinactive;

	public static readonly object EventSelectedIndexChanged = new object();

	public string Text
	{
		get
		{
			if (ViewState["SmtDropDownListText"] == null)
			{
				return Resources.GetString("SmtPagerTitle");
			}
			return ViewState["SmtDropDownListText"] as string;
		}
		set
		{
			ViewState["SmtDropDownListText"] = value;
		}
	}

	public string SelectedValue
	{
		get
		{
			if (ViewState["SmtDropDownListSelectedValue"] == null)
			{
				return string.Empty;
			}
			return ViewState["SmtDropDownListSelectedValue"] as string;
		}
		set
		{
			ViewState["SmtDropDownListSelectedValue"] = value;
		}
	}

	public string HoverCellActiveCssClass
	{
		get
		{
			if (!string.IsNullOrEmpty(hovercellactive))
			{
				return hovercellactive;
			}
			return "ms-menubuttonactivehover";
		}
		set
		{
			hovercellactive = value;
		}
	}

	public string HoverCellInActiveCssClass
	{
		get
		{
			if (!string.IsNullOrEmpty(hovercellinactive))
			{
				return hovercellinactive;
			}
			return "ms-menubuttoninactivehover";
		}
		set
		{
			hovercellinactive = value;
		}
	}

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

	public virtual ListItemCollection ItemCollection
	{
		get
		{
			if (listitems == null)
			{
				listitems = new ListItemCollection();
			}
			return listitems;
		}
	}

	public event SelectedIndexChangedEventHandler SelectedIndexChanged
	{
		add
		{
			base.Events.AddHandler(EventSelectedIndexChanged, value);
		}
		remove
		{
			base.Events.RemoveHandler(EventSelectedIndexChanged, value);
		}
	}

	public SmtDropDownList()
		: base(HtmlTextWriterTag.Span)
	{
		base.Attributes.Add("ControlType", GetType().Name);
		base.Attributes.Add("title", Resources.GetString("SmtPagerTitle"));
	}

	protected virtual void OnSelectionChanged(EventArgs e)
	{
		((SelectedIndexChangedEventHandler)base.Events[EventSelectedIndexChanged])?.Invoke(this, e);
	}

	public void RaisePostBackEvent(string eventArgument)
	{
		SelectedValue = eventArgument;
		OnSelectionChanged(new EventArgs());
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		EnsureChildControls();
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		int num = 0;
		bool flag = false;
		checked
		{
			if (!flag)
			{
				num = 0;
				foreach (ListItem item in ItemCollection)
				{
					if (item.Value.Equals(SelectedValue))
					{
						flag = true;
						item.Selected = true;
						Text = item.Text;
						MenuItemTemplate menuItemTemplate = (MenuItemTemplate)ecbmenutemplate.Controls[num];
						ecbmenu.CheckedMenuItemIds = menuItemTemplate.ID;
						break;
					}
					num++;
				}
			}
			if (!flag)
			{
				num = 0;
				foreach (ListItem item2 in ItemCollection)
				{
					if (item2.Selected)
					{
						flag = true;
						ItemCollection[num].Selected = true;
						Text = ItemCollection[num].Text;
						SelectedValue = ItemCollection[num].Value;
						MenuItemTemplate menuItemTemplate2 = (MenuItemTemplate)ecbmenutemplate.Controls[num];
						ecbmenu.CheckedMenuItemIds = menuItemTemplate2.ID;
						break;
					}
					num++;
				}
			}
			if (!flag)
			{
				ItemCollection[0].Selected = true;
				Text = ItemCollection[0].Text;
				SelectedValue = ItemCollection[0].Value;
				MenuItemTemplate menuItemTemplate3 = (MenuItemTemplate)ecbmenutemplate.Controls[0];
				ecbmenu.CheckedMenuItemIds = menuItemTemplate3.ID;
			}
			ecbmenu.Text = Text;
		}
	}

	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		ecbmenutemplate = new MenuTemplate();
		ecbmenutemplate.ID = "SmtDropDownListTemplate";
		Controls.Add(ecbmenutemplate);
		ecbmenu = new Microsoft.SharePoint.WebControls.Menu();
		ecbmenu.ClientIdOverride = ID;
		ecbmenu.Template = ecbmenutemplate;
		Controls.Add(ecbmenu);
		ecbmenu.HoverCellActiveCssClass = HoverCellActiveCssClass;
		ecbmenu.HoverCellInActiveCssClass = HoverCellInActiveCssClass;
		ecbmenu.MenuFormat = MenuFormat;
		ecbmenu.ToolTip = Resources.GetString("SmtPagerTitle");
		ecbmenu.AccessKey = Resources.GetString("SmtShowAccessKey");
		foreach (ListItem item in ItemCollection)
		{
			MenuItemTemplate menuItemTemplate = new MenuItemTemplate(item.Text);
			menuItemTemplate.ID = "SmtDropDownListTemplate" + item.Text;
			menuItemTemplate.ClientOnClickUsingPostBackEventFromControl(this, item.Value);
			ecbmenu.Template.Controls.Add(menuItemTemplate);
			if (item.Selected && !Page.IsPostBack)
			{
				SelectedValue = item.Value;
			}
		}
		if (string.IsNullOrEmpty(SelectedValue))
		{
			SelectedValue = ItemCollection[0].Value;
		}
		ecbmenu.InitializeControlIds(Page.NamingContainer);
		base.ChildControlsCreated = true;
	}
}
