using System;
using System.Collections.Generic;
using System.Globalization;
using System.Web.UI;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

internal class ToolbarActionDropdown : ToolbarDropdown
{
	private const string ActionSelectionTemplate = "SmtActionMenuTemplate";

	private const string ToolbarDropdownAction = "SmtToolbarDropdownAction";

	private MenuTemplate menuTemplate;

	private string selectionControl;

	private bool incmodops;

	private bool incverops;

	private bool incdocops;

	private bool wkflwenabled;

	private Dictionary<string, ToolBarDropDownItem> extraActionItems = new Dictionary<string, ToolBarDropDownItem>();

	internal bool IncludeModerationOperations
	{
		get
		{
			return incmodops;
		}
		set
		{
			incmodops = value;
		}
	}

	internal bool IncludeVersionOperations
	{
		get
		{
			return incverops;
		}
		set
		{
			incverops = value;
		}
	}

	internal bool IncludeDocumentOperations
	{
		get
		{
			return incdocops;
		}
		set
		{
			incdocops = value;
		}
	}

	internal bool IsWorkflowEnabled
	{
		get
		{
			return wkflwenabled;
		}
		set
		{
			wkflwenabled = value;
		}
	}

	public ToolbarActionDropdown()
	{
	}

	public ToolbarActionDropdown(string id, string menuText, string title, string accessKey, string image, string imageAlt, string cssStyle, string width, bool displayState, bool enabledState, string nodeIdentity, string parentIdentity, string selectionControl)
		: base(id, menuText, title, accessKey, image, imageAlt, cssStyle, width, displayState, enabledState, nodeIdentity, parentIdentity)
	{
		this.selectionControl = selectionControl;
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		EnsureChildControls();
	}

	internal void AddActionItem(ToolBarDropDownItem item)
	{
		string key = ID + item.ID;
		if (!extraActionItems.ContainsKey(key))
		{
			extraActionItems.Add(key, item);
		}
	}

	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		if (string.IsNullOrEmpty(parentNodeIdentity))
		{
			throw new ArgumentException("Toolbar in unknown container");
		}
		menuTemplate = new MenuTemplate();
		menuTemplate.ID = CommonUtilities.GetUniqueControlId("SmtActionMenuTemplate");
		Controls.Add(menuTemplate);
		dropdownMenu = new Menu(base.Title);
		dropdownMenu.ID = CommonUtilities.GetUniqueControlId("SmtToolbarDropdownAction");
		string uniqueControlId = CommonUtilities.GetUniqueControlId("SmtToolbarDropdownAction");
		dropdownMenu.ClientIdOverride = uniqueControlId;
		dropdownMenu.AlignmentElementOverrideClientId = uniqueControlId + "_t";
		dropdownMenu.Template = menuTemplate;
		dropdownMenu.AccessKey = AccessKey;
		Controls.Add(dropdownMenu);
		dropdownMenu.MenuFormat = MenuFormat.ArrowAlwaysVisible;
		dropdownMenu.HoverCellActiveCssClass = "ms-menubuttonactivehover";
		dropdownMenu.HoverCellInActiveCssClass = "ms-menubuttoninactivehover";
		wssObject = ObjectSerializer.GetObjectSerializer(nodeIdentity);
		dropdownMenu.ClientOnClickPreMenuOpen = string.Format(CultureInfo.InstalledUICulture, "SmtTrimActionMenu(\"{0}\",\"{1}\",\"{2}\",\"{3}\",\"{4}\");", dropdownMenu.ClientID, menuTemplate.ClientID, IncludeDocumentOperations, IncludeModerationOperations, IncludeVersionOperations);
		MenuItemTemplate menuItemTemplate = new MenuItemTemplate(Resources.GetString("SmtCopyTitle"));
		menuItemTemplate.ID = menuTemplate.ID + "_Copy";
		menuItemTemplate.ImageUrl = SMObjectList.IconCopy;
		menuItemTemplate.Description = Resources.GetString("SmtCopyDescription");
		menuItemTemplate.ClientOnClickScript = "SmtToolbarCopy('" + parentNodeIdentity + "' , '" + selectionControl + "')";
		menuTemplate.Controls.Add(menuItemTemplate);
		if (wssObject.DoesUserHaveThesePerms(SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.AddAndCustomizePages | SPBasePermissions.ManagePermissions | SPBasePermissions.BrowseDirectories | SPBasePermissions.ManageWeb))
		{
			foreach (ToolBarDropDownItem value in extraActionItems.Values)
			{
				MenuItemTemplate menuItemTemplate2 = new MenuItemTemplate(value.Text, value.ImageUrl);
				menuItemTemplate2.ID = menuTemplate.ID + value.ID;
				menuTemplate.Controls.Add(menuItemTemplate2);
				menuItemTemplate2.Description = value.Description;
				menuItemTemplate2.ClientOnClickScript = value.ClientOnClickScript;
			}
		}
		MenuItemTemplate menuItemTemplate3 = new MenuItemTemplate(Resources.GetString("SmtDeleteTitle"));
		menuItemTemplate3.ID = menuTemplate.ID + "_Delete";
		menuItemTemplate3.ImageUrl = SMObjectList.IconDelete;
		menuItemTemplate3.Description = Resources.GetString("SmtDeleteDescription");
		menuItemTemplate3.ClientOnClickScript = "SmtDelete(null, '" + selectionControl + "')";
		menuTemplate.Controls.Add(menuItemTemplate3);
		if (IncludeDocumentOperations)
		{
			MenuSeparatorTemplate menuSeparatorTemplate = new MenuSeparatorTemplate();
			menuSeparatorTemplate.ID = menuTemplate.ID + "_Separator1";
			menuTemplate.Controls.Add(menuSeparatorTemplate);
			MenuItemTemplate menuItemTemplate4 = new MenuItemTemplate(Resources.GetString("SmtCheckOut"));
			menuItemTemplate4.ID = menuTemplate.ID + "_CheckOut";
			menuItemTemplate4.ClientOnClickScript = "SmtCheckOut(null, '" + parentNodeIdentity + "')";
			menuTemplate.Controls.Add(menuItemTemplate4);
			if (wssObject.DoesUserHaveThesePerms(SPBasePermissions.CancelCheckout))
			{
				MenuItemTemplate menuItemTemplate5 = new MenuItemTemplate(Resources.GetString("SmtUndoCheckOut"));
				menuItemTemplate5.ID = menuTemplate.ID + "_UndoCheckOut";
				menuItemTemplate5.ClientOnClickScript = "SmtUndoCheckOut(null, '" + parentNodeIdentity + "')";
				menuTemplate.Controls.Add(menuItemTemplate5);
			}
			MenuItemTemplate menuItemTemplate6 = new MenuItemTemplate(Resources.GetString("SmtCheckIn"));
			menuItemTemplate6.ID = menuTemplate.ID + "_CheckIn";
			menuItemTemplate6.ClientOnClickScript = "SmtCheckIn(null, '" + parentNodeIdentity + "')";
			menuTemplate.Controls.Add(menuItemTemplate6);
			if (IncludeModerationOperations && wssObject.DoesUserHaveThesePerms(SPBasePermissions.ApproveItems))
			{
				MenuItemTemplate menuItemTemplate7 = new MenuItemTemplate(Resources.GetString("SmtDeny"));
				menuItemTemplate7.ID = menuTemplate.ID + "_Deny";
				menuItemTemplate7.ClientOnClickScript = "SmtDeny(null, '" + parentNodeIdentity + "')";
				menuTemplate.Controls.Add(menuItemTemplate7);
				MenuItemTemplate menuItemTemplate8 = new MenuItemTemplate(Resources.GetString("SmtApprove"));
				menuItemTemplate8.ID = menuTemplate.ID + "_Approve";
				menuItemTemplate8.ClientOnClickScript = "SmtApprove(null, '" + parentNodeIdentity + "')";
				menuTemplate.Controls.Add(menuItemTemplate8);
			}
			if (IncludeVersionOperations && wssObject.DoesUserHaveThesePerms(SPBasePermissions.ApproveItems))
			{
				if (!IsWorkflowEnabled)
				{
					MenuItemTemplate menuItemTemplate9 = new MenuItemTemplate(Resources.GetString("SmtPublish"));
					menuItemTemplate9.ID = menuTemplate.ID + "_Publish";
					menuItemTemplate9.ClientOnClickScript = "SmtPublish(null, '" + parentNodeIdentity + "')";
					menuTemplate.Controls.Add(menuItemTemplate9);
				}
				MenuItemTemplate menuItemTemplate10 = new MenuItemTemplate(Resources.GetString("SmtUnpublish"));
				menuItemTemplate10.ID = menuTemplate.ID + "_UnPublish";
				menuItemTemplate10.ClientOnClickScript = "SmtUnPublish(null, '" + parentNodeIdentity + "')";
				menuTemplate.Controls.Add(menuItemTemplate10);
			}
		}
		MenuSeparatorTemplate menuSeparatorTemplate2 = new MenuSeparatorTemplate();
		menuSeparatorTemplate2.ID = menuTemplate.ID + "_Separator2";
		menuTemplate.Controls.Add(menuSeparatorTemplate2);
		base.ChildControlsCreated = true;
	}

	protected override void SetupMenuItems()
	{
	}

	protected override void RenderContents(HtmlTextWriter writer)
	{
		writer.AddAttribute(HtmlTextWriterAttribute.Id, string.Format(CultureInfo.InvariantCulture, "SiteMgr_{0}_ButtonTable", new object[1] { ID }));
		writer.AddAttribute(HtmlTextWriterAttribute.Cellpadding, "1");
		writer.RenderBeginTag(HtmlTextWriterTag.Table);
		writer.RenderBeginTag(HtmlTextWriterTag.Tr);
		if (!string.IsNullOrEmpty(base.Image))
		{
			writer.AddAttribute(HtmlTextWriterAttribute.Class, CssClass);
			writer.AddAttribute(HtmlTextWriterAttribute.Nowrap, "true");
			writer.AddAttribute(HtmlTextWriterAttribute.Tabindex, "-1");
			writer.RenderBeginTag(HtmlTextWriterTag.Td);
			writer.AddAttribute(HtmlTextWriterAttribute.Id, string.Format(CultureInfo.InvariantCulture, "SiteMgr_{0}_ItemImg", new object[1] { ID }));
			writer.AddAttribute(HtmlTextWriterAttribute.Title, base.Text);
			writer.AddAttribute(HtmlTextWriterAttribute.Accesskey, AccessKey);
			writer.AddAttribute(HtmlTextWriterAttribute.Target, "_self");
			writer.RenderBeginTag(HtmlTextWriterTag.A);
			writer.AddAttribute(HtmlTextWriterAttribute.Id, string.Format(CultureInfo.InvariantCulture, "tbbutton_{0}_img", new object[1] { ID }));
			writer.AddAttribute(HtmlTextWriterAttribute.Src, base.Image);
			writer.AddAttribute(HtmlTextWriterAttribute.Alt, base.ImageAlt);
			writer.AddAttribute(HtmlTextWriterAttribute.Border, "0");
			writer.AddAttribute(HtmlTextWriterAttribute.Width, "16");
			writer.AddAttribute(HtmlTextWriterAttribute.Height, "16");
			writer.RenderBeginTag(HtmlTextWriterTag.Img);
			writer.RenderEndTag();
			writer.RenderEndTag();
			writer.RenderEndTag();
		}
		writer.AddAttribute(HtmlTextWriterAttribute.Class, HttpEncodingUtility.HtmlAttributeEncode(CssClass));
		writer.AddAttribute(HtmlTextWriterAttribute.Nowrap, "true");
		writer.RenderBeginTag(HtmlTextWriterTag.Td);
		dropdownMenu.RenderControl(writer);
		menuTemplate.RenderControl(writer);
		writer.RenderEndTag();
		writer.RenderEndTag();
		writer.RenderEndTag();
	}
}
