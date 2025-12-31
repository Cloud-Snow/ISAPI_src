using System;
using System.Collections.Generic;
using System.Globalization;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

internal class ToolbarViewSelectionDropdown : ToolbarDropdown
{
	private const string ViewSelectionTemplate = "ViewSelectionTemplate";

	private const string SmtToolbarDropdownViewSelection = "SmtToolbarDropdownViewSelection";

	internal const string SmtExplictViewIndicator = "___SmtExplictViewIndicator___";

	private Control parentControl;

	private MenuTemplate menuTemplate;

	private bool renderCompactly;

	private bool showDropDownLabel = true;

	private bool forceImageSize = true;

	private string currentview;

	private List<SPView> specialViews;

	private static string smtDefaultView = "SmtDefaultView";

	private static string reportTemplateId = "Report_";

	private Dictionary<string, string> explicitViews = new Dictionary<string, string>();

	private Dictionary<string, ListItem> queryViews = new Dictionary<string, ListItem>();

	public bool RenderCompactly
	{
		get
		{
			return renderCompactly;
		}
		set
		{
			renderCompactly = value;
		}
	}

	public bool ShowDropDownLabel
	{
		get
		{
			return showDropDownLabel;
		}
		set
		{
			showDropDownLabel = value;
		}
	}

	internal bool ForceImageSize
	{
		get
		{
			return forceImageSize;
		}
		set
		{
			forceImageSize = value;
		}
	}

	internal bool UseSpan { get; set; }

	public string CurrentView
	{
		get
		{
			return currentview;
		}
		set
		{
			currentview = value;
		}
	}

	public string CurrentViewDisplayName
	{
		get
		{
			if (!string.IsNullOrEmpty(currentview) && explicitViews.ContainsKey(currentview))
			{
				return explicitViews[currentview];
			}
			return currentview;
		}
	}

	internal List<SPView> SpecialViews
	{
		get
		{
			return specialViews;
		}
		set
		{
			specialViews = value;
		}
	}

	public ToolbarViewSelectionDropdown()
	{
	}

	public ToolbarViewSelectionDropdown(string id, string menuText, string title, string accessKey, string image, string imageAlt, string cssStyle, string width, bool displayState, bool enabledState, string nodeIdentity, string parentIdentity, Control parentControl)
		: base(id, menuText, title, accessKey, image, imageAlt, cssStyle, width, displayState, enabledState, nodeIdentity, parentIdentity)
	{
		CommonUtilities.ConfirmNotNull(parentControl, "parentControl");
		this.parentControl = parentControl;
	}

	private void AddMenuItem(string itemId, ListItem itemTitleDesc, string itemOnClickScript, bool checkMenuItem)
	{
		string text = ((itemTitleDesc != null) ? SiteManagerUtils.GetStringFromResourceFileIfExists(itemTitleDesc.Text) : string.Empty);
		string description = ((itemTitleDesc != null) ? SiteManagerUtils.GetStringFromResourceFileIfExists(itemTitleDesc.Value) : string.Empty);
		MenuItemTemplate menuItemTemplate = new MenuItemTemplate(text);
		menuItemTemplate.UseShortId = false;
		menuItemTemplate.ID = itemId;
		menuTemplate.Controls.Add(menuItemTemplate);
		menuItemTemplate.Description = description;
		menuItemTemplate.ClientOnClickScript = Page.ClientScript.GetPostBackEventReference(parentControl, itemOnClickScript);
	}

	private void AddMenuItem(string itemId, string itemTitle, string itemOnClickScript, bool checkMenuItem)
	{
		MenuItemTemplate menuItemTemplate = new MenuItemTemplate(itemTitle);
		menuItemTemplate.UseShortId = false;
		menuItemTemplate.ID = itemId;
		menuTemplate.Controls.Add(menuItemTemplate);
		menuItemTemplate.ClientOnClickScript = Page.ClientScript.GetPostBackEventReference(parentControl, itemOnClickScript);
	}

	public void AddExplicitView(string viewId, string viewDisplayName)
	{
		explicitViews[viewId] = viewDisplayName;
	}

	internal void AddQueryView(string queryId, ListItem item)
	{
		queryViews.Add(queryId, item);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		EnsureChildControls();
	}

	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		menuTemplate = new MenuTemplate();
		menuTemplate.ID = "ViewSelectionTemplate";
		menuTemplate.UseShortId = false;
		Controls.Add(menuTemplate);
		if (queryViews.Count > 0)
		{
			menuTemplate.LargeIconMode = true;
		}
		dropdownMenu = new Microsoft.SharePoint.WebControls.Menu(CurrentView);
		if (string.IsNullOrEmpty(base.MenuToolTip))
		{
			dropdownMenu.ToolTip = Resources.GetString("AssetPickerDialogOpenViewTooltip");
		}
		else
		{
			dropdownMenu.ToolTip = base.MenuToolTip;
		}
		dropdownMenu.UseShortId = false;
		dropdownMenu.ID = CommonUtilities.GetUniqueControlId("SmtToolbarDropdownViewSelection");
		string text = "SmtToolbarDropdownViewSelection";
		dropdownMenu.ClientIdOverride = text;
		dropdownMenu.AlignmentElementOverrideClientId = text + "_t";
		dropdownMenu.Template = menuTemplate;
		dropdownMenu.MenuFormat = MenuFormat.ArrowAlwaysVisible;
		AssetPickerHelpers.CommonStyleMenu(dropdownMenu);
		wssObject = ObjectSerializer.GetObjectSerializer(nodeIdentity);
		SPViewCollection sPViewCollection = null;
		SPList sPList = null;
		bool flag = false;
		if (string.IsNullOrEmpty(base.Text))
		{
			if (!string.IsNullOrEmpty(CurrentView))
			{
				base.Text = CurrentView;
			}
			else
			{
				base.Text = Resources.GetString(smtDefaultView);
				CurrentView = base.Text;
			}
		}
		if (SpecialViews == null)
		{
			if (wssObject.Type == "SPFolder")
			{
				Guid containingDocumentLibrary = wssObject.Folder.ContainingDocumentLibrary;
				if (!containingDocumentLibrary.Equals(Guid.Empty))
				{
					sPList = wssObject.Folder.ParentWeb.Lists[containingDocumentLibrary];
					sPViewCollection = sPList.Views;
				}
			}
			else if (wssObject.Type == "SPList")
			{
				sPViewCollection = wssObject.List.Views;
				sPList = wssObject.List;
			}
			else
			{
				flag = true;
			}
			if (sPViewCollection != null && sPViewCollection.Count > 0)
			{
				foreach (SPView item in sPViewCollection)
				{
					if (!item.Hidden && (sPList == null || sPList.BaseType != SPBaseType.DocumentLibrary || !item.BaseViewID.Equals("3", StringComparison.Ordinal)))
					{
						string itemOnClickScript = "ViewSelection" + base.IdSeparator + item.Title;
						AddMenuItem("View" + item.ID.ToString(), item.Title, itemOnClickScript, item.Title == CurrentView);
					}
				}
				MenuSeparatorTemplate menuSeparatorTemplate = new MenuSeparatorTemplate();
				menuSeparatorTemplate.ID = menuTemplate.ID + CommonUtilities.GetUniqueControlId("Views_Separator");
				menuTemplate.Controls.Add(menuSeparatorTemplate);
			}
		}
		else
		{
			foreach (SPView specialView in SpecialViews)
			{
				if (!specialView.Hidden && (sPList == null || sPList.BaseType != SPBaseType.DocumentLibrary || !specialView.BaseViewID.Equals("3", StringComparison.Ordinal)))
				{
					string itemOnClickScript2 = "ViewSelection" + base.IdSeparator + specialView.Title;
					AddMenuItem("SpecialView" + specialView.ID.ToString(), specialView.Title, itemOnClickScript2, specialView.Title == CurrentView);
				}
			}
			MenuSeparatorTemplate menuSeparatorTemplate2 = new MenuSeparatorTemplate();
			menuSeparatorTemplate2.ID = menuTemplate.ID + CommonUtilities.GetUniqueControlId("Views_Separator");
			menuTemplate.Controls.Add(menuSeparatorTemplate2);
		}
		if (explicitViews != null && explicitViews.Count > 0)
		{
			SPDocumentLibrary sPDocumentLibrary = wssObject.List as SPDocumentLibrary;
			foreach (string key in explicitViews.Keys)
			{
				string text2 = explicitViews[key];
				if ((sPDocumentLibrary == null || !sPDocumentLibrary.ThumbnailsEnabled || key.IndexOf("Thumb", StringComparison.OrdinalIgnoreCase) <= -1) && !string.IsNullOrEmpty(text2) && !string.IsNullOrEmpty(key))
				{
					string itemOnClickScript3 = "ViewSelection" + base.IdSeparator + "___SmtExplictViewIndicator___" + base.IdSeparator + key;
					AddMenuItem("ExplicitView" + key, text2, itemOnClickScript3, key == CurrentView);
				}
			}
			menuTemplate.Controls.Add(new MenuSeparatorTemplate());
		}
		if (flag)
		{
			string text3 = Resources.GetString(smtDefaultView);
			string itemOnClickScript4 = "ViewSelection" + base.IdSeparator + text3;
			AddMenuItem(reportTemplateId + smtDefaultView, text3, itemOnClickScript4, text3 == CurrentView);
			menuTemplate.Controls.Add(new MenuSeparatorTemplate());
		}
		foreach (string key2 in queryViews.Keys)
		{
			ListItem listItem = (queryViews.ContainsKey(key2) ? queryViews[key2] : new ListItem("", ""));
			string text4 = ((listItem != null) ? listItem.Text : string.Empty);
			string itemOnClickScript5 = (key2.Equals(smtDefaultView) ? ("ViewSelection" + base.IdSeparator + string.Empty) : ("Reports" + base.IdSeparator + key2));
			AddMenuItem(reportTemplateId + key2, listItem, itemOnClickScript5, text4 == CurrentView);
		}
		dropdownMenu.InitializeControlIds(NamingContainer);
		base.ChildControlsCreated = true;
		dropdownMenu.Text = base.Text;
	}

	protected override void SetupMenuItems()
	{
	}

	protected override void RenderContents(HtmlTextWriter writer)
	{
		if (!RenderCompactly)
		{
			writer.AddAttribute(HtmlTextWriterAttribute.Id, string.Format(CultureInfo.InvariantCulture, "SiteMgr_{0}_ButtonTable", new object[1] { ID }));
			writer.AddAttribute(HtmlTextWriterAttribute.Cellpadding, "1");
			if (string.IsNullOrEmpty(CssClass))
			{
				CssClass = "ms-menutoolbar";
			}
			writer.AddAttribute(HtmlTextWriterAttribute.Class, HttpEncodingUtility.HtmlAttributeEncode(CssClass));
			writer.RenderBeginTag(HtmlTextWriterTag.Table);
			writer.RenderBeginTag(HtmlTextWriterTag.Tr);
			writer.AddAttribute(HtmlTextWriterAttribute.Class, CssClass);
			writer.AddAttribute(HtmlTextWriterAttribute.Nowrap, "true");
			writer.AddAttribute(HtmlTextWriterAttribute.Tabindex, "-1");
			writer.RenderBeginTag(HtmlTextWriterTag.Td);
			if (!string.IsNullOrEmpty(base.Image))
			{
				writer.AddAttribute(HtmlTextWriterAttribute.Tabindex, "-1");
				writer.AddAttribute(HtmlTextWriterAttribute.Id, string.Format(CultureInfo.InvariantCulture, "SiteMgr_{0}_ItemImg", new object[1] { ID }));
				writer.AddAttribute(HtmlTextWriterAttribute.Title, base.Text);
				writer.AddAttribute(HtmlTextWriterAttribute.Target, "_self");
				writer.RenderBeginTag(HtmlTextWriterTag.A);
				writer.AddAttribute(HtmlTextWriterAttribute.Id, string.Format(CultureInfo.InvariantCulture, "tbbutton_{0}_img", new object[1] { ID }));
				writer.AddAttribute(HtmlTextWriterAttribute.Src, base.Image);
				writer.AddAttribute(HtmlTextWriterAttribute.Alt, base.ImageAlt);
				writer.AddAttribute(HtmlTextWriterAttribute.Border, "0");
				if (ForceImageSize)
				{
					writer.AddAttribute(HtmlTextWriterAttribute.Width, "10");
					writer.AddAttribute(HtmlTextWriterAttribute.Height, "10");
				}
				writer.AddAttribute(HtmlTextWriterAttribute.Tabindex, "-1");
				writer.RenderBeginTag(HtmlTextWriterTag.Img);
				writer.RenderEndTag();
				writer.RenderEndTag();
			}
			writer.RenderEndTag();
			writer.AddAttribute(HtmlTextWriterAttribute.Class, "ms-listheaderlabel");
			writer.AddAttribute(HtmlTextWriterAttribute.Nowrap, "true");
			writer.AddAttribute(HtmlTextWriterAttribute.Tabindex, "-1");
			writer.RenderBeginTag(HtmlTextWriterTag.Td);
			if (ShowDropDownLabel)
			{
				writer.Write(Resources.GetString("SmtViews") + Resources.GetString("SmtViewsPunctuation"));
			}
			writer.RenderEndTag();
			writer.AddAttribute(HtmlTextWriterAttribute.Class, CssClass);
			writer.AddAttribute(HtmlTextWriterAttribute.Nowrap, "true");
			writer.RenderBeginTag(HtmlTextWriterTag.Td);
		}
		dropdownMenu.RenderControl(writer);
		menuTemplate.RenderControl(writer);
		if (!RenderCompactly)
		{
			writer.RenderEndTag();
			writer.RenderEndTag();
			writer.RenderEndTag();
		}
	}

	public override void RenderBeginTag(HtmlTextWriter writer)
	{
		if (SPUtility.ContextCompatibilityLevel < 15 || !UseSpan)
		{
			base.RenderBeginTag(writer);
			return;
		}
		CssClass = "ms-csrlistview-viewselectormenu";
		AddAttributesToRender(writer);
		writer.RenderBeginTag(HtmlTextWriterTag.Span);
	}
}
