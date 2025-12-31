using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Temporary AddSummaryLink control that renders a link to the AddSummaryLink page.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[CLSCompliant(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SummaryLinkToolbar : Control
{
	private const string ToolbarBeginHtml = "<div class=\"ms-toolbarContainer\" width=\"100%\">";

	private const string ToolbarBeginHtmlNew = "<div class=\"ms-summaryLinksToolbar\" width=\"100%\">";

	private const string ToolbarSeparatorHtml = "";

	private const string ToolbarEndHtml = "<div style=\"clear:both\"></div></div>";

	private SummaryLinkWebPart slwp;

	private static string editLinkImageUrl => SiteAdminUrls.GetLayoutsFileUrl("IMAGES/rtelnk.gif", localized: true, relativeToCurrentWeb: false);

	private static string editGroupImageUrl => SiteAdminUrls.GetLayoutsFileUrl("IMAGES/SLNewGroup.GIF", localized: false, relativeToCurrentWeb: false);

	private static string editStyleImageUrl => SiteAdminUrls.GetLayoutsFileUrl("IMAGES/ConfigureStylesLayout.GIF", localized: true, relativeToCurrentWeb: false);

	private static string sortLinksImageUrl => SiteAdminUrls.GetLayoutsFileUrl("IMAGES/Reorder.GIF", localized: false, relativeToCurrentWeb: false);

	/// <summary>Initializes a new instance of the SummaryLinkToolbar object.</summary>
	/// <param name="slwp">The summary link web part to create.</param>
	public SummaryLinkToolbar(SummaryLinkWebPart slwp)
	{
		this.slwp = slwp;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		Control toolbar = getToolbar();
		Controls.Add(toolbar);
		base.CreateChildControls();
	}

	private Control getToolbar()
	{
		RepeatedControls repeatedControls = new RepeatedControls();
		if (SPUtility.ContextCompatibilityLevel >= 15)
		{
			repeatedControls.HeaderHtml = "<div class=\"ms-summaryLinksToolbar\" width=\"100%\">";
			SPLinkButton sPLinkButton = new SPLinkButton();
			sPLinkButton.ID = "AddSummaryLink_NewLink";
			sPLinkButton.ImageUrl = editLinkImageUrl;
			sPLinkButton.Text = SPHttpUtility.HtmlEncode(Resources.GetString("SummaryLinkNewLinkLabelText"));
			sPLinkButton.ToolTip = Resources.GetString("SummaryLinkNewLinkToolTip");
			sPLinkButton.OnClientClick = slwp.getNewItemOnClickScript();
			SPLinkButton sPLinkButton2 = sPLinkButton;
			StyleLinkButton(sPLinkButton2);
			repeatedControls.Controls.Add(sPLinkButton2);
			SPLinkButton sPLinkButton3 = new SPLinkButton();
			sPLinkButton3.ID = "AddSummaryLink_NewGroup";
			sPLinkButton3.ImageUrl = editGroupImageUrl;
			sPLinkButton3.Text = SPHttpUtility.HtmlEncode(Resources.GetString("SummaryLinkNewGroupLabelText"));
			sPLinkButton3.ToolTip = Resources.GetString("SummaryLinkNewGroupToolTip");
			sPLinkButton3.OnClientClick = slwp.getNewGroupOnClickScript();
			SPLinkButton sPLinkButton4 = sPLinkButton3;
			StyleLinkButton(sPLinkButton4);
			repeatedControls.Controls.Add(sPLinkButton4);
			SPLinkButton sPLinkButton5 = new SPLinkButton();
			sPLinkButton5.ID = "AddSummaryLink_EditView";
			sPLinkButton5.ImageUrl = editStyleImageUrl;
			sPLinkButton5.Text = SPHttpUtility.HtmlEncode(Resources.GetString("SummaryLinkEditViewLabelText"));
			sPLinkButton5.ToolTip = Resources.GetString("SummaryLinkEditViewToolTip");
			sPLinkButton5.OnClientClick = slwp.getConfigureStylesAndLayoutOnClickScript();
			SPLinkButton sPLinkButton6 = sPLinkButton5;
			StyleLinkButton(sPLinkButton6);
			repeatedControls.Controls.Add(sPLinkButton6);
			SPLinkButton sPLinkButton7 = new SPLinkButton();
			sPLinkButton7.ID = "AddSummaryLink_SortLinks";
			sPLinkButton7.ImageUrl = sortLinksImageUrl;
			sPLinkButton7.Text = SPHttpUtility.HtmlEncode(Resources.GetString("SummaryLinkSortLinksLabelText"));
			sPLinkButton7.ToolTip = Resources.GetString("SummaryLinkSortLinksToolTip");
			sPLinkButton7.OnClientClick = slwp.getSortLinksOnClickScript();
			SPLinkButton sPLinkButton8 = sPLinkButton7;
			StyleLinkButton(sPLinkButton8);
			repeatedControls.Controls.Add(sPLinkButton8);
		}
		else
		{
			repeatedControls.HeaderHtml = "<div class=\"ms-toolbarContainer\" width=\"100%\">";
			SelectorToolbarButton selectorToolbarButton = new SelectorToolbarButton();
			selectorToolbarButton.ID = "AddSummaryLink_NewLink";
			selectorToolbarButton.SelectorClientID = ClientID;
			selectorToolbarButton.ImageUrl = editLinkImageUrl;
			selectorToolbarButton.ButtonText = SPHttpUtility.HtmlEncode(Resources.GetString("SummaryLinkNewLinkLabelText"));
			selectorToolbarButton.ToolTip = Resources.GetString("SummaryLinkNewLinkToolTip");
			selectorToolbarButton.ActionUrl = slwp.getNewItemOnClickScript();
			repeatedControls.Controls.Add(selectorToolbarButton);
			SelectorToolbarButton selectorToolbarButton2 = new SelectorToolbarButton();
			selectorToolbarButton2.ID = "AddSummaryLink_NewGroup";
			selectorToolbarButton2.SelectorClientID = ClientID;
			selectorToolbarButton2.ImageUrl = editGroupImageUrl;
			selectorToolbarButton2.ButtonText = SPHttpUtility.HtmlEncode(Resources.GetString("SummaryLinkNewGroupLabelText"));
			selectorToolbarButton2.ToolTip = Resources.GetString("SummaryLinkNewGroupToolTip");
			selectorToolbarButton2.ActionUrl = slwp.getNewGroupOnClickScript();
			repeatedControls.Controls.Add(selectorToolbarButton2);
			SelectorToolbarButton selectorToolbarButton3 = new SelectorToolbarButton();
			selectorToolbarButton3.ID = "AddSummaryLink_EditView";
			selectorToolbarButton3.SelectorClientID = ClientID;
			selectorToolbarButton3.ImageUrl = editStyleImageUrl;
			selectorToolbarButton3.ButtonText = SPHttpUtility.HtmlEncode(Resources.GetString("SummaryLinkEditViewLabelText"));
			selectorToolbarButton3.ToolTip = Resources.GetString("SummaryLinkEditViewToolTip");
			selectorToolbarButton3.ActionUrl = slwp.getConfigureStylesAndLayoutOnClickScript();
			repeatedControls.Controls.Add(selectorToolbarButton3);
			SelectorToolbarButton selectorToolbarButton4 = new SelectorToolbarButton();
			selectorToolbarButton4.ID = "AddSummaryLink_SortLinks";
			selectorToolbarButton4.SelectorClientID = ClientID;
			selectorToolbarButton4.ImageUrl = sortLinksImageUrl;
			selectorToolbarButton4.ButtonText = SPHttpUtility.HtmlEncode(Resources.GetString("SummaryLinkSortLinksLabelText"));
			selectorToolbarButton4.ToolTip = Resources.GetString("SummaryLinkSortLinksToolTip");
			selectorToolbarButton4.ActionUrl = slwp.getSortLinksOnClickScript();
			repeatedControls.Controls.Add(selectorToolbarButton4);
		}
		repeatedControls.FooterHtml = "<div style=\"clear:both\"></div></div>";
		repeatedControls.SeparatorHtml = "";
		return repeatedControls;
	}

	private static void StyleLinkButton(SPLinkButton btn)
	{
		btn.Style["display"] = "inline-block";
		btn.Style["margin"] = "0px 2px";
	}
}
