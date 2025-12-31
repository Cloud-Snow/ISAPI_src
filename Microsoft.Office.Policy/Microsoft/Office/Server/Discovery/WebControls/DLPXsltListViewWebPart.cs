using System;
using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Discovery.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:DLPXsltListViewWebPart")]
public sealed class DLPXsltListViewWebPart : Microsoft.SharePoint.WebPartPages.WebPart
{
	private string _listUrl;

	[DefaultValue("")]
	[WebPartStorage(Storage.Shared)]
	public string ConditionalRender { get; set; }

	[DefaultValue("")]
	[WebPartStorage(Storage.Shared)]
	public string WebPartListViewID { get; set; }

	[DefaultValue("")]
	[WebPartStorage(Storage.Shared)]
	public string DescTitle { get; set; }

	[DefaultValue("")]
	[WebPartStorage(Storage.Shared)]
	public string DescText { get; set; }

	[DefaultValue("")]
	[WebPartStorage(Storage.Shared)]
	public string ListUrl
	{
		get
		{
			return _listUrl;
		}
		set
		{
			_listUrl = value.Replace("\"", "");
		}
	}

	[DefaultValue("")]
	[WebPartStorage(Storage.Shared)]
	public string PartIconLarge { get; set; }

	[DefaultValue("")]
	[WebPartStorage(Storage.Shared)]
	public string BaseViewID { get; set; }

	[DefaultValue("")]
	[WebPartStorage(Storage.Shared)]
	public string DescTitleUrl { get; set; }

	[DefaultValue("")]
	[WebPartStorage(Storage.Shared)]
	public string UsingFabricIcon { get; set; }

	protected override void RenderWebPart(HtmlTextWriter writer)
	{
		if (!(ConditionalRender == "1") || ShouldRenderWebPart())
		{
			writer.Write("<table width=\"100%\" cellpadding=\"0\" cellspacing=\"5\"><tr><td valign=\"top\" style=\"width: 100px;\"><a href=\"");
			writer.Write(SPHttpUtility.HtmlUrlAttributeEncode(DescTitleUrl));
			writer.Write("\">");
			if (UsingFabricIcon == "true")
			{
				writer.Write("<i class=\"");
				writer.Write(SPHttpUtility.HtmlUrlAttributeEncode(PartIconLarge));
				writer.Write("\"></i>");
			}
			else
			{
				writer.Write("<img src=");
				writer.Write(SPHttpUtility.HtmlUrlAttributeEncode(PartIconLarge));
				writer.Write("/>");
			}
			writer.Write("</a></td>");
			writer.Write("<td><h2><a href=\"");
			writer.Write(SPHttpUtility.HtmlUrlAttributeEncode(DescTitleUrl));
			writer.Write("\">");
			writer.Write(SPHttpUtility.HtmlEncode(DescTitle));
			writer.Write("</a></h2>");
			writer.Write("<div class=\"ms-textLarge\">");
			writer.Write(SPHttpUtility.HtmlEncode(DescText));
			writer.Write("</div>");
			writer.Write("<div class='ms-webpart-zone ms-fullWidth'><div class='ms-webpartzone-cell ms-webpart-cell-vertical ms-fullWidth  s4-wpActive'");
			base.RenderWebPart(writer);
			writer.Write("</div></div></td></tr></table>");
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		CssRegistration.Register("dlcicons.css");
	}

	protected override void OnLoad(EventArgs e)
	{
		EnsureChildControls();
		base.OnLoad(e);
	}

	protected override void CreateChildControls()
	{
		if (ConditionalRender == "1" && !ShouldRenderWebPart())
		{
			return;
		}
		XsltListViewWebPart xsltListViewWebPart = new XsltListViewWebPart();
		xsltListViewWebPart.ID = WebPartListViewID;
		SPWeb web = SPContext.Current.Web;
		if (web == null)
		{
			ULS.SendTraceTag(9209880u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "DLPXsltListViewWebPart createhChildControls:cannot get currentweb");
			return;
		}
		string text = SPUrlUtility.CombineUrl(web.ServerRelativeUrl, ListUrl);
		SPList list = web.GetList(text);
		if (list == null)
		{
			ULS.SendTraceTag(9209881u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "DLPXsltListViewWebPart createhChildControls:cannot get list using listurl {0}", text);
			return;
		}
		SPView sPView = list.DefaultView;
		foreach (SPView view in list.Views)
		{
			if (view != null && view.BaseViewID.Equals(BaseViewID, StringComparison.OrdinalIgnoreCase))
			{
				sPView = view;
				break;
			}
		}
		xsltListViewWebPart.XmlDefinition = sPView.HtmlSchemaXml;
		xsltListViewWebPart.ViewGuid = sPView.ID.ToString("B");
		xsltListViewWebPart.ListDisplayName = list.Title;
		xsltListViewWebPart.ListUrl = text;
		xsltListViewWebPart.AllowConnect = true;
		xsltListViewWebPart.DisableViewSelectorMenu = true;
		xsltListViewWebPart.ChromeType = PartChromeType.None;
		xsltListViewWebPart.InplaceSearchEnabled = true;
		xsltListViewWebPart.DisableSaveAsNewViewButton = true;
		xsltListViewWebPart.PageSize = 3;
		Controls.Add(xsltListViewWebPart);
	}

	private bool ShouldRenderWebPart()
	{
		return !Microsoft.Office.RecordsManagement.Internal.Utility.IsSPOOrDlpEnableHybrid();
	}
}
