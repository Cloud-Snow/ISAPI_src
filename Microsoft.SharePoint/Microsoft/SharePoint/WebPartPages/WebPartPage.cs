using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Permissions;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.ApplicationRuntime;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Inherits from System.Web.UI.Page to implement a Web Part Page.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
public class WebPartPage : DeltaPage, IRequiresSessionState
{
	private LiteralControl _beginToolPaneTable;

	private LiteralControl _middleTable;

	private LiteralControl _endTable;

	private bool _exclusion;

	private IList<IDeferredRender> _deferredRenderControls;

	internal UpdatePanel panelZone;

	internal WebPartZone wpz;

	private SPWebPartManager SPWebPartManager => WebPartManager.GetCurrentWebPartManager(this) as SPWebPartManager;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartPage" /> class.</summary>
	public WebPartPage()
	{
		_exclusion = false;
		HttpContext current = HttpContext.Current;
		if (current != null)
		{
			SPRequestModuleData requestData = SPRequestModuleData.GetRequestData(current, null, allowCreate: false);
			if (requestData == null)
			{
				_exclusion = true;
			}
		}
		if (_exclusion)
		{
			SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
			if (contextWeb != null)
			{
				Utility.SetThreadCulture(contextWeb);
			}
		}
	}

	/// <summary>Releases all resources used by the WebPartPage base class.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Dispose()
	{
		base.Dispose();
	}

	private void EmitHiddenWebPartZone()
	{
		if (ScriptManager.GetCurrent(Page) == null)
		{
			return;
		}
		SPWebPartManager sPWebPartManager = SPWebPartManager;
		WebPartZone webPartZone = new WebPartZone();
		webPartZone.ID = "wpz";
		webPartZone.PartChromeType = PartChromeType.TitleOnly;
		if (Context == null || Context.Request == null || (string.IsNullOrEmpty(SPRequestParameterUtility.GetValue<string>(Context.Request, "wpcmVal", SPRequestParameterSource.Form)) && string.IsNullOrEmpty(SPRequestParameterUtility.GetValue<string>(Context.Request, "_wpcmWpid", SPRequestParameterSource.Form))))
		{
			webPartZone.AllowLayoutChange = false;
		}
		sPWebPartManager.Register(webPartZone);
		wpz = webPartZone;
		Literal literal = new Literal();
		Literal literal2 = new Literal();
		literal.Text = "<div style='display:none' id='hidZone'>";
		literal2.Text = "</div>";
		UpdatePanel updatePanel = null;
		if (SPUtility.ContextCompatibilityLevel < 15)
		{
			updatePanel = new UpdatePanel();
			updatePanel.ID = "panelZone";
			updatePanel.UpdateMode = UpdatePanelUpdateMode.Conditional;
			updatePanel.ContentTemplateContainer.Controls.Add(literal);
			updatePanel.ContentTemplateContainer.Controls.Add(webPartZone);
			updatePanel.ContentTemplateContainer.Controls.Add(literal2);
		}
		Control control = (string.IsNullOrEmpty(base.MainContentID) ? null : Page.Form.FindControl(base.MainContentID));
		if (control != null)
		{
			if (SPUtility.ContextCompatibilityLevel >= 15)
			{
				control.Controls.Add(literal);
				control.Controls.Add(webPartZone);
				control.Controls.Add(literal2);
			}
			else
			{
				control.Controls.Add(updatePanel);
			}
		}
		else if (SPUtility.ContextCompatibilityLevel >= 15)
		{
			Page.Form.Controls.Add(literal);
			Page.Form.Controls.Add(webPartZone);
			Page.Form.Controls.Add(literal2);
		}
		else
		{
			Page.Form.Controls.Add(updatePanel);
		}
		if (SPUtility.ContextCompatibilityLevel < 15)
		{
			panelZone = updatePanel;
		}
		string text = string.Empty;
		if (Context != null && Context.Request != null && Context.Request.Form != null)
		{
			text = SPRequestParameterUtility.GetValue<string>(Context.Request, "wpcmVal", SPRequestParameterSource.Form);
		}
		if (text == null)
		{
			text = string.Empty;
		}
		SPPageContentManager.RegisterHiddenField(Page, "_wpcmWpid", "");
		SPPageContentManager.RegisterHiddenField(Page, "wpcmVal", text);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
	}

	/// <summary>Handles the System.Web.UI.Control.Init event that occurs as an instance of the Web Part Page is being created.</summary>
	/// <param name="e">System.EventArgs that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		if (base.Form != null)
		{
			SPWebPartManager sPWebPartManager = SPWebPartManager;
			if (sPWebPartManager != null)
			{
				if (!Utility.CheckForCustomToolpane(this))
				{
					EmitHiddenWebPartZone();
				}
				sPWebPartManager.m_pageDisplayMode = sPWebPartManager.GetDisplayMode();
				if (sPWebPartManager.Zones != null && sPWebPartManager.Zones.Count > 0)
				{
					ToolPaneCreationAndInitialization(base.Form, sPWebPartManager.m_pageDisplayMode);
				}
			}
			else
			{
				SPPageContentManager.RegisterClientScriptBlock(Page, typeof(WebPartPage), "FormNameVariable", "var MSOWebPartPageFormName = '" + base.Form.Name + "';\n");
			}
			base.Form.Load += FormOnLoad;
		}
		if (_exclusion)
		{
			SPRequestModule.SetBrowserCacheHeaders(this, Context);
		}
	}

	protected override void Render(HtmlTextWriter writer)
	{
		base.Render(writer);
		RenderDeferredContent(writer);
	}

	private void RenderDeferredContent(HtmlTextWriter writer)
	{
		if (_deferredRenderControls == null || _deferredRenderControls.Count <= 0)
		{
			return;
		}
		Page.Response.Flush();
		foreach (IDeferredRender item in _deferredRenderControls.OrderBy((IDeferredRender c) => c.Priority))
		{
			item.PostRender(writer);
			Page.Response.Flush();
		}
	}

	public void RegisterDeferredRenderControl(IDeferredRender control)
	{
		_deferredRenderControls = _deferredRenderControls ?? new List<IDeferredRender>();
		_deferredRenderControls.Add(control);
	}

	private void FormOnLoad(object sender, EventArgs e)
	{
		if (HttpContext.Current == null)
		{
			return;
		}
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		if (contextWeb != null)
		{
			SPWebPartManager.RegisterOWSScript(this, this, contextWeb);
			if (Page.Items["FormDigestRegistered"] == null)
			{
				string bstrUrl = SPGlobal.GetVTIRequestUrl(Context.Request, null).ToString();
				SPStringCallback sPStringCallback = new SPStringCallback();
				contextWeb.Request.RenderFormDigest(bstrUrl, sPStringCallback);
				SPPageContentManager.RegisterHiddenField(Page, "__REQUESTDIGEST", SPHttpUtility.NoEncode(sPStringCallback.StringResult));
				FormDigest.RegisterDigestUpdateClientScriptBlockIfNeeded(this, this);
				Page.Items["FormDigestRegistered"] = true;
			}
		}
	}

	private void ToolPaneCreationAndInitialization(HtmlForm form, WebPartDisplayMode displayMode)
	{
		Control control = form.FindControl("DeltaPlaceHolderMain");
		if (control == null)
		{
			control = form.FindControl("MSO_ContentDiv");
			if (control == null)
			{
				control = form;
			}
		}
		CreateToolPanePlaceHolders(control);
		if (displayMode != WebPartManager.BrowseDisplayMode && displayMode != WebPartManager.DesignDisplayMode)
		{
			CreateToolPane(control);
			CreatePlaceHolderCatalogZone(control);
		}
	}

	private void CreatePlaceHolderCatalogZone(Control ctrl)
	{
		ctrl.Controls.Add(new PlaceHolderCatalogZone());
	}

	private void CreateToolPane(Control ctrl)
	{
		try
		{
			if (SPWebPartManager != null && SPWebPartManager.toolPane == null)
			{
				_middleTable = new LiteralControl();
				_endTable = new LiteralControl();
				ctrl.Controls.Add(_middleTable);
				_endTable.Text = "</td></tr></table>";
				SPPageContentManager.RegisterStartupScript(DeltaPage.FilterControl(this), typeof(WebPartPage), "MSOTlPn_CheckUrl", "MSOTlPn_CheckUrl(); ");
				if (SPWebPartManager.IE50UpRender)
				{
					_beginToolPaneTable.Text = "<table id='MSO_tblPageBody' cellpadding=\"0\" cellspacing=\"0\" border=\"0\" style=\"height:100%;width:100%;\"><tr><td valign=\"top\"><div id='MSOTlPn_WebPartPageDiv' style=\"width:100%;height:100%;\">";
					_middleTable.Text = "</div></td><td id='MSOTlPn_MainTD' valign=\"top\" style=\"width:" + (Utility.CheckForCustomToolpane(this) ? "145" : "225") + "px\">";
				}
				else
				{
					_beginToolPaneTable.Text = "<table id='MSO_tblPageBody' cellpadding=\"0\" cellspacing=\"0\" border=\"0\" style=\"height:100%;width:100%;\"><tr><td valign=\"top\"><table id='MSOTlPn_WebPartPageDiv' style=\"width:100%;height:100%;\"><tr><td valign=\"top\">";
					_middleTable.Text = "</td></tr></table></td><td onresize='javascript:MSOTlPn_Resize(this);' id='MSOTlPn_MainTD' valign=\"top\" style=\"width:225px\">";
				}
				ctrl.Controls.Add(new ToolPane());
				ctrl.Controls.Add(_endTable);
			}
		}
		catch (Exception ex)
		{
			ULS.ShipAssertTag(943285861u, ULSCat.msoulscat_WSS_WebParts, false, ex.Message);
		}
	}

	private void CreateToolPanePlaceHolders(Control ctrl)
	{
		_beginToolPaneTable = new LiteralControl();
		ctrl.Controls.AddAt(0, _beginToolPaneTable);
	}

	internal void CleanToolPanePlaceHolders()
	{
		if (_beginToolPaneTable != null)
		{
			_beginToolPaneTable.Text = string.Empty;
		}
		if (_middleTable != null)
		{
			_middleTable.Text = string.Empty;
		}
		if (_endTable != null)
		{
			_endTable.Text = string.Empty;
		}
	}
}
