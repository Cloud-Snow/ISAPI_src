using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Portal.UserProfiles;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.Demand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:SharedWithMeViewWebPart")]
public class SharedWithMeViewWebPart : Microsoft.SharePoint.WebPartPages.WebPart, IWebPartPageComponentProvider
{
	private XsltListViewWebPart m_xlvWebPart;

	private bool isDocumentsWeHaveInCommonView;

	public WebPartContextualInfo WebPartContextualInfo
	{
		get
		{
			try
			{
				if (m_xlvWebPart == null)
				{
					return null;
				}
				WebPartContextualInfo webPartContextualInfo = m_xlvWebPart.WebPartContextualInfo;
				if (webPartContextualInfo != null)
				{
					webPartContextualInfo.ConvertableToNormalTab = true;
				}
				return webPartContextualInfo;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1680985u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:SharedWithMeViewWebPart.WebPartContextualInfo:Exception", ex.ToString());
				throw;
			}
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		ScriptLink.RegisterOnDemand(Page, "SP.UI.DocumentsSharedWithMe.js", localizable: false);
		ScriptLink.RegisterOnDemand(Page, "followingcommon.js", localizable: false);
		SPRibbon current = SPRibbon.GetCurrent(Page);
		if (current != null)
		{
			current.TrimById("Ribbon.Document");
			current.TrimById("Ribbon.Library");
		}
		isDocumentsWeHaveInCommonView = SPRequestParameterUtility.TryGetValue<bool>(Page.Request, "DocumentsWeHaveInCommon");
		Control control = Page.Master.FindControl("PlaceHolderPageTitleInTitleArea");
		checked
		{
			if (control != null)
			{
				if (Page is PersonalWebPartPage { ShouldRegisterProfileHeaderScript: not false } && !SPPageContentManager.IsStartupScriptRegistered(Page, Page.GetType(), "SharedWithMe_UpdateMySiteDocumentsTitleLinks"))
				{
					string text = (isDocumentsWeHaveInCommonView ? "true" : "false");
					string script = "SP.SOD.executeFunc('portal.js', 'MySite_UpdateMySiteDocumentsTitleLinks', function () {\r\n                                MySite_UpdateMySiteDocumentsTitleLinks(" + text + ");});";
					SPPageContentManager.RegisterStartupScript(Page, Page.GetType(), "SharedWithMe_UpdateMySiteDocumentsTitleLinks", script);
				}
				EncodedLiteral encodedLiteral = new EncodedLiteral();
				if (isDocumentsWeHaveInCommonView)
				{
					encodedLiteral.Text = SPHttpUtility.HtmlEncode(SPUtility.GetLocalizedString("$Resources:spscore,DocumentsWeHaveInCommon_Title;", null, (uint)CultureInfo.CurrentUICulture.LCID));
				}
				else
				{
					encodedLiteral.Text = SPUtility.GetLocalizedString("$Resources:spscore,PeopleFeatures_DocumentsSharedWithMeView_Text;", null, (uint)CultureInfo.CurrentUICulture.LCID);
				}
				control.Controls.Clear();
				control.Controls.Add(encodedLiteral);
			}
		}
	}

	protected override void RenderWebPart(HtmlTextWriter writer)
	{
		try
		{
			base.RenderWebPart(writer);
			RenderListData();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1680986u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:SharedWithMeViewWebPart.RenderWebPart:Exception", ex.ToString());
			throw;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		try
		{
			EnsureChildControls();
			base.OnLoad(e);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1680987u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:SharedWithMeViewWebPart.OnLoad:Exception", ex.ToString());
			throw;
		}
	}

	protected override void CreateChildControls()
	{
		try
		{
			base.CreateChildControls();
			if (SPContext.Current != null && m_xlvWebPart == null)
			{
				SPList list = SPContext.Current.List;
				SPView viewByBaseViewId = list.Views.GetViewByBaseViewId("54");
				XsltListViewWebPart xsltListViewWebPart = (XsltListViewWebPart)SPWebPartManager.CreateWebPartFromList(list);
				xsltListViewWebPart.ID = "idSharedWithMeViewWebPart";
				xsltListViewWebPart.ViewFlag = "1";
				xsltListViewWebPart.XmlDefinition = viewByBaseViewId.HtmlSchemaXml;
				xsltListViewWebPart.ViewGuid = viewByBaseViewId.ID.ToString("B").ToUpper(CultureInfo.InvariantCulture);
				xsltListViewWebPart.ListDisplayName = list.Title;
				xsltListViewWebPart.ListUrl = SPUrlUtility.CombineUrl(list.ParentWeb.ServerRelativeUrl, list.RootFolder.Url);
				xsltListViewWebPart.ChromeType = PartChromeType.None;
				xsltListViewWebPart.DisableColumnFiltering = true;
				xsltListViewWebPart.InplaceSearchEnabled = false;
				xsltListViewWebPart.DisableViewSelectorMenu = true;
				Controls.Add(xsltListViewWebPart);
				m_xlvWebPart = xsltListViewWebPart;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1680988u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:SharedWithMeViewWebPart.CreateChildControls:Exception", ex.ToString());
			throw;
		}
	}

	private void RenderListData()
	{
		using (new SPMonitoredScope("SharedWithMeViewWebPart.RenderListData"))
		{
			string text = null;
			text = ((!isDocumentsWeHaveInCommonView) ? SharedWithMeViewWorker.GetListDataScript(m_xlvWebPart.Qualifier, "Modified", isAscendingSort: false, 0, 30) : GetListDataScriptForDocumentsWeHaveInCommonView(0, 30, isAscendingSort: false));
			string script = "document.getElementById('WebPart' + '" + m_xlvWebPart.Qualifier + "').style.display = 'block';";
			string script2 = "document.getElementById('WebPart' + '" + base.Qualifier + "').style.display = 'block';";
			SPPageContentManager.RegisterStartupScript(Page, typeof(XsltListViewWebPart), m_xlvWebPart.ViewGuid, text);
			SPPageContentManager.RegisterStartupScript(Page, typeof(XsltListViewWebPart), m_xlvWebPart.ViewGuid, script);
			SPPageContentManager.RegisterStartupScript(Page, typeof(XsltListViewWebPart), m_xlvWebPart.ViewGuid, script2);
		}
	}

	private string GetListDataScriptForDocumentsWeHaveInCommonView(int startRow, int rowLimit, bool isAscendingSort)
	{
		string text = string.Empty;
		string text2 = string.Empty;
		if (Page is IPersonalPage { Profile: not null } personalPage)
		{
			text = personalPage.Profile.DisplayName;
			if (SPContext.Current != null && SPContext.Current.Web != null && string.Equals(personalPage.Profile.AccountName, SPContext.Current.Web.CurrentUser.LoginName, StringComparison.Ordinal))
			{
				ULS.SendTraceTag(7899289u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "The 2 DocumentsWeHaveInCommon users are the same user! Tenant: {0}", SPContext.Current.SiteSubscription.Id.Id);
			}
		}
		if (SPContext.Current != null && SPContext.Current.Web != null)
		{
			text2 = MySiteDocumentLibraryUtil.GetMySiteDocumentLibraryListUrl(SPContext.Current.Web);
		}
		string script = "\r\n                        var _sharedWitMeViewCtx;\r\n                        for (var ctxName in g_ctxDict)\r\n                        {\r\n                            if (g_ctxDict[ctxName].wpq == '" + m_xlvWebPart.Qualifier + "')\r\n                            {\r\n                                _sharedWitMeViewCtx = g_ctxDict[ctxName];\r\n                                break;\r\n                            }\r\n                        }\r\n                        var _sharedWithPersonCtx = {};\r\n                        _sharedWithPersonCtx.PersonName = '" + text + "';\r\n                        _sharedWithPersonCtx.DocumentLibraryUrl = '" + text2 + "'\r\n                        _sharedWitMeViewCtx.SharedWithPersonContext = _sharedWithPersonCtx;\r\n                        ";
		SPPageContentManager.RegisterStartupScript(Page, typeof(XsltListViewWebPart), "SharedWithPersonView_" + m_xlvWebPart.ViewGuid, script);
		return SharedWithPersonViewWorker.GetListDataScript(m_xlvWebPart.Qualifier, "Modified", isAscendingSort, startRow, rowLimit, text, text2, onlyDocuments: false);
	}
}
