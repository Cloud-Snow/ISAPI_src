using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public abstract class SPAddReportPage : LayoutsPageBase
{
	public Microsoft.SharePoint.WebControls.InputFormTextBox TextBoxFileName;

	public Microsoft.SharePoint.WebControls.InputFormTextBox TextBoxDescription;

	public Microsoft.SharePoint.WebControls.InputFormCustomValidator PageLevelError;

	protected bool fileNameValid = true;

	protected bool attemptedCreation;

	private SPDocumentLibrary listFromCookie;

	private string folderFromCookie;

	private SPDocumentLibrary listFromQs;

	private string ListCookieName => "AddDashboardPage_DocLib_" + SPContext.Current.Web.ID.ToString();

	private string FolderCookieName => "AddDashboardPage_Folder_" + SPContext.Current.Web.ID.ToString();

	protected virtual SPDocumentLibrary CurrentDocLib => GetListFromQueryString(throwIfNotFound: true);

	public override void Validate()
	{
		if (Page.IsPostBack)
		{
			base.Validate();
		}
	}

	protected SPDocumentLibrary GetListFromQueryString(bool throwIfNotFound)
	{
		if (listFromQs == null)
		{
			string value = SPRequestParameterUtility.GetValue<string>(Page.Request, "List");
			SPWeb web = SPContext.Current.Web;
			if (string.IsNullOrEmpty(value))
			{
				if (throwIfNotFound)
				{
					ULS.SendTraceTag(930116196u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "List ID is missing when trying to create report page: {0}.  Url is {1}", TextBoxFileName.Text, SPAlternateUrl.ContextUri.OriginalString);
					throw new ArgumentException(StringResourceManager.GetString(LocStringId.SiteAdminCreateDashboard_ListIDMissing_Error_Text));
				}
			}
			else
			{
				try
				{
					listFromQs = (SPDocumentLibrary)web.Lists[new Guid(value)];
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(930116197u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "List ID is invalid when trying to create report page: {0}.  Report ID is: {1}.  Exception: {2}", TextBoxFileName.Text, value, ex.ToString());
					throw new ArgumentException(StringResourceManager.GetString(LocStringId.SiteAdminCreateDashboard_ListIDInvalid_Error_Text));
				}
			}
		}
		return listFromQs;
	}

	protected SPDocumentLibrary GetListFromCookie()
	{
		EnsureListAndFolderFromCookie();
		return listFromCookie;
	}

	protected string GetFolderFromCookie()
	{
		EnsureListAndFolderFromCookie();
		return folderFromCookie;
	}

	protected void SaveListAndFolderToCookies(string list, string folder)
	{
		HttpCookieCollection cookies = HttpContext.Current.Response.Cookies;
		cookies[ListCookieName].Value = list;
		cookies[FolderCookieName].Value = folder;
	}

	private void EnsureListAndFolderFromCookie()
	{
		if (listFromCookie != null && !string.IsNullOrEmpty(folderFromCookie))
		{
			return;
		}
		HttpCookieCollection cookies = HttpContext.Current.Request.Cookies;
		string text = ((cookies[ListCookieName] == null) ? string.Empty : cookies[ListCookieName].Value);
		string value = ((cookies[FolderCookieName] == null) ? string.Empty : cookies[FolderCookieName].Value);
		if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(value))
		{
			return;
		}
		try
		{
			Guid uniqueID = new Guid(text);
			listFromCookie = SPContext.Current.Web.Lists[uniqueID] as SPDocumentLibrary;
			if (listFromCookie != null)
			{
				folderFromCookie = value;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(926036586u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "Encountered an error while trying to decode cookies containing new dashboard location information: {0}.", new object[1] { ex.ToString() }));
			listFromCookie = null;
			folderFromCookie = string.Empty;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		SetLimits();
		if (!Page.IsPostBack)
		{
			string value = ((!string.IsNullOrEmpty(SPRequestParameterUtility.GetValue<string>(Page.Request, "Source")) && SPUtility.RedirectValidate(SPRequestParameterUtility.GetValue<string>(Page.Request, "Source"), Context)) ? SPRequestParameterUtility.GetValue<string>(Page.Request, "Source") : ((Page.Request.UrlReferrer != null && SPUtility.RedirectValidate(Page.Request.UrlReferrer.AbsoluteUri, Context)) ? Page.Request.UrlReferrer.AbsoluteUri : ((CurrentDocLib == null) ? SPContext.Current.Web.Url : CurrentDocLib.DefaultViewUrl)));
			ViewState["Referrer"] = value;
		}
		base.OnLoad(e);
	}

	protected override void OnPreRender(EventArgs e)
	{
		if (Page.IsPostBack && !attemptedCreation && !string.IsNullOrEmpty(TextBoxFileName.Text) && fileNameValid)
		{
			createPage();
		}
		base.OnPreRender(e);
	}

	protected abstract string CreateReportPage();

	protected void ButtonCancel_Click(object sender, EventArgs e)
	{
		Redirect();
	}

	protected void ButtonOk_Click(object sender, EventArgs e)
	{
		if (Page.IsValid && !attemptedCreation && fileNameValid)
		{
			createPage();
		}
	}

	protected void TextBoxFileName_ServerValidate(object sender, ServerValidateEventArgs e)
	{
		if (string.IsNullOrEmpty(TextBoxFileName.Text))
		{
			e.IsValid = false;
			fileNameValid = false;
			((Microsoft.SharePoint.WebControls.InputFormCustomValidator)sender).ErrorMessage = StringResourceManager.GetString(LocStringId.SiteAdminCreateDashboard_FileNameMissing_Error_Text);
		}
		else if (SPHttpUtility.UrlKeyValueDecode(TextBoxFileName.Text).IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 || SPHttpUtility.UrlKeyValueDecode(TextBoxFileName.Text).IndexOfAny(new char[2] { '{', '}' }) >= 0)
		{
			e.IsValid = false;
			fileNameValid = false;
			((Microsoft.SharePoint.WebControls.InputFormCustomValidator)sender).ErrorMessage = StringResourceManager.GetString(LocStringId.SiteAdminCreateDashboard_PathNotValid_Error_Text);
		}
		else
		{
			e.IsValid = true;
		}
	}

	private void SetLimits()
	{
		TextBoxFileName.MaxLength = 123;
		TextBoxFileName.Focus();
		TextBoxDescription.MaxLength = 255;
	}

	private void Redirect()
	{
		if (!SPUtility.Redirect(ViewState["Referrer"].ToString(), SPRedirectFlags.DoNotEncodeUrl, Context))
		{
			ULS.SendTraceTag(930116200u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "why does redirect fail!, url: {0}", ViewState["Referrer"].ToString());
		}
	}

	private void createPage()
	{
		attemptedCreation = true;
		string text;
		try
		{
			text = CreateReportPage();
		}
		catch (ArgumentException ex)
		{
			PageLevelError.ErrorMessage = ex.Message;
			PageLevelError.IsValid = false;
			return;
		}
		if (text != null)
		{
			SPUtility.Redirect(text, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
	}

	protected System.Web.UI.WebControls.WebParts.WebPart AddWebPart(string dwpFileName, SPSite currentSite, SPLimitedWebPartManager currentWPManager, string zoneID)
	{
		if (currentSite == null || currentWPManager == null)
		{
			ULS.SendTraceTag(930116201u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Why is currentSite or currentWPManager null?");
			return null;
		}
		try
		{
			SPWeb rootWeb = currentSite.RootWeb;
			string url = rootWeb.Url + "/_catalogs/wp/" + dwpFileName;
			string fileAsString = rootWeb.GetFileAsString(url);
			XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(fileAsString));
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			string errorMessage;
			System.Web.UI.WebControls.WebParts.WebPart webPart = (Microsoft.SharePoint.WebPartPages.WebPart)currentWPManager.ImportWebPart(xmlTextReader, out errorMessage);
			currentWPManager.AddWebPart(webPart, zoneID, 1);
			currentWPManager.SaveChanges(webPart);
			return webPart;
		}
		catch (FileNotFoundException ex)
		{
			ULS.SendTraceTag(930116202u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Cannot find the dwp file {0}, exception is {1}", dwpFileName, ex.Message);
			return null;
		}
		catch (SPException ex2)
		{
			ULS.SendTraceTag(930116203u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception occurred when adding the dwp {0}, exception is {1}", dwpFileName, ex2.Message);
			return null;
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(930116204u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception occurred when adding the dwp {0}, exception is {1}", dwpFileName, ex3.Message);
			return null;
		}
	}
}
