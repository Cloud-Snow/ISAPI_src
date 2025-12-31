using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Threading;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public class AlternateCssPage : BasePublishingPage
{
	protected HtmlTextArea textArea;

	protected Literal cssUrl;

	protected Button saveAndPublish;

	protected Button save;

	protected Button cancel;

	private string url;

	protected override SPBasePermissions RightsRequired => CommonUtilities.DesignerRequiredRightsMask;

	protected string Url => url ?? (url = base.Web.GetAlternateCssUrl());

	private SPFile CreateEmptyFile()
	{
		ULS.SendTraceTag(1892829u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "AlternateCssPage: CreateEmptyFile called for {0}.", Url);
		SPFile file = null;
		CmsSecurityUtilities.RunWithAllowUnsafeUpdates(base.Web, delegate
		{
			SPFolder folder = base.Web.GetFolder(SPUrlUtility.CombineUrl("_catalogs/masterpage", Thread.CurrentThread.CurrentUICulture.Name));
			string s = "/*" + (GetGlobalResourceObject("cms", "alternatecss_defaultheader") as string) + "*/" + Environment.NewLine;
			file = folder.Files.Add(Path.GetFileName(Url), Encoding.UTF8.GetBytes(s), overwrite: true);
		});
		return file;
	}

	private void EnsureFile(SPWeb web, Action<SPFile> action)
	{
		ULS.SendTraceTag(1892830u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "AlternateCssPage: EnsureFile called for {0}.", Url);
		if (!web.TryGetAlternateCssFile(out var file))
		{
			ULS.SendTraceTag(1892831u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "AlternateCssPage: File '{0}' couldn't be retrieved from the SPWeb, creating it.", Url);
			file = CreateEmptyFile();
		}
		action(file);
	}

	private void UpdateWeb()
	{
		SPWeb web = base.Web;
		string alternateCssUrl = Url;
		bool flag = true;
		if (web.DoesUserHavePermissions(SPBasePermissions.ManageWeb))
		{
			if (flag)
			{
				CmsSecurityUtilities.RunWithAllowUnsafeUpdates(base.Web, delegate
				{
					UpdateCssUrlWithVersion(web, alternateCssUrl);
				});
			}
			else
			{
				UpdateCssUrlWithVersion(web, alternateCssUrl);
			}
		}
		else
		{
			CommonUtilities.RunWithElevatedSiteAndWebEx(web.Site, web, flag, isImpersonationStateCheckBypassed: false, delegate(SPSite elevatedSite, SPWeb elevatedWeb, bool refreshSite)
			{
				UpdateCssUrlWithVersion(elevatedWeb, alternateCssUrl);
			});
		}
	}

	private bool WebNeedsUpdate(SPWeb web)
	{
		if (Page.IsPostBack)
		{
			return true;
		}
		int num = Url.IndexOf('?');
		int num2 = web.AlternateCssUrl.IndexOf('?');
		if (num == 0)
		{
			return false;
		}
		string text = ((num > 0) ? Url.Substring(0, num) : Url);
		string value = ((num2 > 0) ? web.AlternateCssUrl.Substring(0, num2) : web.AlternateCssUrl);
		return !text.Equals(value, StringComparison.Ordinal);
	}

	private static void UpdateCssUrlWithVersion(SPWeb web, string fileUrl)
	{
		string text = (web.AlternateCssUrl = SmallBusinessWebsiteFeature.GetVersionedFileUrl(fileUrl));
		web.Update();
		ULS.SendTraceTag(3028430u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "AlternateCssPage: Set web property AlternateCssUrl = '{0}'.", text);
	}

	private void OpenFile()
	{
		EnsureFile(base.Web, delegate(SPFile file)
		{
			using Stream stream = file.OpenBinaryStream();
			textArea.Value = new StreamReader(stream, Encoding.UTF8).ReadToEnd();
			ULS.SendTraceTag(1892832u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "AlternateCssPage: File '{0}' opened.", Url);
		});
		if (WebNeedsUpdate(base.Web))
		{
			ULS.SendTraceTag(3028431u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "AlternateCssPage: File opened and needs update.", Url);
			UpdateWeb();
		}
	}

	private void Save(bool keepFileCheckedOut)
	{
		if (!base.Web.DoesUserHavePermissions(RightsRequired))
		{
			throw new UnauthorizedAccessException();
		}
		EnsureFile(base.Web, delegate(SPFile file)
		{
			byte[] bytes = Encoding.UTF8.GetBytes(textArea.Value);
			using (MemoryStream file2 = new MemoryStream(bytes, writable: true))
			{
				file.SaveBinary(file2);
				ULS.SendTraceTag(2213698u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "AlternateCssPage: File '{0}' is saved.", Url);
			}
			bool flag = file.Level == SPFileLevel.Checkout || file.CheckOutType != SPFile.SPCheckOutType.None;
			bool enableMinorVersions = file.Item.ParentList.EnableMinorVersions;
			ULS.SendTraceTag(3028432u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "AlternateCssPage: File level = '{0}'. CheckedOutType = '{1}'.", file.Level, file.CheckOutType);
			if (keepFileCheckedOut && !flag)
			{
				file.CheckOut();
				ULS.SendTraceTag(3028433u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "AlternateCssPage: File '{0}' is checked-out.", Url);
				if (file.Item.ParentList.DraftVersionVisibility != DraftVisibilityType.Author)
				{
					file.Item.ParentList.DraftVersionVisibility = DraftVisibilityType.Author;
					file.Item.ParentList.Update();
					ULS.SendTraceTag(3028434u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "AlternateCssPage: Master page galery DraftVersionVisibility is set to 'Author'.");
				}
			}
			else if (!keepFileCheckedOut && (flag || file.Level != SPFileLevel.Published))
			{
				if (flag)
				{
					file.CheckIn(string.Empty, (!enableMinorVersions) ? SPCheckinType.MajorCheckIn : SPCheckinType.MinorCheckIn);
				}
				if (file.Level != SPFileLevel.Published && enableMinorVersions)
				{
					file.Publish(string.Empty);
				}
				ULS.SendTraceTag(3028435u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "AlternateCssPage: File '{0}' is checked-in and published.", Url);
			}
		});
		UpdateWeb();
	}

	private void ShowInfoStatus()
	{
		string text = GetGlobalResourceObject("cms", "alternatecss_info_title") as string;
		string text2 = string.Format(CultureInfo.CurrentCulture, GetGlobalResourceObject("cms", "alternatecss_info") as string, new object[1] { Url });
		StringBuilder stringBuilder = new StringBuilder("_spBodyOnLoadFunctions.push(function(){", 256);
		stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "setStatusPriColor(addStatus(\"{0}\",\"{1}\",false),\"white\");", new object[2] { text, text2 });
		SPPageContentManager.RegisterStartupScript(this, typeof(AlternateCssPage), "status", stringBuilder.Append("});").ToString());
	}

	protected override void OnLoad(EventArgs e)
	{
		if (!base.IsPostBack)
		{
			OpenFile();
		}
		ShowInfoStatus();
		cssUrl.Text = base.Web.GetAlternateCssUrl();
		base.OnLoad(e);
	}

	protected void save_Click(object sender, EventArgs e)
	{
		Save(keepFileCheckedOut: true);
		EndRequest();
	}

	protected void saveAndPublish_Click(object sender, EventArgs e)
	{
		Save(keepFileCheckedOut: false);
		EndRequest();
	}

	private void EndRequest()
	{
		if ("1".Equals(base.Request.QueryString["IsDlg"], StringComparison.Ordinal))
		{
			base.Response.Clear();
			base.Response.Write("<script type=\"text/javascript\">frameElement.commonModalDialogClose(true,null);</script>");
			base.Response.End();
		}
		else
		{
			SPUtility.Redirect(base.Web.ServerRelativeUrl, SPRedirectFlags.Default, Context);
		}
	}
}
