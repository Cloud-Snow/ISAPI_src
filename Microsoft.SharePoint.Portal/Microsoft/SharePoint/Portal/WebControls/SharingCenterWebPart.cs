using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SharingCenterWebPart : WebPart, IDesignTimeHtmlProvider
{
	private const string DocumentsIcon = "/_layouts/images/mysiteSCDocs.png";

	private const string PicturesIcon = "/_layouts/images/mysiteSCPics.png";

	private const string BlogIcon = "/_layouts/images/mysiteSCPosts.png";

	internal static string CreateBlogUrl => ResourceFilePath.GetResourceFileUrl(ResourceFileContext.LayoutsPageWithSubWeb, "MySite.aspx") + "?Blog=1";

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (Page is IPersonalPage { PersonalSite: not null })
		{
			CssRegistration.Register("Themable/portal.css");
			if (SearchCommon.IsIEBelow7(Page.Request.Browser))
			{
				ScriptLink.Register(Page, "portal.js", localizable: false, defer: true);
				SPPageContentManager.RegisterStartupScript(Page, GetType(), ClientID, "MySite_FixupPNGs('" + ClientID + "');");
			}
		}
		else
		{
			Hidden = true;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	string IDesignTimeHtmlProvider.GetDesignTimeHtml()
	{
		StringWriter stringWriter = new StringWriter(CultureInfo.CurrentCulture);
		HtmlTextWriter htmlTextWriter = new HtmlTextWriter(stringWriter);
		htmlTextWriter.Write("<table class=\"ms-my-sharingCenter\" cellpadding=\"0\" cellspacing=\"0\" id=\"");
		htmlTextWriter.Write(ClientID);
		htmlTextWriter.Write("\">\n<tr>\n");
		WriteIconCell(htmlTextWriter, "/_layouts/images/mysiteSCDocs.png", WCUtil.Text(LocStringId.MyPage_MyLists_DefaultList4_Text), 0, null);
		WriteSpacer(htmlTextWriter);
		WriteIconCell(htmlTextWriter, "/_layouts/images/mysiteSCPics.png", WCUtil.Text(LocStringId.MyPage_MyLists_DefaultList1_Text), 0, null);
		WriteSpacer(htmlTextWriter);
		WriteIconCell(htmlTextWriter, "/_layouts/images/mysiteSCPosts.png", WCUtil.Text(LocStringId.MySiteLeftNavMyInfoBlog), 0, null);
		htmlTextWriter.Write("</tr>\n");
		htmlTextWriter.Write("</table>\n");
		htmlTextWriter.Close();
		return stringWriter.ToString();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void RenderWebPart(HtmlTextWriter output)
	{
		if (Hidden)
		{
			return;
		}
		IPersonalPage personalPage = Page as IPersonalPage;
		if (personalPage == null && !SPContext.Current.IsDesignTime)
		{
			output.Write("<div class=\"ms-error\">");
			output.Write(WCUtil.Text(LocStringId.MyPersonalSpace_InvalidWorkspacesPart_Text));
			output.Write("</div>\n");
			return;
		}
		SPList sPList = null;
		SPList sPList2 = null;
		SPList sPList3 = null;
		bool flag = !SPContext.Current.IsDesignTime && personalPage.MyProfile != null && personalPage.Profile.ID == personalPage.MyProfile.ID;
		sPList = GetList(personalPage, SPListTemplateType.DocumentLibrary, LocStringId.MyPage_MyLists_DefaultList4_Text);
		sPList2 = GetList(personalPage, SPListTemplateType.PictureLibrary, LocStringId.MyPage_MyLists_DefaultList1_Text);
		sPList3 = GetBlogList(personalPage, out var blogWeb);
		try
		{
			output.Write("<table class=\"ms-my-sharingCenter\" cellpadding=\"0\" cellspacing=\"0\" id=\"");
			output.Write(ClientID);
			output.Write("\">\n<tr>\n");
			WriteIconCell(output, "/_layouts/images/mysiteSCDocs.png", sPList);
			WriteSpacer(output);
			WriteIconCell(output, "/_layouts/images/mysiteSCPics.png", sPList2);
			WriteSpacer(output);
			if (sPList3 != null)
			{
				WriteIconCell(output, "/_layouts/images/mysiteSCPosts.png", WCUtil.Text(LocStringId.MySiteLeftNavMyInfoBlog), flag ? sPList3.ItemCount : sPList3.GetItems(sPList3.DefaultView).Count, blogWeb.Url);
			}
			else
			{
				WriteIconCell(output, "/_layouts/images/mysiteSCPosts.png", WCUtil.Text(LocStringId.MySiteLeftNavMyInfoBlog), 0, flag ? CreateBlogUrl : null);
			}
			output.Write("</tr>\n");
			if (flag)
			{
				output.Write("<tr>\n");
				WriteLinkCell(output, LocStringId.MySiteSharingCenter_UploadDocuments, sPList);
				WriteSpacer(output);
				WriteLinkCell(output, LocStringId.MySiteSharingCenter_UploadPictures, sPList2);
				WriteSpacer(output);
				WriteLinkCell(output, LocStringId.MySiteSharingCenter_PostOnBlog, CreateBlogUrl);
				output.Write("</tr>\n");
			}
			output.Write("</table>\n");
		}
		finally
		{
			blogWeb?.Dispose();
		}
	}

	internal static SPList GetBlogList(IPersonalPage page, out SPWeb blogWeb)
	{
		if (page != null)
		{
			return GetBlogList(page.PersonalSite, out blogWeb);
		}
		blogWeb = null;
		return null;
	}

	internal static string GetBlogPostUrl(SPList blogList)
	{
		return UrlUtility.EnsureNoTrailingSlash(blogList.RootFolder.ServerRelativeUrl) + "/NewPost.aspx?Source=" + HttpUtility.UrlEncode(SPAlternateUrl.ContextUri.ToString());
	}

	private static SPList GetList(IPersonalPage page, SPListTemplateType template, LocStringId titleId)
	{
		if (page != null)
		{
			return GetList(page.PersonalWeb, template, titleId);
		}
		return null;
	}

	private static void WriteIconCell(HtmlTextWriter output, string icon, SPList list)
	{
		WriteIconCell(output, icon, (list == null) ? string.Empty : list.Title, list?.ItemCount ?? 0, list?.DefaultViewUrl);
	}

	private static void WriteIconCell(HtmlTextWriter output, string icon, string title, int count, string url)
	{
		output.Write("<td class=\"ms-linkCell ms-topCell\">");
		if (url != null)
		{
			output.Write("<a href=\"" + HttpUtility.HtmlAttributeEncode(url) + "\">");
		}
		output.Write(SPHttpUtility.HtmlEncode(title));
		output.Write(" (");
		output.Write(count.ToString(CultureInfo.CurrentCulture));
		output.Write(")");
		if (url != null)
		{
			output.Write("</a>");
		}
		output.Write("</td>\n");
	}

	private static void WriteLinkCell(HtmlTextWriter output, LocStringId textId, SPList list)
	{
		string url = ((list == null) ? null : (UrlUtility.EnsureNoTrailingSlash(list.ParentWebUrl) + "/_layouts/Upload.aspx?List=" + HttpUtility.UrlEncode(list.ID.ToString()) + "&Source=" + HttpUtility.UrlEncode(SPAlternateUrl.ContextUri.ToString())));
		WriteLinkCell(output, textId, url);
	}

	private static void WriteLinkCell(HtmlTextWriter output, LocStringId textId, string url)
	{
		output.Write("<td class=\"ms-linkCell ms-bottomCell\" >");
		if (url != null)
		{
			output.Write("<img src=\"/_layouts/images/rect.gif\" alt=\"\" /> ");
			output.Write("<a href=\"" + HttpUtility.HtmlAttributeEncode(url) + "\">");
			output.Write(WCUtil.Text(textId));
			output.Write("</a>");
		}
		output.Write("</td>\n");
	}

	private static void WriteSpacer(HtmlTextWriter output)
	{
		output.Write("<td><img class=\"ms-cellSpacing\" src=\"/_layouts/images/blank.gif\" alt=\"\" /></td>\n");
	}

	internal static SPList GetBlogList(SPSite personalSite, out SPWeb blogWeb)
	{
		if (personalSite != null)
		{
			string text = personalSite.RootWeb.Properties["urn:schemas-microsoft-com:sharepoint:portal:profile:BlogWebId"];
			if (!string.IsNullOrEmpty(text))
			{
				try
				{
					blogWeb = personalSite.OpenWeb(new Guid(text));
					return BlogViewUtility.GetList(blogWeb, SPListTemplateType.Posts);
				}
				catch (FileNotFoundException)
				{
				}
				catch (UnauthorizedAccessException)
				{
				}
			}
		}
		blogWeb = null;
		return null;
	}

	internal static SPList GetList(SPWeb personalWeb, SPListTemplateType template, LocStringId titleId)
	{
		SPList sPList = null;
		if (personalWeb != null)
		{
			string text = WCUtil.Text(htmlEncode: false, titleId);
			try
			{
				foreach (SPList list in personalWeb.Lists)
				{
					if (list.BaseTemplate == template && (list.Title.Equals(text, StringComparison.OrdinalIgnoreCase) || sPList == null) && !list.HasUniqueRoleAssignments && list.OnQuickLaunch)
					{
						sPList = list;
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1667904632u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SharingCenterWebPart.GetList exception for list {0} : {1}.", text, ex.ToString());
			}
		}
		return sPList;
	}

	public SharingCenterWebPart()
	{
	}
}
