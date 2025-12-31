using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Meetings;

/// <summary>Initialize a new instance of the <see cref="T:Microsoft.SharePoint.Meetings.MtgUtility" /> class.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class MtgUtility
{
	private const string s_strPageLibViewFields = "<FieldRef Name=\"Description\"></FieldRef><FieldRef Name=\"BaseName\"></FieldRef><FieldRef Name=\"FSObjType\"></FieldRef><FieldRef Name=\"FileLeafRef\"></FieldRef><FieldRef Name=\"FileDirRef\"></FieldRef><FieldRef Name=\"File_x0020_Type\"></FieldRef><FieldRef Name=\"Last_x0020_Modified\" TextOnly=\"TRUE\"/>";

	/// <summary>Gets a string that specifies that the Web Part cannot be displayed for this meeting workspace.</summary>
	/// <returns>An HTML-encoded string.</returns>
	public static string NonMWSWPHtml
	{
		get
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("<div style=\"padding:10px\">");
			stringBuilder.Append("<b>" + SPHttpUtility.HtmlEncode(WebPartPageResource.GetString("MtgErrCantDisplayWebPart")) + "</b><br/><ul type=\"disc\" style=\"margin-top:5px;\"><li>");
			stringBuilder.Append(SPHttpUtility.HtmlEncode(WebPartPageResource.GetString("NonMtgWPContent")));
			stringBuilder.Append("</li></ul></div>");
			return stringBuilder.ToString();
		}
	}

	private MtgUtility()
	{
	}

	/// <summary>Gets the SharePoint list that represents all the meeting workspace pages for a site.</summary>
	/// <returns>The document library for the SharePoint site that contains only the <see cref="T:Microsoft.SharePoint.SPList" /> items for the meeting workspace pages for the specified site.</returns>
	/// <param name="spWeb">
	///   <see cref="T:Microsoft.SharePoint.SPWeb" /> that contains a meeting workspace list and other lists that are appropriate to the site.</param>
	public static SPDocumentLibrary GetHomepageLib(SPWeb spWeb)
	{
		if (spWeb == null)
		{
			return null;
		}
		SPListCollection lists = spWeb.Lists;
		lists.IncludeRootFolder = true;
		SPDocumentLibrary result = null;
		foreach (SPList item in lists)
		{
			if (item.BaseTemplate == SPListTemplateType.HomePageLibrary)
			{
				result = item as SPDocumentLibrary;
				break;
			}
		}
		return result;
	}

	/// <summary>Queries the specified folder for items to list on the Windows SharePoint Services page.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItemCollection" /> of items from the Windows SharePoint Services Web folder to display as directory entries on the Windows SharePoint Services page.</returns>
	/// <param name="spList">
	///   <see cref="T:Microsoft.SharePoint.SPList" />
	/// </param>
	/// <param name="spFolder">
	///   <see cref="T:Microsoft.SharePoint.SPFolder" /> to query for the list items.</param>
	public static SPListItemCollection GetPageItems(SPList spList, SPFolder spFolder)
	{
		if (spList == null)
		{
			return null;
		}
		SPQuery sPQuery = new SPQuery();
		sPQuery.Folder = spFolder;
		sPQuery.IncludeMandatoryColumns = true;
		sPQuery.Query = "<Where><Eq><FieldRef Name=\"File_x0020_Type\"/><Value Type=\"Text\">aspx</Value></Eq></Where><OrderBy><FieldRef Name=\"Order\" /></OrderBy>";
		sPQuery.ViewFields = "<FieldRef Name=\"Description\"></FieldRef><FieldRef Name=\"BaseName\"></FieldRef><FieldRef Name=\"FSObjType\"></FieldRef><FieldRef Name=\"FileLeafRef\"></FieldRef><FieldRef Name=\"FileDirRef\"></FieldRef><FieldRef Name=\"File_x0020_Type\"></FieldRef><FieldRef Name=\"Last_x0020_Modified\" TextOnly=\"TRUE\"/>";
		return spList.GetItems(sPQuery);
	}

	/// <summary>Gets all pages that represent a subset of the meeting workspace pages for a site.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.SPListItemCollection" /> class that represents all items from the <see cref="T:Microsoft.SharePoint.SPList" /> class that fit the query criteria.</returns>
	/// <param name="spList">
	///   <see cref="T:Microsoft.SharePoint.SPList" /> that represents all the meeting workspace pages for a site.</param>
	/// <param name="spFolder">
	///   <see cref="T:Microsoft.SharePoint.SPFolder" /> that is the root folder of the <see cref="T:Microsoft.SharePoint.SPList" />.</param>
	/// <param name="strRoot">The server-relative URL for the Web site, concatenated to the name of the root folder of the <see cref="T:Microsoft.SharePoint.SPList" /> object.</param>
	/// <param name="strSubFolder">The name of the folder that is associated with the meeting instance.</param>
	public static SPListItemCollection GetAllPages(SPList spList, SPFolder spFolder, string strRoot, string strSubFolder)
	{
		if (spList == null)
		{
			return null;
		}
		SPQuery sPQuery = new SPQuery();
		sPQuery.Folder = spFolder;
		sPQuery.IncludeMandatoryColumns = true;
		sPQuery.Query = "<Where><And><Eq><FieldRef Name=\"File_x0020_Type\"/><Value Type=\"Text\">aspx</Value></Eq><Or><Eq><FieldRef Name=\"FileDirRef\"/><Value Type=\"Text\">" + strRoot + "</Value></Eq><Eq><FieldRef Name=\"FileDirRef\"/><Value Type=\"Text\">" + strSubFolder + "</Value></Eq></Or></And></Where><OrderBy><FieldRef Name=\"FileDirRef\" /><FieldRef Name=\"Order\" /></OrderBy>";
		sPQuery.ViewAttributes = "Scope=\"Recursive\"";
		sPQuery.MeetingInstanceId = -2;
		sPQuery.ViewFields = "<FieldRef Name=\"Description\"></FieldRef><FieldRef Name=\"BaseName\"></FieldRef><FieldRef Name=\"FSObjType\"></FieldRef><FieldRef Name=\"FileLeafRef\"></FieldRef><FieldRef Name=\"FileDirRef\"></FieldRef><FieldRef Name=\"File_x0020_Type\"></FieldRef><FieldRef Name=\"Last_x0020_Modified\" TextOnly=\"TRUE\"/>";
		return spList.GetItems(sPQuery);
	}

	/// <summary>Specifies whether a Web site contains recurring meetings or more than one meeting.</summary>
	/// <returns>A Boolean value that specifies whether there exists at least one meeting or meeting occurrence that is associated with the specified Web site.</returns>
	/// <param name="spWeb">Web that may already contain meetings, whether or not the meetings have multiple occurrences.</param>
	public static bool IsRecurringOrMultipleMWS(SPWeb spWeb)
	{
		if (spWeb == null)
		{
			return false;
		}
		if (spWeb.MeetingCount != -1)
		{
			return spWeb.MeetingCount > 1;
		}
		return true;
	}

	/// <summary>Gets the literal value that is associated with the state of the tool pane.</summary>
	/// <returns>The literal value that is associated with the enumeration of the custom tool pane.</returns>
	/// <param name="state">
	///   <see cref="T:Microsoft.SharePoint.Meetings.MtgToolPaneState" /> object that represents an intended state for the tool pane.</param>
	public static string GetMtgShowToolPaneEvent(MtgToolPaneState state)
	{
		return "javascript:MtgTlPart_ShowToolPane('" + state.ToString("D") + "');";
	}

	/// <summary>Gets the enumeration which represents a tool pane on a page.</summary>
	/// <returns>An integer value that represents a tool pane.</returns>
	/// <param name="page">
	///   <see cref="T:System.Web.HttpContext" /> object that encapsulates all HTTP-specific information about a <see cref="T:System.Web.UI.Page" /> object that is associated with an HTTP request.</param>
	/// <param name="defaultState">An integer representation of a form name, a <see cref="T:Microsoft.SharePoint.Meetings.MtgToolPaneState" />, or a query string that is associated with page access by this client.</param>
	public static MtgToolPaneState GetToolPaneState(Page page, MtgToolPaneState defaultState)
	{
		MtgToolPaneState result = defaultState;
		if (page == null || page.Request == null)
		{
			return result;
		}
		if (SPRequestParameterUtility.GetValue<string>(page.Request, "MtgTlPart_State", SPRequestParameterSource.Form) != null)
		{
			result = (MtgToolPaneState)SPRequestParameterUtility.GetValue<int?>(page.Request, "MtgTlPart_State", SPRequestParameterSource.Form).Value;
		}
		else if (!page.IsPostBack && SPRequestParameterUtility.IsNotNull(page.Request))
		{
			int? value = SPRequestParameterUtility.GetValue<int?>(page.Request, "ToolPaneState");
			if (value.HasValue)
			{
				result = (MtgToolPaneState)value.Value;
			}
		}
		return result;
	}

	/// <summary>Creates a query that is used in rendering tool parts on a Windows SharePoint Services page.</summary>
	/// <returns>The query that will display a new tool part or Windows SharePoint Services page.</returns>
	/// <param name="page">
	///   <see cref="T:System.Web.UI.Page" /> object that contains the <see cref="T:Microsoft.SharePoint.WebPartPages.SPWebPartManager" /> object on which to base the query.</param>
	public static string GetOpenToolPaneQuery(Page page)
	{
		string text = "";
		if (page != null && WebPartManager.GetCurrentWebPartManager(page) is SPWebPartManager { toolPane: not null } sPWebPartManager)
		{
			if (sPWebPartManager.DisplayMode == SPWebPartManager.ExtensibleViewDisplayMode)
			{
				text = text + "?DisplayMode=" + SPWebPartManager.ExtensibleViewDisplayMode.Name;
				text = text + "&ToolPaneState=" + (int)GetToolPaneState(page, MtgToolPaneState.MtgReorderPage);
				text += "&WPID=MtgTlPart_NavBar";
			}
			else if (sPWebPartManager.DisplayMode != WebPartManager.EditDisplayMode)
			{
				text = text + "?DisplayMode=" + sPWebPartManager.DisplayMode.Name;
			}
		}
		return text;
	}

	/// <summary>Specifies whether Web Parts can be customized by a user.</summary>
	/// <returns>A Boolean value that specifies whether the user can customize the parts on a Web Page.</returns>
	/// <param name="context">An <see cref="T:System.Web.HttpContext" /> object that encapsulates all HTTP-specific information about an HTTP request.</param>
	public static bool ShowCustomizeLink(HttpContext context)
	{
		bool result = false;
		if (context == null)
		{
			return false;
		}
		if (context.Request == null)
		{
			return false;
		}
		SPWeb contextWeb = SPControl.GetContextWeb(context);
		if (contextWeb != null && contextWeb.WebPartManager != null)
		{
			result = contextWeb.DoesUserHavePermissions(SPBasePermissions.ViewListItems | SPBasePermissions.AddListItems | SPBasePermissions.EditListItems | SPBasePermissions.DeleteListItems | SPBasePermissions.ManageLists) && contextWeb.WebPartManager.CanCustomizePages && (Utility.BrowserIsIE55OrAbove(context.Request.Browser) || Utility.BrowserIsFF20OrAbove(context.Request.Browser));
		}
		return result;
	}

	/// <summary>Gets the name of the specified <see cref="T:Microsoft.SharePoint.SPListItem" />.</summary>
	/// <returns>The name of the file represented by the <see cref="T:Microsoft.SharePoint.SPListItem" />.</returns>
	/// <param name="item">
	///   <see cref="T:Microsoft.SharePoint.SPListItem" /> whose name should be returned to the calling module.</param>
	public static string GetLeafName(SPListItem item)
	{
		return item?.GetValue("BaseName")?.ToString();
	}

	/// <summary>Gets the <see cref="P:Microsoft.SharePoint.SPWeb.ServerRelativeUrl" /> property of the Web site.</summary>
	/// <returns>The <see cref="P:Microsoft.SharePoint.SPWeb.ServerRelativeUrl" /> of the Web site.</returns>
	/// <param name="spWeb">
	///   <see cref="T:Microsoft.SharePoint.SPWeb" /> site.</param>
	public static string GetServerRelativeUrl(SPWeb spWeb)
	{
		if (spWeb == null)
		{
			return null;
		}
		if (spWeb.ServerRelativeUrl == "/")
		{
			return spWeb.ServerRelativeUrl;
		}
		return spWeb.ServerRelativeUrl + "/";
	}

	/// <summary>Specifies whether the page currently used by the client Web request is named default.aspx.</summary>
	/// <returns>A Boolean value specifying whether the page currently used for this Web request by the client is named default.aspx.</returns>
	/// <param name="spWeb">Represents a Windows SharePoint Services Web site.</param>
	/// <param name="request">An <see cref="T:System.Web.HttpRequest" /> object that contains the page sent by a client during a Web request.</param>
	public static bool IsDefaultHomepage(SPWeb spWeb, HttpRequest request)
	{
		if (spWeb == null)
		{
			return false;
		}
		string webRelativeUrlFromUrl = spWeb.GetWebRelativeUrlFromUrl(SPGlobal.GetVTIRequestUrl(request, spWeb.Request).ToString(), includeQueryString: false, canonicalizeUrl: false);
		return SPUtility.StsCompareStrings(webRelativeUrlFromUrl, "default.aspx");
	}

	internal static bool IsListTemplateShownForInsert(SPListTemplateType templateType)
	{
		switch (templateType)
		{
		case SPListTemplateType.DocumentLibrary:
		case SPListTemplateType.Links:
		case SPListTemplateType.DiscussionBoard:
		case SPListTemplateType.PictureLibrary:
		case SPListTemplateType.TasksWithTimelineAndHierarchy:
		case SPListTemplateType.Agenda:
		case SPListTemplateType.MeetingUser:
		case SPListTemplateType.Decision:
		case SPListTemplateType.MeetingObjective:
		case SPListTemplateType.TextBox:
		case SPListTemplateType.ThingsToBring:
			return true;
		default:
			return false;
		}
	}

	internal static string GetNewListForTemplateAndPreferredName(SPWeb web, bool templateIsUnique, SPListTemplateType templateType, string preferredTitle)
	{
		string text;
		if (templateIsUnique)
		{
			text = preferredTitle;
		}
		else
		{
			Dictionary<string, string> dictionary = new Dictionary<string, string>();
			string text2 = preferredTitle.ToLower(web.Locale);
			foreach (SPList list in web.Lists)
			{
				string text3 = list.Title.ToLower(web.Locale);
				if (text3.StartsWith(text2, ignoreCase: false, web.Locale))
				{
					dictionary.Add(text3, null);
				}
			}
			if (!dictionary.ContainsKey(text2))
			{
				text = preferredTitle;
			}
			else
			{
				text = null;
				for (int i = 1; i <= dictionary.Count; i++)
				{
					string key = text2 + i.ToString(CultureInfo.InvariantCulture);
					if (!dictionary.ContainsKey(key))
					{
						text = preferredTitle + i.ToString(CultureInfo.InvariantCulture);
						break;
					}
				}
				if (text == null)
				{
					text = preferredTitle + (dictionary.Count + 1).ToString(CultureInfo.InvariantCulture);
				}
			}
			web.Lists.Add(text, null, templateType);
		}
		return text;
	}
}
