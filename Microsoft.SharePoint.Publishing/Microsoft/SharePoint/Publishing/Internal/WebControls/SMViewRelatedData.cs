using System;
using System.Collections;
using System.Collections.Specialized;
using System.Data;
using System.Data.Common;
using System.IO;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

internal class SMViewRelatedData : DataAdapter
{
	private const string DefaultPage = "default.aspx";

	private const string UnAuthorizedLink = "Access Denied";

	private SPListItem currentItem;

	private SPFile currentFile;

	private SPWeb cultureWeb;

	private PublishingWeb currentArea;

	private SMDataSource smdatasrc;

	private string siteMgmtContext;

	private bool userootculture;

	internal bool UseRootWebCulture
	{
		get
		{
			return userootculture;
		}
		set
		{
			userootculture = value;
		}
	}

	public SMViewRelatedData(SMDataSource siteManagerDataSource)
	{
		smdatasrc = siteManagerDataSource;
		UseRootWebCulture = true;
	}

	public override int Fill(DataSet dataSet)
	{
		int num = 0;
		if (dataSet == null || (siteMgmtContext = smdatasrc.SiteMgmtContext) == null)
		{
			return num;
		}
		ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(siteMgmtContext);
		if (objectSerializer.Web == null)
		{
			ULS.SendTraceTag(828995952u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMViewRelated Fill - Unexpected Null Parent Web Object");
			return num;
		}
		switch (objectSerializer.Type)
		{
		case "SPWeb":
		{
			SPFile sPFile2 = null;
			if ((sPFile2 = CommonUtilities.TryGetFileFromUrl(objectSerializer.Web.RootFolder.WelcomePage, objectSerializer.Web)) != null)
			{
				currentItem = sPFile2.Item;
				currentFile = sPFile2;
			}
			break;
		}
		case "Area":
		{
			SPFile sPFile = null;
			currentArea = objectSerializer.Area;
			if ((sPFile = CommonUtilities.TryGetFileFromUrl(currentArea.DefaultPageUrl, currentArea.Web)) != null)
			{
				currentItem = sPFile.Item;
				currentFile = sPFile;
			}
			break;
		}
		case "SPListItem":
			currentItem = objectSerializer.ListItem;
			currentFile = currentItem.File;
			break;
		case "SPFile":
			try
			{
				currentItem = objectSerializer.File.Item;
				currentFile = objectSerializer.File;
			}
			catch (SPException ex)
			{
				currentItem = null;
				currentFile = objectSerializer.File;
				ULS.SendTraceTag(913275188u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMViewRelated Fill - currentItem is null because we have a file belonging to a Web.\n" + ex.Message);
			}
			catch (ArgumentException)
			{
				currentItem = null;
				currentFile = null;
			}
			break;
		}
		if (currentArea == null && currentItem == null && currentFile == null)
		{
			return num;
		}
		if (UseRootWebCulture)
		{
			cultureWeb = SPControl.GetContextWeb(HttpContext.Current);
		}
		else if (currentArea != null)
		{
			cultureWeb = currentArea.Web;
		}
		else if (currentItem != null)
		{
			cultureWeb = currentItem.ParentList.ParentWeb;
		}
		else
		{
			cultureWeb = currentFile.ParentFolder.ParentWeb;
		}
		DataTable dataTable = null;
		dataTable = CreateTable(dataSet);
		return checked(num + LoadRelatedItems(dataTable));
	}

	private DataTable CreateTable(DataSet dataSet)
	{
		DataTable dataTable = dataSet.Tables[smdatasrc.SiteMgmtContext];
		if (dataTable != null)
		{
			return dataTable;
		}
		if (smdatasrc.ColumnDefinitions == null)
		{
			ULS.SendTraceTag(947155769u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMViewRelatedData.CreateTable: Datasource Columndefinitions were null for context {0}", smdatasrc.SiteMgmtContext);
			throw new InvalidDataException(Resources.GetFormattedString("SmtnullDataError", "SMViewRelatedData.CreateTable", smdatasrc.SiteMgmtContext));
		}
		dataTable = new DataTable(smdatasrc.SiteMgmtContext);
		dataTable.Locale = cultureWeb.Locale;
		foreach (string columnName in smdatasrc.ColumnDefinitions.ColumnNames)
		{
			string internalName = smdatasrc.ColumnDefinitions.GetInternalName(columnName);
			SPFieldType columnType = smdatasrc.ColumnDefinitions.GetColumnType(columnName);
			Type dataType = SMDataSource.MapSPFieldTypeToSystemType(columnType);
			if (internalName.Equals("LastModified"))
			{
				dataType = Type.GetType("System.String");
			}
			DataColumn column = new DataColumn(internalName, dataType);
			dataTable.Columns.Add(column);
		}
		dataSet.Tables.Add(dataTable);
		return dataTable;
	}

	private int LoadRelatedItems(DataTable table)
	{
		int num = 0;
		CommonUtilities.ConfirmNotNull(table, "SMViewRelated Load Related Items- Unexpected Empty table");
		checked
		{
			num += LoadForwardLinks(table);
			num += LoadBackLinks(table);
			num += LoadPageVariations(table);
			return num + LoadAreaVariations(table);
		}
	}

	private int LoadForwardLinks(DataTable table)
	{
		int num = 0;
		if (currentFile == null)
		{
			return num;
		}
		SPFile sPFile = currentFile;
		CommonUtilities.ConfirmNotNull(table, "SMViewRelated Load Related Items- Unexpected Empty table");
		Hashtable hashtable = new Hashtable();
		ObjectSerializer objectSerializer = null;
		DataRow dataRow = null;
		string text = null;
		foreach (SPLink forwardLink in sPFile.ForwardLinks)
		{
			if (string.IsNullOrEmpty(forwardLink.Url))
			{
				ULS.SendTraceTag(879846709u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMViewRelated Load Forward Links - unexpected Null Forward Link");
				continue;
			}
			text = (string.IsNullOrEmpty(forwardLink.ServerRelativeUrl) ? forwardLink.Url : forwardLink.ServerRelativeUrl);
			if (text.IndexOf("~TemplatePageUrl", StringComparison.Ordinal) != -1)
			{
				ULS.SendTraceTag(959590512u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMViewRelatedData::LoadForwardLinks: TemplateUrlToken was found and ignored");
			}
			else if (text.IndexOf("/~masterurl", StringComparison.Ordinal) != -1)
			{
				ULS.SendTraceTag(959590513u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMViewRelatedData::LoadForwardLinks: master url token found and ignored");
			}
			else
			{
				if (hashtable.ContainsKey(text))
				{
					continue;
				}
				hashtable.Add(text, "true");
				objectSerializer = null;
				string relatedObject = GetRelatedObject(forwardLink, out objectSerializer);
				if (relatedObject.Equals("Access Denied", StringComparison.Ordinal))
				{
					ULS.SendTraceTag(959590514u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMViewRelated Load Forward Links - User has no Access to {0}", text);
					continue;
				}
				if (relatedObject == "SmtObjectTypeUnknown")
				{
					objectSerializer = null;
				}
				if (relatedObject == "SPListItem" && objectSerializer.ListItem.ParentList.Hidden && objectSerializer.ListItem.ParentList.BaseTemplate != SPListTemplateType.MasterPageCatalog)
				{
					continue;
				}
				dataRow = table.NewRow();
				string category = (forwardLink.IsBroken ? Resources.GetString("RelatedBrokenLink") : Resources.GetString("RelatedForwardLink"));
				if (FillTableRowCommonData(dataRow, objectSerializer, relatedObject, forwardLink.Url, category))
				{
					if (forwardLink.IsBroken && table.Columns.Contains("TypeImage"))
					{
						dataRow["TypeImage"] = "__SMTBROKEN";
					}
					table.Rows.Add(dataRow);
					num = checked(num + 1);
				}
			}
		}
		return num;
	}

	private int LoadBackLinks(DataTable table)
	{
		int num = 0;
		if (currentFile == null)
		{
			return num;
		}
		SPFile sPFile = currentFile;
		CommonUtilities.ConfirmNotNull(table, "SMViewRelated Load Related Items- Unexpected Empty table");
		CommonUtilities.ConfirmNotNull(currentFile, "SMViewRelated Load Related Items- Expecting Pivot Item");
		Hashtable hashtable = new Hashtable();
		ObjectSerializer objectSerializer = null;
		DataRow dataRow = null;
		string text = null;
		foreach (SPLink backwardLink in sPFile.BackwardLinks)
		{
			if (string.IsNullOrEmpty(backwardLink.Url))
			{
				ULS.SendTraceTag(879846710u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMViewRelated Load Back Links - unexpected Null Back Link");
				continue;
			}
			text = (string.IsNullOrEmpty(backwardLink.ServerRelativeUrl) ? backwardLink.Url : backwardLink.ServerRelativeUrl);
			if (hashtable.ContainsKey(text))
			{
				continue;
			}
			hashtable.Add(text, "true");
			objectSerializer = null;
			string relatedObject = GetRelatedObject(backwardLink, out objectSerializer);
			if (relatedObject.Equals("Access Denied", StringComparison.Ordinal))
			{
				ULS.SendTraceTag(959590515u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMViewRelated Load Back Links - User has no Access to {0}", backwardLink.Url);
				continue;
			}
			if (objectSerializer == null)
			{
				ULS.SendTraceTag(947155809u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMViewRelated Load Back Links - unexpected Null Back Link Object {0}", backwardLink.Url);
			}
			else
			{
				if (!objectSerializer.DoesObjectExist)
				{
					ULS.SendTraceTag(947155810u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMViewRelated Load Back Links - Back link object does not exist", backwardLink.Url);
					continue;
				}
				if ((relatedObject != "SPFile" && relatedObject != "SPListItem") || (relatedObject == "SPListItem" && objectSerializer.ListItem.ParentList.Hidden && objectSerializer.ListItem.ParentList.BaseTemplate != SPListTemplateType.MasterPageCatalog))
				{
					continue;
				}
			}
			dataRow = table.NewRow();
			if (FillTableRowCommonData(dataRow, objectSerializer, relatedObject, backwardLink.Url, Resources.GetString("RelatedBackLink")))
			{
				table.Rows.Add(dataRow);
				num = checked(num + 1);
			}
		}
		return num;
	}

	private int LoadPageVariations(DataTable table)
	{
		int num = 0;
		if (currentItem == null)
		{
			return num;
		}
		PublishingPage publishingPage = null;
		CommonUtilities.ConfirmNotNull(table, "SMViewRelated Load Related Items- Unexpected Empty table");
		try
		{
			publishingPage = PublishingPage.GetPublishingPage(currentItem);
		}
		catch (ArgumentException)
		{
			return num;
		}
		try
		{
			if (publishingPage != null)
			{
				StringEnumerator enumerator = publishingPage.VariationPageUrls.GetEnumerator();
				try
				{
					while (enumerator.MoveNext())
					{
						string current = enumerator.Current;
						ObjectSerializer objectSerializer = null;
						SPWeb webToClose = null;
						PublishingPage publishingPage2 = PublishingPage.GetPublishingPage(current, publishingPage.ListItem.Web.Site, out webToClose);
						if (publishingPage2 == null)
						{
							continue;
						}
						if (!publishingPage2.ListItem.DoesUserHavePermissions(SPBasePermissions.ViewListItems))
						{
							ULS.SendTraceTag(959590516u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMViewRelated Load Page Variations - User has no Access to {0}", current);
							continue;
						}
						objectSerializer = ObjectSerializer.GetObjectSerializer(publishingPage2.ListItem);
						DataRow dataRow = table.NewRow();
						string formattedString = Resources.GetFormattedString("Variation", (publishingPage2.PublishingWeb.Label != null) ? publishingPage2.PublishingWeb.Label.Title : string.Empty);
						if (FillTableRowCommonData(dataRow, objectSerializer, objectSerializer.Type, current, formattedString))
						{
							if (table.Columns.Contains("TypeImage"))
							{
								dataRow["TypeImage"] = "__SMTVARIANTPAGE";
							}
							table.Rows.Add(dataRow);
							num = checked(num + 1);
						}
						webToClose.Close();
					}
				}
				finally
				{
					if (enumerator is IDisposable disposable)
					{
						disposable.Dispose();
					}
				}
			}
		}
		catch (SPException ex2)
		{
			ULS.SendTraceTag(929459826u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMViewRelated.LoadPageVariations - encountered: " + ex2.Message);
		}
		return num;
	}

	private int LoadAreaVariations(DataTable table)
	{
		int num = 0;
		CommonUtilities.ConfirmNotNull(table, "SMViewRelated Load Related Items- Unexpected Empty table");
		if (currentArea == null)
		{
			return num;
		}
		try
		{
			StringEnumerator enumerator = currentArea.VariationPublishingWebUrls.GetEnumerator();
			try
			{
				while (enumerator.MoveNext())
				{
					string current = enumerator.Current;
					ObjectSerializer objectSerializer = null;
					PublishingWeb publishingWeb = null;
					try
					{
						Uri url = new Uri(current);
						publishingWeb = PublishingWeb.GetPublishingWeb(url, currentArea.Web.Site);
						if (!publishingWeb.Web.DoesUserHavePermissions(SPBasePermissions.BrowseDirectories))
						{
							ULS.SendTraceTag(959590517u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMViewRelated Load Area Variations - User has no Access to {0}", current);
							continue;
						}
						objectSerializer = ObjectSerializer.GetObjectSerializer(publishingWeb);
						DataRow dataRow = table.NewRow();
						string formattedString = Resources.GetFormattedString("Variation", (publishingWeb.Label != null) ? publishingWeb.Label.Title : string.Empty);
						if (FillTableRowCommonData(dataRow, objectSerializer, "Area", current, formattedString))
						{
							if (table.Columns.Contains("TypeImage"))
							{
								dataRow["TypeImage"] = "__SMTVARIANTSITE";
							}
							table.Rows.Add(dataRow);
							num = checked(num + 1);
						}
					}
					catch (ArgumentException)
					{
					}
					finally
					{
						publishingWeb?.Close();
					}
				}
			}
			finally
			{
				if (enumerator is IDisposable disposable)
				{
					disposable.Dispose();
				}
			}
		}
		catch (SPException ex2)
		{
			ULS.SendTraceTag(913799029u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMViewRelated.LoadAreaVariations - encountered: " + ex2.Message);
		}
		return num;
	}

	private static string GetRelatedObject(SPLink relatedLink, out ObjectSerializer relatedObject)
	{
		SPSite sPSite = null;
		SPSite sPSite2 = SPContext.GetContext(HttpContext.Current).Site;
		relatedObject = null;
		SPWeb sPWeb = null;
		if (relatedLink == null)
		{
			return "SmtObjectTypeUnknown";
		}
		string url = relatedLink.Url;
		if (string.IsNullOrEmpty(url))
		{
			return "SmtObjectTypeUnknown";
		}
		try
		{
			sPSite = new SPSite(url);
			if (sPSite != null && !SPSite.Exists(new Uri(sPSite.Url)))
			{
				return "SmtExternalObject";
			}
			if (string.Compare(sPSite.ServerRelativeUrl, sPSite2.ServerRelativeUrl, StringComparison.OrdinalIgnoreCase) != 0)
			{
				return "SmtExternalObject";
			}
			sPWeb = sPSite.OpenWeb();
			if (sPWeb == null)
			{
				ULS.SendTraceTag(913275189u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMViewRelated Load Related Items- Unable to find parent web of related link");
				return "SmtObjectTypeUnknown";
			}
			if (string.Compare(relatedLink.ServerRelativeUrl, sPWeb.ServerRelativeUrl, StringComparison.OrdinalIgnoreCase) == 0)
			{
				if (sPWeb.DoesUserHavePermissions(SPBasePermissions.BrowseDirectories))
				{
					relatedObject = ObjectSerializer.GetObjectSerializer(sPWeb);
					return "SPWeb";
				}
				ULS.SendTraceTag(959590518u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMViewRelated GetRelatedObject - User has no Access to {0}", url);
				return "Access Denied";
			}
			bool catchAccessDeniedException = sPSite.CatchAccessDeniedException;
			sPSite.CatchAccessDeniedException = false;
			try
			{
				relatedObject = CommonUtilities.GetObjectSerializerFromUrlSwallowExceptions(url, sPWeb);
			}
			catch (UnauthorizedAccessException)
			{
				return "Access Denied";
			}
			finally
			{
				sPSite.CatchAccessDeniedException = catchAccessDeniedException;
			}
			if (relatedObject != null)
			{
				return relatedObject.Type;
			}
			return "SmtObjectTypeUnknown";
		}
		catch (FileNotFoundException)
		{
			return "SmtExternalObject";
		}
		catch (ArgumentException)
		{
			return "SmtObjectTypeUnknown";
		}
		catch (UriFormatException)
		{
			return "SmtObjectTypeUnknown";
		}
		catch (UnauthorizedAccessException)
		{
			return "Access Denied";
		}
		finally
		{
			sPWeb?.Close();
			sPSite?.Close();
		}
	}

	private bool FillTableRowCommonData(DataRow row, ObjectSerializer relatedObject, string typeofRelation, string linkUrl, string category)
	{
		CommonUtilities.ConfirmNotNull(row, "row");
		CommonUtilities.ConfirmNotNullOrEmpty(linkUrl, "linkUrl");
		CommonUtilities.ConfirmNotNullOrEmpty(category, "category");
		DateTime dateTime = DateTime.MinValue;
		string value = linkUrl;
		string value2 = string.Empty;
		string value3 = string.Empty;
		if (relatedObject != null)
		{
			value = relatedObject.Title;
			dateTime = relatedObject.TimeLastModified;
			if (!string.IsNullOrEmpty(relatedObject.Parent))
			{
				ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(relatedObject.Parent);
				value2 = objectSerializer.Id;
				value3 = ((!(objectSerializer.Type == "Area")) ? (objectSerializer.Web.Title + " > " + objectSerializer.Title) : objectSerializer.Title);
			}
		}
		string value4 = SPUtility.FormatDate(cultureWeb, dateTime, SPDateFormat.DateTime);
		foreach (string columnName in smdatasrc.ColumnDefinitions.ColumnNames)
		{
			string internalName = smdatasrc.ColumnDefinitions.GetInternalName(columnName);
			if (internalName.Equals("EncodedID"))
			{
				if (relatedObject != null)
				{
					row[internalName] = relatedObject.Id;
				}
				else
				{
					row[internalName] = linkUrl;
				}
			}
			else if (internalName.Equals("TypeImage"))
			{
				if (relatedObject != null)
				{
					row[internalName] = relatedObject.Id;
				}
				else if (typeofRelation == "SmtExternalObject")
				{
					row[internalName] = "External:" + linkUrl;
				}
				else
				{
					row[internalName] = string.Empty;
				}
			}
			else if (internalName.Equals("TypeId"))
			{
				row[internalName] = typeofRelation;
			}
			else if (internalName.Equals("Target"))
			{
				if (!string.IsNullOrEmpty(value3))
				{
					row[internalName] = value3;
				}
			}
			else if (internalName.Equals("ParentID"))
			{
				if (!string.IsNullOrEmpty(value2))
				{
					row[internalName] = value2;
				}
			}
			else if (internalName.Equals("Title"))
			{
				row[internalName] = value;
			}
			else if (internalName.Equals("LastModified"))
			{
				if (dateTime == DateTime.MinValue)
				{
					row[internalName] = DBNull.Value;
				}
				else
				{
					row[internalName] = value4;
				}
			}
			else if (internalName.Equals("Category"))
			{
				row[internalName] = category;
			}
			else if (internalName.Equals("CreatedBy") && relatedObject != null)
			{
				row[internalName] = relatedObject.CreatedBy;
			}
		}
		return true;
	}
}
