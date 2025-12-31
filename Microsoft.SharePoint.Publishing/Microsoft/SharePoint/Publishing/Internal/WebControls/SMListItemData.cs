using System;
using System.Data;
using System.Data.Common;
using System.Globalization;
using System.IO;
using System.Text;
using System.Web;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

internal class SMListItemData : DataAdapter
{
	private const string BaseViewFields = "<FieldRef Name=\"ID\"/><FieldRef Name=\"PermMask\"/><FieldRef Name=\"Title\"/><FieldRef Name=\"FileLeafRef\"/><FieldRef Name=\"FSObjType\"/><FieldRef Name=\"Created_x0020_Date\"/><FieldRef Name=\"FileRef\"/><FieldRef Name=\"File_x0020_Type\"/><FieldRef Name=\"ContentTypeId\"/>";

	private SPWeb parentWeb;

	private SPWeb cultureWeb;

	private SMDataSource siteMgmtDataSource;

	private ObjectSerializer smtobject;

	private bool userootweb;

	private bool UseRootWebCulture
	{
		get
		{
			return userootweb;
		}
		set
		{
			userootweb = value;
		}
	}

	private SMListItemData()
	{
		UseRootWebCulture = false;
	}

	public SMListItemData(SMDataSource siteManagerDataSource)
	{
		siteMgmtDataSource = siteManagerDataSource;
		smtobject = ObjectSerializer.GetObjectSerializer(siteManagerDataSource.SiteMgmtContext);
		UseRootWebCulture = true;
	}

	public override int Fill(DataSet dataSet)
	{
		int result = 0;
		if (dataSet == null)
		{
			return result;
		}
		parentWeb = smtobject.Web;
		cultureWeb = null;
		if (UseRootWebCulture)
		{
			cultureWeb = SPControl.GetContextWeb(HttpContext.Current);
		}
		if (dataSet.Tables[siteMgmtDataSource.SiteMgmtContext] == null)
		{
			DataTable table = CreateTable(dataSet);
			result = LoadChildItems(table);
		}
		return result;
	}

	protected override void OnFillError(FillErrorEventArgs value)
	{
		base.OnFillError(value);
	}

	private DataTable CreateTable(DataSet dataSet)
	{
		DataTable dataTable = dataSet.Tables[siteMgmtDataSource.SiteMgmtContext];
		if (dataTable != null)
		{
			return dataTable;
		}
		if (siteMgmtDataSource.ColumnDefinitions == null)
		{
			ULS.SendTraceTag(947155768u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMListItemData.CreateTable: Datasource Columndefinitions were null for context {0}", siteMgmtDataSource.SiteMgmtContext);
			throw new InvalidDataException(Resources.GetFormattedString("SmtnullDataError", "SMListItemData.CreateTable", siteMgmtDataSource.SiteMgmtContext));
		}
		dataTable = new DataTable(siteMgmtDataSource.SiteMgmtContext);
		dataTable.Locale = cultureWeb.Locale;
		foreach (string columnName in siteMgmtDataSource.ColumnDefinitions.ColumnNames)
		{
			string internalName = siteMgmtDataSource.ColumnDefinitions.GetInternalName(columnName);
			SPFieldType columnType = siteMgmtDataSource.ColumnDefinitions.GetColumnType(columnName);
			Type type = SMDataSource.MapSPFieldTypeToSystemType(columnType);
			type = Type.GetType("System.String");
			DataColumn column = new DataColumn(internalName, type);
			dataTable.Columns.Add(column);
		}
		dataSet.Tables.Add(dataTable);
		return dataTable;
	}

	private int LoadChildItems(DataTable table)
	{
		int result = 0;
		if (parentWeb == null)
		{
			return result;
		}
		string text = smtobject.Type;
		if (text.Equals("SPListItem"))
		{
			text = "SPList";
		}
		SPFolder sPFolder = null;
		SPList list = smtobject.List;
		if (text.Equals("SPFolder"))
		{
			sPFolder = smtobject.Folder;
		}
		checked
		{
			uint num = (uint)siteMgmtDataSource.PageSize;
			if (sPFolder != null)
			{
				siteMgmtDataSource.TotalRowCount = sPFolder.ItemCount;
			}
			else
			{
				siteMgmtDataSource.TotalRowCount = list.ItemCount;
			}
			SPQuery sPQuery = new SPQuery();
			if (sPFolder != null)
			{
				sPQuery.Folder = sPFolder;
			}
			sPQuery.DatesInUtc = true;
			if (!string.IsNullOrEmpty(siteMgmtDataSource.SortExpression))
			{
				sPQuery.Query = adjustSortExpression(siteMgmtDataSource.SortExpression);
				sPQuery.RecurrenceOrderBy = true;
			}
			else if (list.IsThrottled)
			{
				sPQuery.Query = ContentIterator.ItemEnumerationOrderByID;
			}
			if (!string.IsNullOrEmpty(siteMgmtDataSource.FilterExpression))
			{
				sPQuery.Query += siteMgmtDataSource.FilterExpression;
			}
			sPQuery.RowLimit = num;
			StringBuilder stringBuilder = new StringBuilder("<FieldRef Name=\"ID\"/><FieldRef Name=\"PermMask\"/><FieldRef Name=\"Title\"/><FieldRef Name=\"FileLeafRef\"/><FieldRef Name=\"FSObjType\"/><FieldRef Name=\"Created_x0020_Date\"/><FieldRef Name=\"FileRef\"/><FieldRef Name=\"File_x0020_Type\"/><FieldRef Name=\"ContentTypeId\"/>", 1024);
			string empty = string.Empty;
			foreach (string columnName in siteMgmtDataSource.ColumnDefinitions.ColumnNames)
			{
				if (columnName != "EncodedID")
				{
					empty = siteMgmtDataSource.ColumnDefinitions.GetInternalName(columnName);
					stringBuilder.Append(SiteManagerUtils.GetFieldRefXml(empty));
				}
			}
			if (list.Fields.Contains(FieldId.VariationGroupId))
			{
				stringBuilder.Append(SiteManagerUtils.GetFieldRefXml("PublishingVariationGroupID"));
			}
			sPQuery.ViewFields = stringBuilder.ToString();
			SPListItemCollectionPosition sPListItemCollectionPosition = null;
			int pageIndex = siteMgmtDataSource.PageIndex;
			try
			{
				if (pageIndex > 0)
				{
					sPListItemCollectionPosition = (sPQuery.ListItemCollectionPosition = new SPListItemCollectionPosition((string)siteMgmtDataSource.PagingInfoArray[pageIndex - 1]));
				}
			}
			catch (ArgumentOutOfRangeException ex)
			{
				ULS.SendTraceTag(930036022u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMListItemData.LoadChildItems: Encountered unknown page with index:{0}\n{1}", Convert.ToString(pageIndex, CultureInfo.InvariantCulture), ex.Message);
				sPListItemCollectionPosition = (sPQuery.ListItemCollectionPosition = FindPage(list, sPQuery, pageIndex));
			}
			string text2 = Convert.ToString(num, CultureInfo.InvariantCulture);
			string text3 = ((sPListItemCollectionPosition == null) ? string.Empty : sPListItemCollectionPosition.PagingInfo);
			object[] data = new object[4] { text2, siteMgmtDataSource.FilterExpression, siteMgmtDataSource.SortExpression, text3 };
			ULS.SendTraceTag(876114552u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "SMListItemData.LoadChildItems: querying with page size='{0}'\nfilter='{1}'\n sort='{2}'\nPage position='{3}'", data);
			SPDocumentLibrary sPDocumentLibrary = list as SPDocumentLibrary;
			bool flag = false;
			if (sPDocumentLibrary != null && sPDocumentLibrary.ThumbnailsEnabled)
			{
				flag = true;
			}
			int num2 = 0;
			SPListItemCollection sPListItemCollection = null;
			try
			{
				sPListItemCollection = list.GetItems(sPQuery);
				num2 = sPListItemCollection?.Count ?? 0;
			}
			catch (SPQueryThrottledException ex2)
			{
				ULS.SendTraceTag(1714974772u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Monitorable, "List {0} in site {1} has too many items to display: {2}", list.Title, parentWeb.Url, ex2.Message);
				return result;
			}
			if (num2 <= 0)
			{
				ULS.SendTraceTag(947288168u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "SMListItemData.LoadChildItems: No results returned for query {0}", sPQuery.Query);
				return result;
			}
			if (num2 < num)
			{
				siteMgmtDataSource.TotalRowCount = (int)num * pageIndex + num2;
			}
			foreach (SPListItem item in sPListItemCollection)
			{
				DataRow dataRow = table.NewRow();
				ObjectSerializer objectSerializer = null;
				if (item.Folder != null && !siteMgmtDataSource.ShowListFolders)
				{
					continue;
				}
				bool flag2 = SiteManagerUtils.IsDocumentSetContentTypeId(item.ContentTypeId);
				objectSerializer = ((item.Folder == null || !item.Folder.Exists || flag2) ? ObjectSerializer.GetObjectSerializer(item) : ObjectSerializer.GetObjectSerializer(item.Folder));
				foreach (string columnName2 in siteMgmtDataSource.ColumnDefinitions.ColumnNames)
				{
					string internalName = siteMgmtDataSource.ColumnDefinitions.GetInternalName(columnName2);
					if (internalName.Equals("EncodedID"))
					{
						dataRow[internalName] = objectSerializer.Id;
					}
					else if (internalName.Equals("TypeImage"))
					{
						dataRow[internalName] = objectSerializer.Id;
					}
					else if (internalName.Equals("TypeId"))
					{
						dataRow[internalName] = objectSerializer.Type;
					}
					else if (internalName.Equals("Category"))
					{
						dataRow[internalName] = DBNull.Value;
					}
					else if (!string.IsNullOrEmpty(internalName))
					{
						string text4 = string.Empty;
						try
						{
							SPFieldType columnType = siteMgmtDataSource.ColumnDefinitions.GetColumnType(columnName2);
							SPField field = item.Fields.GetField(internalName);
							if (item[internalName] != null)
							{
								if (field.Type == SPFieldType.Text)
								{
									text4 = field.GetValidatedString(item[internalName]);
								}
								else if (field.Type == SPFieldType.Note)
								{
									text4 = SPHttpUtility.HtmlEncode(field.GetValidatedString(item[internalName]));
								}
								else if (cultureWeb != null && columnType == SPFieldType.DateTime)
								{
									try
									{
										DateTime date = (DateTime)item[internalName];
										text4 = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(SPUtility.FormatDate(cultureWeb, date, SPDateFormat.DateTime));
									}
									catch (InvalidCastException)
									{
										ULS.SendTraceTag(929459825u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMListItemData.LoadChildItems: Failed to cast column '{0}' from '{1}' to 'DateTime'", internalName, columnType);
									}
									finally
									{
										if (string.IsNullOrEmpty(text4))
										{
											text4 = field.GetFieldValueAsHtml(item[internalName]);
										}
									}
								}
								else
								{
									text4 = field.GetFieldValueAsHtml(item[internalName]);
								}
							}
							else if (field.Type == SPFieldType.Computed && field.InternalName.Equals("URLwMenu") && objectSerializer.Type == "SPFolder")
							{
								text4 = objectSerializer.Title;
								ULS.SendTraceTag(947482167u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "SMListItemData.LoadChildItems: Folder '{0}' used '{1}' as value for Url column '{2}'", objectSerializer.Id, text4, internalName);
							}
							if (field.Id == SPBuiltInFieldId.DocIcon)
							{
								text4 = objectSerializer.Id;
							}
							else if (field.Id == SPBuiltInFieldId.LinkFilename || field.Id == SPBuiltInFieldId.LinkFilenameNoMenu)
							{
								if (item.FileSystemObjectType == SPFileSystemObjectType.File)
								{
									if (text4.LastIndexOf(".", StringComparison.Ordinal) > 0)
									{
										text4 = text4.Substring(0, text4.LastIndexOf(".", StringComparison.Ordinal));
									}
									if (objectSerializer.IsDefaultPage)
									{
										text4 += Resources.GetString("SmtMarkAsDefault");
									}
								}
							}
							else if (field.Id == FieldId.AssociatedContentType)
							{
								char[] separator = new char[1] { ',' };
								string text5 = string.Empty;
								try
								{
									if (!string.IsNullOrEmpty(text4))
									{
										text5 = text4.Split(separator)[0];
									}
								}
								catch (ArgumentException)
								{
									text5 = text4;
								}
								catch (NullReferenceException)
								{
									text5 = text4;
								}
								text4 = text5;
							}
							else if (field.Id == SPBuiltInFieldId.PreviewOnForm)
							{
								text4 = string.Empty;
								if (unchecked(item.FileSystemObjectType == SPFileSystemObjectType.File && flag))
								{
									string serverRelativeUrl = objectSerializer.File.ServerRelativeUrl;
									string text6 = serverRelativeUrl.Substring(serverRelativeUrl.LastIndexOf('/') + 1);
									serverRelativeUrl = serverRelativeUrl.Substring(0, serverRelativeUrl.LastIndexOf('/'));
									string text7 = text6.Substring(text6.LastIndexOf('.') + 1);
									text6 = text6.Substring(0, text6.LastIndexOf('.'));
									text6 = text6 + "_" + text7 + ".jpg";
									text4 = "<img src='" + serverRelativeUrl + "/_w/" + text6 + "' alt='" + field.Title + "'/>";
								}
							}
							else if (field.Id == SPBuiltInFieldId.ThumbnailOnForm)
							{
								text4 = string.Empty;
								if (item.FileSystemObjectType == SPFileSystemObjectType.File && flag)
								{
									string serverRelativeUrl2 = objectSerializer.File.ServerRelativeUrl;
									string text8 = serverRelativeUrl2.Substring(serverRelativeUrl2.LastIndexOf('/') + 1);
									serverRelativeUrl2 = serverRelativeUrl2.Substring(0, serverRelativeUrl2.LastIndexOf('/'));
									string text9 = text8.Substring(text8.LastIndexOf('.') + 1);
									text8 = text8.Substring(0, text8.LastIndexOf('.'));
									text8 = text8 + "_" + text9 + ".jpg";
									text4 = "<img src='" + serverRelativeUrl2 + "/_t/" + text8 + "' alt='" + field.Title + "'/>";
								}
							}
						}
						catch (SPException ex6)
						{
							ULS.SendTraceTag(876114553u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMListItemData.LoadChildItems: Failed to retieve value for column='{0}' because '{1}'", internalName, ex6.Message);
							text4 = Resources.GetString("SmtFailedToRetrieveValue");
						}
						catch (ArgumentException ex7)
						{
							ULS.SendTraceTag(959997233u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMListItemData.LoadChildItems: Failed to retieve value for column='{0}' because '{1}'", internalName, ex7.Message);
							text4 = Resources.GetString("SmtFailedToRetrieveValue");
						}
						dataRow[internalName] = text4;
					}
					else
					{
						dataRow[internalName] = DBNull.Value;
					}
				}
				table.Rows.Add(dataRow);
				sPQuery.ListItemCollectionPosition = sPListItemCollection.ListItemCollectionPosition;
				if (result++ <= siteMgmtDataSource.MaxRows || siteMgmtDataSource.MaxRows <= 0)
				{
					objectSerializer.Release();
					continue;
				}
				break;
			}
			if (sPQuery.ListItemCollectionPosition != null)
			{
				siteMgmtDataSource.PagingInfoArray.Add(sPQuery.ListItemCollectionPosition.PagingInfo);
			}
			return result;
		}
	}

	internal static string adjustSortExpression(string sortExpression)
	{
		string result = sortExpression;
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(sortExpression)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		XmlNamespaceManager nsmgr = new XmlNamespaceManager(xmlDocument.NameTable);
		XmlNode xmlNode = xmlDocument.DocumentElement.SelectSingleNode("/OrderBy/child::FieldRef[@Name='LinkFilename']", nsmgr);
		if (xmlNode == null)
		{
			xmlNode = xmlDocument.DocumentElement.SelectSingleNode("/OrderBy/child::FieldRef[@Name='DocIcon']", nsmgr);
		}
		if (xmlNode != null)
		{
			XmlElement xmlElement = xmlDocument.CreateElement("FieldRef");
			XmlAttribute xmlAttribute = xmlDocument.CreateAttribute("Name");
			xmlAttribute.Value = "FSObjType";
			xmlElement.Attributes.Append(xmlAttribute);
			XmlAttribute xmlAttribute2 = xmlDocument.CreateAttribute("Ascending");
			if (xmlNode.Attributes["Ascending"] == null || xmlNode.Attributes["Ascending"].Value.Equals("TRUE"))
			{
				xmlAttribute2.Value = "FALSE";
			}
			else
			{
				xmlAttribute2.Value = "TRUE";
			}
			xmlElement.Attributes.Append(xmlAttribute2);
			XmlNode xmlNode2 = xmlDocument.DocumentElement.SelectSingleNode("/OrderBy");
			xmlNode2.InsertBefore(xmlElement, xmlNode);
			result = xmlDocument.OuterXml;
		}
		return result;
	}

	private SPListItemCollectionPosition FindPage(SPList list, SPQuery query, int pageidx)
	{
		SPListItemCollectionPosition sPListItemCollectionPosition = null;
		siteMgmtDataSource.PagingInfoArray.Clear();
		query.ListItemCollectionPosition = null;
		SPListItemCollection sPListItemCollection = null;
		for (int i = 0; i <= pageidx; i = checked(i + 1))
		{
			sPListItemCollection = list.GetItems(query);
			if (sPListItemCollection.ListItemCollectionPosition != null)
			{
				sPListItemCollectionPosition = (query.ListItemCollectionPosition = sPListItemCollection.ListItemCollectionPosition);
				siteMgmtDataSource.PagingInfoArray.Add(sPListItemCollectionPosition.PagingInfo);
			}
		}
		return sPListItemCollectionPosition;
	}
}
