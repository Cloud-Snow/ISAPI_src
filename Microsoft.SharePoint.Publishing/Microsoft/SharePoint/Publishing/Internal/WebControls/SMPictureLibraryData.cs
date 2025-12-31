using System;
using System.Collections;
using System.Data;
using System.Data.Common;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

internal class SMPictureLibraryData : DataAdapter
{
	private SPWeb parentWeb;

	private SMDataSource siteMgmtDataSource;

	private ObjectSerializer smtobject;

	private CultureInfo cultureToUse = Thread.CurrentThread.CurrentCulture;

	private static char[] sep = new char[2] { '^', '|' };

	public static char[] DataSeparator => sep;

	private SMPictureLibraryData()
	{
	}

	public SMPictureLibraryData(SMDataSource siteManagerDataSource)
	{
		siteMgmtDataSource = siteManagerDataSource;
		smtobject = ObjectSerializer.GetObjectSerializer(siteManagerDataSource.SiteMgmtContext);
	}

	public override int Fill(DataSet dataSet)
	{
		int result = 0;
		if (dataSet == null)
		{
			return result;
		}
		parentWeb = smtobject.Web;
		if (dataSet.Tables[siteMgmtDataSource.SiteMgmtContext] == null)
		{
			DataTable table = CreateTable(dataSet);
			result = LoadChildItems(table);
		}
		return result;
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
			ULS.SendTraceTag(947155813u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMPictureLibraryData.CreateTable: Datasource Columndefinitions were null for context {0}", siteMgmtDataSource.SiteMgmtContext);
			throw new InvalidDataException(Resources.GetFormattedString("SmtnullDataError", "SMPictureLibraryData.CreateTable", siteMgmtDataSource.SiteMgmtContext));
		}
		dataTable = new DataTable(siteMgmtDataSource.SiteMgmtContext);
		dataTable.Locale = cultureToUse;
		foreach (string columnName in siteMgmtDataSource.ColumnDefinitions.ColumnNames)
		{
			SPFieldType columnType = siteMgmtDataSource.ColumnDefinitions.GetColumnType(columnName);
			Type dataType = SMDataSource.MapSPFieldTypeToSystemType(columnType);
			DataColumn column = new DataColumn(columnName, dataType);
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
		SPList sPList = null;
		SPFolder sPFolder = null;
		if (text.Equals("SPList"))
		{
			sPList = smtobject.List;
			if (sPList.BaseType != SPBaseType.DocumentLibrary)
			{
				string formattedString = Resources.GetFormattedString("SmtPictLibOrDocLib", "AssetPicker");
				throw new InvalidDataException(formattedString);
			}
		}
		else if (text.Equals("SPFolder"))
		{
			sPFolder = smtobject.Folder;
			if (sPFolder.ContainingDocumentLibrary.Equals(Guid.Empty))
			{
				string formattedString2 = Resources.GetFormattedString("SmtPictLibOrDocLib", "AssetPicker");
				throw new InvalidDataException(formattedString2);
			}
			sPList = parentWeb.Lists[sPFolder.ContainingDocumentLibrary];
		}
		if (sPList == null)
		{
			string formattedString3 = Resources.GetFormattedString("SmtPictLibOrDocLib", "AssetPicker");
			throw new InvalidDataException(formattedString3);
		}
		int num = 0;
		num = sPFolder?.ItemCount ?? sPList.ItemCount;
		siteMgmtDataSource.TotalRowCount = adjustTotalRowCount(num, siteMgmtDataSource.ThumbnailColumns);
		SPQuery sPQuery = new SPQuery();
		if (sPFolder != null)
		{
			sPQuery.Folder = sPFolder;
		}
		checked
		{
			sPQuery.RowLimit = (uint)(siteMgmtDataSource.ThumbnailColumns * siteMgmtDataSource.ThumbnailRows);
			int num2 = siteMgmtDataSource.PageIndex - 1;
			if (num2 >= 0 && siteMgmtDataSource.PagingInfoArray.Count > num2 && !string.IsNullOrEmpty((string)siteMgmtDataSource.PagingInfoArray[num2]))
			{
				sPQuery.ListItemCollectionPosition = new SPListItemCollectionPosition((string)siteMgmtDataSource.PagingInfoArray[siteMgmtDataSource.PageIndex - 1]);
			}
			if (!string.IsNullOrEmpty(siteMgmtDataSource.SortExpression))
			{
				sPQuery.Query = siteMgmtDataSource.SortExpression;
			}
			if (!string.IsNullOrEmpty(siteMgmtDataSource.FilterExpression))
			{
				sPQuery.Query += siteMgmtDataSource.FilterExpression;
			}
			SPListItemCollection items = sPList.GetItems(sPQuery);
			int thumbnailColumns = siteMgmtDataSource.ThumbnailColumns;
			ArrayList arrayList = null;
			int num3 = 0;
			for (int i = 0; i < items.Count; i += thumbnailColumns)
			{
				DataRow dataRow = table.NewRow();
				arrayList = new ArrayList();
				int num4 = 0;
				for (int j = 0; j < thumbnailColumns && i + j < items.Count; j++)
				{
					SPListItem sPListItem = items[i + j];
					ObjectSerializer objectSerializer = null;
					if (sPListItem.Folder != null && sPListItem.Folder.Exists)
					{
						objectSerializer = ObjectSerializer.GetObjectSerializer(sPListItem.Folder);
						num4++;
					}
					else
					{
						objectSerializer = ObjectSerializer.GetObjectSerializer(sPListItem);
						num4++;
					}
					arrayList.Add(objectSerializer);
				}
				int num5 = 0;
				foreach (string columnName in siteMgmtDataSource.ColumnDefinitions.ColumnNames)
				{
					if (!columnName.Equals("EncodedID"))
					{
						if (num5 >= Math.Min(thumbnailColumns, num4))
						{
							break;
						}
						ObjectSerializer objectSerializer2 = (ObjectSerializer)arrayList[num5];
						string value = CreateDataValue(objectSerializer2);
						dataRow[columnName] = value;
						num5++;
						num3++;
					}
				}
				table.Rows.Add(dataRow);
				sPQuery.ListItemCollectionPosition = items.ListItemCollectionPosition;
				if (result++ > siteMgmtDataSource.MaxRows && siteMgmtDataSource.MaxRows > 0)
				{
					break;
				}
			}
			if (sPQuery.ListItemCollectionPosition != null)
			{
				siteMgmtDataSource.PagingInfoArray.Add(sPQuery.ListItemCollectionPosition.PagingInfo);
			}
			return result;
		}
	}

	private static string CreateDataValue(ObjectSerializer smtobject)
	{
		string extension = null;
		string value = CommonUtilities.PrependContextLayoutsFolderWithStartSlash("images/");
		string value2 = "fldrnew.gif";
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(smtobject.Id);
		stringBuilder.Append(DataSeparator);
		if (smtobject.ListItem != null && smtobject.ListItem.File != null)
		{
			bool flag = IsImage(smtobject.ListItem.File, out extension);
			stringBuilder.Append(smtobject.ListItem[SPBuiltInFieldId.EncodedAbsThumbnailUrl]);
			stringBuilder.Append(DataSeparator);
			stringBuilder.Append(smtobject.ListItem.File.Name);
			stringBuilder.Append(DataSeparator);
			stringBuilder.Append(smtobject.ListItem.File.TotalLength.ToString(CultureInfo.CurrentCulture));
			stringBuilder.Append(DataSeparator);
			stringBuilder.Append(flag.ToString());
			stringBuilder.Append(DataSeparator);
			stringBuilder.Append(extension);
			if (flag)
			{
				object obj = null;
				object obj2 = null;
				try
				{
					obj = smtobject.ListItem[SPBuiltInFieldId.ImageWidth];
					obj2 = smtobject.ListItem[SPBuiltInFieldId.ImageHeight];
				}
				catch (ArgumentException)
				{
				}
				catch (InvalidCastException)
				{
				}
				if (obj != null && obj2 != null)
				{
					stringBuilder.Append(DataSeparator);
					stringBuilder.Append(string.Format(Thread.CurrentThread.CurrentUICulture, Resources.GetString("AssetPickerPictureSizeThumbnailTooltip"), new object[2] { obj, obj2 }));
				}
			}
		}
		else if (smtobject.Folder != null && smtobject.Folder.Exists)
		{
			stringBuilder.Append(value);
			stringBuilder.Append(value2);
			stringBuilder.Append(DataSeparator);
			stringBuilder.Append(smtobject.Folder.Name);
		}
		return stringBuilder.ToString();
	}

	private static bool IsImage(SPFile file, out string extension)
	{
		extension = file.Name.Substring(checked(file.Name.LastIndexOf('.') + 1));
		extension = extension.ToUpperInvariant();
		return extension switch
		{
			"BMP" => true, 
			"GIF" => true, 
			"JPEG" => true, 
			"JPG" => true, 
			"JPE" => true, 
			"PNG" => true, 
			_ => false, 
		};
	}

	internal static int adjustTotalRowCount(int listSize, int cols)
	{
		return checked((int)Math.Ceiling((double)listSize / (double)cols));
	}
}
