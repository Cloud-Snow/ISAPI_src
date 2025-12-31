using System;
using System.Collections.Generic;
using System.Data;
using System.Data.Common;
using System.Globalization;
using System.IO;
using System.Threading;
using System.Web;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

internal class SMColumnData : DataAdapter
{
	private const string RenderFailedText = "RENDER FAILED";

	private SPWeb parentWeb;

	private SMDataSource siteMgmtDataSource;

	private SPWeb cultureWeb;

	private string columnName;

	private string viewName;

	private ObjectSerializer smtobject;

	private CultureInfo cultureToUse = Thread.CurrentThread.CurrentCulture;

	private bool useRootWebCulture = true;

	private SMColumnData()
	{
	}

	public SMColumnData(SMDataSource siteMgmtDataSource, string columnName, string viewName)
	{
		this.siteMgmtDataSource = siteMgmtDataSource;
		smtobject = ObjectSerializer.GetObjectSerializer(siteMgmtDataSource.SiteMgmtContext);
		this.viewName = (string.IsNullOrEmpty(viewName) ? smtobject.List.DefaultView.Title : viewName);
		if (smtobject.Type.Equals("SPList"))
		{
			this.siteMgmtDataSource.ColumnDefinitions = new SmtListColumnDefinitionCollection(smtobject.List, this.viewName);
		}
		else if (smtobject.Type.Equals("SPFolder"))
		{
			SPList list = smtobject.Folder.ParentWeb.Lists[smtobject.Folder.ContainingDocumentLibrary];
			this.siteMgmtDataSource.ColumnDefinitions = new SmtListColumnDefinitionCollection(list, this.viewName);
		}
		this.columnName = columnName;
	}

	public override int Fill(DataSet dataSet)
	{
		int num = 0;
		if (dataSet == null)
		{
			return num;
		}
		parentWeb = smtobject.Web;
		cultureWeb = parentWeb;
		if (useRootWebCulture)
		{
			cultureWeb = SPControl.GetContextWeb(HttpContext.Current);
		}
		if (parentWeb == null)
		{
			return num;
		}
		DataTable dataTable = new DataTable(smtobject.Id);
		dataTable.Locale = cultureToUse;
		DataColumn column = new DataColumn(columnName + "_DisplayName", Type.GetType("System.String"));
		dataTable.Columns.Add(column);
		DataColumn column2 = new DataColumn(columnName, Type.GetType("System.String"));
		dataTable.Columns.Add(column2);
		dataSet.Tables.Add(dataTable);
		return checked(num + LoadColumnValues(dataTable));
	}

	private int LoadColumnValues(DataTable table)
	{
		int num = 0;
		DataColumn column = table.Columns[0];
		DataColumn dataColumn = table.Columns[1];
		SPList sPList = null;
		SPFolder sPFolder = null;
		if (smtobject.Type.Equals("SPList"))
		{
			sPList = smtobject.List;
		}
		else if (smtobject.Type.Equals("SPFolder"))
		{
			sPFolder = smtobject.Folder;
			try
			{
				SPListItem item = sPFolder.Item;
				sPList = item.ParentList;
			}
			catch (SPException)
			{
				sPList = null;
			}
		}
		if (sPList == null)
		{
			return num;
		}
		string empty = string.Empty;
		empty = ((!dataColumn.ColumnName.Equals("TypeImage")) ? siteMgmtDataSource.ColumnDefinitions.GetExternalName(dataColumn.ColumnName) : "DocIcon");
		SPFieldType columnType = siteMgmtDataSource.ColumnDefinitions.GetColumnType(empty);
		if (string.IsNullOrEmpty(empty))
		{
			ULS.SendTraceTag(896218738u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMColumndata.LoadColumnValues() - Empty or null display name for SPField for {0}", columnName);
			return num;
		}
		try
		{
			sPList.Fields.GetField(empty);
		}
		catch (SPException ex2)
		{
			ULS.SendTraceTag(943289657u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMColumndata.LoadColumnValues() - Could not retrieve SPField for {0} because {1}", columnName, ex2.Message);
			return num;
		}
		string fieldname = (dataColumn.ColumnName.Equals("TypeImage") ? empty : dataColumn.ColumnName);
		Dictionary<string, string> distinctValues = GetDistinctValues(sPList, sPFolder, viewName, fieldname, siteMgmtDataSource.FilterExpression);
		foreach (string key in distinctValues.Keys)
		{
			DataRow dataRow = table.NewRow();
			string value = distinctValues[key];
			string value2 = key;
			if (string.IsNullOrEmpty(value) || key.Contains(SMFilteredDataSetHelper.allString))
			{
				continue;
			}
			if (columnType == SPFieldType.DateTime)
			{
				DateTime dateTime;
				try
				{
					dateTime = SPUtility.ParseDate(cultureWeb, key, SPDateFormat.DateOnly, bToUTC: false);
				}
				catch (SPException)
				{
					continue;
				}
				catch (ArgumentException)
				{
					continue;
				}
				catch (FormatException)
				{
					continue;
				}
				string value3 = dateTime.ToString();
				string.IsNullOrEmpty(value3);
				dataRow[column] = value;
				dataRow[dataColumn] = value2;
			}
			else
			{
				dataRow[column] = value2;
				dataRow[dataColumn] = value2;
			}
			table.Rows.Add(dataRow);
			num = checked(num + 1);
		}
		if (num == 0)
		{
			DataRow dataRow2 = table.NewRow();
			dataRow2[column] = DBNull.Value;
			dataRow2[dataColumn] = DBNull.Value;
			table.Rows.Add(dataRow2);
		}
		return num;
	}

	private static Dictionary<string, string> GetDistinctValues(SPList list, SPFolder folder, string viewname, string fieldname, string filterExp)
	{
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		string text = string.Empty;
		string text2 = "<SELECT";
		string text3 = "</SELECT>";
		string value = "OPTION";
		string name = "Value";
		checked
		{
			try
			{
				SPView sPView = list.Views[viewname];
				SPQuery sPQuery = new SPQuery();
				sPQuery.DatesInUtc = true;
				if (folder != null)
				{
					sPView.Scope = SPViewScope.RecursiveAll;
					sPQuery.Folder = folder;
				}
				string text4 = sPView.Query;
				if (!string.IsNullOrEmpty(filterExp))
				{
					text4 += filterExp;
				}
				sPQuery.ViewXml = sPView.PropertiesXml.Substring(0, sPView.PropertiesXml.Length - 2) + "><Query>" + text4 + "</Query><ViewFields><FieldRef Name='" + SPHttpUtility.HtmlEncode(fieldname) + "'/></ViewFields><RowLimit>1</RowLimit><ViewHeader><Fields><Field/></Fields></ViewHeader><ViewBody/><ViewFooter/><ViewEmpty><Fields><Field/></Fields></ViewEmpty></View>";
				text = list.RenderAsHtml(sPQuery);
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(1700949049u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SMColumndata.GetDistinctValues() - Exception building/executing RenderAsHtml: {0}; Callstack: {1}", ex.Message, ex.StackTrace);
			}
			int num = text.IndexOf(text2, StringComparison.Ordinal);
			int num2 = text.IndexOf(text3, num + text2.Length, StringComparison.Ordinal);
			if (num > -1 && num2 > num)
			{
				string text5 = text.Substring(num, num2 + text3.Length - num);
				text5 = text5.Replace("SELECTED", "");
				XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(text5));
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				try
				{
					string empty = string.Empty;
					string value2 = string.Empty;
					xmlTextReader.Normalization = true;
					while (xmlTextReader.Read())
					{
						switch (xmlTextReader.NodeType)
						{
						case XmlNodeType.Element:
							if (xmlTextReader.LocalName.Equals(value))
							{
								value2 = xmlTextReader.GetAttribute(name);
							}
							break;
						case XmlNodeType.Text:
							empty = xmlTextReader.ReadContentAsString();
							if (!dictionary.ContainsKey(empty))
							{
								dictionary.Add(empty, value2);
							}
							break;
						}
					}
				}
				finally
				{
					xmlTextReader.Close();
				}
			}
			else if (text.Contains("RENDER FAILED"))
			{
				throw new SPQueryThrottledException();
			}
			return dictionary;
		}
	}
}
