using System;
using System.IO;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

internal class SmtListColumnDefinitionCollection : SmtColumnDefinitionCollection
{
	private string viewname;

	private string query;

	private string whereclause;

	private string orderbyclause;

	internal string ViewName => viewname;

	internal string WhereClause => whereclause;

	internal string OrderByClause => orderbyclause;

	internal SmtListColumnDefinitionCollection(SPList list, string viewName)
	{
		viewname = list.DefaultView.Title;
		foreach (SPView view in list.Views)
		{
			if (view.Title.Equals(viewName))
			{
				viewname = viewName;
				break;
			}
		}
		object[] data = new object[2] { viewname, list.Title };
		ULS.SendTraceTag(876114742u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "SmtListColumnDefinition.ctor: Using View '{0}' for List '{1}'", data);
		Initialize(list);
	}

	private void Initialize(SPList list)
	{
		string text = "<myquery>";
		string text2 = "</myquery>";
		query = list.Views[ViewName].Query;
		if (string.IsNullOrEmpty(query))
		{
			string formattedString = Resources.GetFormattedString("SmtViewDoesNotExist", ViewName);
			ULS.SendTraceTag(876114743u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, formattedString);
		}
		if (!string.IsNullOrEmpty(query))
		{
			whereclause = string.Empty;
			orderbyclause = string.Empty;
			string text3 = query;
			try
			{
				text3 = "<?xml version='1.0' encoding='utf-8'?>" + text + query + text2;
				XmlDocument xmlDocument = new XmlDocument();
				xmlDocument.LoadXml(text3);
			}
			catch (XmlException ex)
			{
				object[] data = new object[1] { ex.Message };
				ULS.SendTraceTag(896218934u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SmtListColumnDefinitionCollection.Initialize - attempting recovery from xml parse error: '{0}'", data);
				throw;
			}
			using XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(text3));
			try
			{
				xmlTextReader.Normalization = true;
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				xmlTextReader.MoveToContent();
				while (xmlTextReader.Read() && !xmlTextReader.EOF)
				{
					switch (xmlTextReader.NodeType)
					{
					case XmlNodeType.Element:
						if (xmlTextReader.LocalName.Equals("Where"))
						{
							whereclause = xmlTextReader.ReadInnerXml();
							if (xmlTextReader.NodeType == XmlNodeType.Element && xmlTextReader.LocalName.Equals("OrderBy"))
							{
								orderbyclause = xmlTextReader.ReadInnerXml();
							}
						}
						else if (xmlTextReader.LocalName.Equals("OrderBy"))
						{
							orderbyclause = xmlTextReader.ReadInnerXml();
							if (xmlTextReader.NodeType == XmlNodeType.Element && xmlTextReader.LocalName.Equals("Where"))
							{
								whereclause = xmlTextReader.ReadInnerXml();
							}
						}
						break;
					}
				}
			}
			catch (XmlException ex2)
			{
				object[] data2 = new object[1] { ex2.Message };
				ULS.SendTraceTag(896218935u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SmtListColumnDefinitionCollection.Initialize - could not recover from xml parse error: '{0}'", data2);
				throw;
			}
			finally
			{
				xmlTextReader.Close();
			}
		}
		else
		{
			query = string.Empty;
		}
		AddColumnsToDefaultView(list);
		checked
		{
			int num = base.MandatoryColumnCount - 1;
			bool flag = false;
			if (list.BaseType == SPBaseType.DocumentLibrary)
			{
				string key = Resources.GetString("SmtOLContainerTypeName");
				base.InternalNames.Add(key, "TypeImage");
				base.FldTypes.Add(key, SPFieldType.Text);
				base.Filterable.Add(key, value: true);
				base.Sortable.Add(key, value: true);
				flag = true;
				num++;
			}
			SPViewFieldCollection viewFields = list.Views[viewname].ViewFields;
			foreach (string item in viewFields)
			{
				SPField sPField = null;
				try
				{
					sPField = list.Fields.GetField(item);
				}
				catch (ArgumentException)
				{
				}
				if (sPField != null && (!sPField.Title.Equals("Status") || !list.Title.Equals("Long Running Operation Status")) && sPField != null && !string.IsNullOrEmpty(sPField.Title) && (!flag || !item.Equals("DocIcon", StringComparison.Ordinal)) && !base.InternalNames.ContainsKey(sPField.Title))
				{
					num++;
					if (string.IsNullOrEmpty(base.MenuColumn) && sPField.Title.ToUpperInvariant().Contains(Resources.GetString("SmtDisplayNameTitle")))
					{
						base.MenuColumn = sPField.Title;
						base.MenuColumnNumber = num;
					}
					if (string.IsNullOrEmpty(base.MenuColumn) && sPField.Title.ToUpperInvariant().Contains(Resources.GetString("SmtDisplayNameName")))
					{
						base.MenuColumn = sPField.Title;
						base.MenuColumnNumber = num;
					}
					if (string.IsNullOrEmpty(base.MenuColumn) && sPField.Title.ToUpperInvariant().Contains(Resources.GetString("SmtDisplayUrlName")))
					{
						base.MenuColumn = sPField.Title;
						base.MenuColumnNumber = num;
					}
					base.InternalNames.Add(sPField.Title, item);
					base.Filterable.Add(sPField.Title, sPField.Filterable);
					base.Sortable.Add(sPField.Title, sPField.Sortable);
					if (sPField.Type == SPFieldType.Invalid && sPField.FieldValueType == typeof(DateTime))
					{
						sPField.Type = SPFieldType.DateTime;
					}
					base.FldTypes.Add(sPField.Title, sPField.Type);
				}
			}
		}
	}

	private static void AddColumnsToDefaultView(SPList list)
	{
		if (!list.Title.Equals("Long Running Operation Status") || list.DefaultView.ViewFields.Count > 5 || !list.DoesUserHavePermissions(SPBasePermissions.ManageLists))
		{
			return;
		}
		string[] array = new string[10] { "Type Of Job", "Title", "ID", "Time Started", "User Name", "Status", "Status Description", "Sucesses Encountered", "Errors Encountered", "Time Last Updated" };
		try
		{
			SPView defaultView = list.DefaultView;
			defaultView.ViewFields.DeleteAll();
			for (int i = 0; i < array.Length; i = checked(i + 1))
			{
				foreach (SPField field in list.Fields)
				{
					if (field.Title.Equals(array[i]))
					{
						defaultView.ViewFields.Add(field);
					}
				}
			}
			list.ParentWeb.AllowUnsafeUpdates = true;
			defaultView.Update();
		}
		finally
		{
			list.ParentWeb.AllowUnsafeUpdates = false;
		}
	}
}
