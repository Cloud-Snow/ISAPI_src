using System;
using System.Collections;
using System.Globalization;
using System.IO;
using System.Text;
using System.Xml;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Workflow;

internal class FormUtil
{
	internal const string WSSDataFieldsNamespace = "http://schemas.microsoft.com/office/infopath/2009/WSSList/dataFields";

	internal const string InfoPathFormNamespace = "http://schemas.microsoft.com/office/infopath/2003/dataFormSolution";

	internal const string XMLSchemaNamespace = "http://www.w3.org/2001/XMLSchema-instance";

	private FormUtil()
	{
	}

	internal static string[] ToUsers(object input)
	{
		string[] displayNames = null;
		return ToUsers(input, out displayNames);
	}

	internal static string[] ToUsers(object input, out string[] displayNames)
	{
		string[] array = null;
		displayNames = null;
		string text = input as string;
		if (!string.IsNullOrEmpty(text))
		{
			text = text.Trim();
			if (!string.IsNullOrEmpty(text))
			{
				int num = text.IndexOf(' ');
				int num2 = text.IndexOf('>');
				int num3 = ((num > 1 && num < num2) ? num : num2);
				string text2 = ((num3 > 1) ? text.Substring(1, num3 - 1) : string.Empty);
				if (text.StartsWith("<", StringComparison.Ordinal) && !string.IsNullOrEmpty(text2) && text.EndsWith("</" + text2 + ">", StringComparison.Ordinal))
				{
					ArrayList arrayList = new ArrayList();
					ArrayList arrayList2 = new ArrayList();
					StringReader stringReader = null;
					try
					{
						stringReader = new StringReader("<DummyRoot>" + text + "</DummyRoot>");
						using XmlTextReader xmlTextReader = new XmlTextReader(stringReader);
						stringReader = null;
						xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
						xmlTextReader.WhitespaceHandling = WhitespaceHandling.Significant;
						xmlTextReader.Read();
						while (!xmlTextReader.EOF)
						{
							xmlTextReader.Read();
							if (!xmlTextReader.IsStartElement())
							{
								continue;
							}
							string text3 = null;
							string text4 = null;
							XmlReader xmlReader = xmlTextReader.ReadSubtree();
							xmlReader.Read();
							while (!xmlReader.EOF)
							{
								if (xmlReader.IsStartElement() && xmlReader.LocalName == "DisplayName")
								{
									text4 = xmlReader.ReadString();
								}
								else if (xmlReader.IsStartElement() && xmlReader.LocalName == "AccountId")
								{
									text3 = xmlReader.ReadString();
								}
								xmlReader.Read();
							}
							if (!string.IsNullOrEmpty(text3))
							{
								arrayList.Add(text3);
								arrayList2.Add(string.IsNullOrEmpty(text4) ? text3 : text4);
							}
						}
					}
					finally
					{
						if (stringReader != null)
						{
							stringReader.Close();
							stringReader = null;
						}
					}
					displayNames = (string[])arrayList2.ToArray(typeof(string));
					array = (string[])arrayList.ToArray(typeof(string));
				}
				else
				{
					array = text.Split(new char[1] { ';' }, StringSplitOptions.RemoveEmptyEntries);
					displayNames = (string[])array.Clone();
				}
				for (int i = 0; i < array.Length; i++)
				{
					array[i] = ((array[i] == null) ? null : array[i].Trim());
					displayNames[i] = ((displayNames[i] == null) ? null : displayNames[i].Trim());
				}
			}
		}
		return array;
	}

	internal static DateTime ToDate(object input)
	{
		try
		{
			if (!(input is DateTime result))
			{
				string text = input as string;
				if (!string.IsNullOrEmpty(text))
				{
					return DateTime.Parse(text, CultureInfo.InvariantCulture);
				}
				return DateTime.MinValue;
			}
			return result;
		}
		catch (ArgumentNullException)
		{
			return DateTime.MinValue;
		}
		catch (FormatException)
		{
			return DateTime.MinValue;
		}
	}

	internal static void ConvertToWSSTypes(SPListItem task, Hashtable htFormData)
	{
		string[] array = new string[htFormData.Keys.Count];
		htFormData.Keys.CopyTo(array, 0);
		string[] array2 = array;
		foreach (string text in array2)
		{
			bool flag = false;
			bool flag2 = false;
			flag = task.Fields.ContainsField(text);
			if (!flag)
			{
				flag = task.Fields.ContainsFieldWithStaticName(text);
				flag2 = true;
			}
			if (!flag)
			{
				continue;
			}
			SPField sPField = null;
			try
			{
				sPField = (flag2 ? task.Fields.TryGetFieldByStaticName(text) : task.Fields.GetField(text));
			}
			catch
			{
			}
			if (sPField == null)
			{
				continue;
			}
			if (sPField.Type == SPFieldType.User)
			{
				string[] array3 = ToUsers((string)htFormData[text]);
				if (array3 == null || array3.Length == 0)
				{
					htFormData.Remove(text);
					continue;
				}
				SPPrincipal sPPrincipal = null;
				try
				{
					sPPrincipal = task.Web.AllUsers.GetByEmail(array3[0]);
				}
				catch (SPException)
				{
				}
				if (sPPrincipal == null)
				{
					try
					{
						sPPrincipal = task.Web.AllUsers[array3[0]];
					}
					catch (SPException)
					{
					}
				}
				if (sPPrincipal == null)
				{
					try
					{
						SPPrincipalInfo sPPrincipalInfo = SPUtility.ResolvePrincipal(task.Web, array3[0], SPPrincipalType.All, SPPrincipalSource.All, null, inputIsEmailOnly: false);
						if (sPPrincipalInfo != null)
						{
							if (sPPrincipalInfo.PrincipalId == -1 && (sPPrincipalInfo.PrincipalType == SPPrincipalType.User || sPPrincipalInfo.PrincipalType == SPPrincipalType.SecurityGroup))
							{
								task.Web.SiteUsers.Add(sPPrincipalInfo.LoginName, sPPrincipalInfo.Email, sPPrincipalInfo.DisplayName, null);
							}
							sPPrincipal = task.Web.AllUsers[sPPrincipalInfo.LoginName];
						}
					}
					catch (SPException)
					{
					}
				}
				if (sPPrincipal == null && (sPField as SPFieldUser).SelectionMode == SPFieldUserSelectionMode.PeopleAndGroups)
				{
					try
					{
						sPPrincipal = task.Web.SiteGroups[array3[0]];
					}
					catch (SPException)
					{
					}
				}
				htFormData[text] = sPPrincipal;
			}
			else if (sPField.Type == SPFieldType.DateTime)
			{
				if (string.IsNullOrEmpty((string)htFormData[text]))
				{
					htFormData[text] = null;
				}
				else
				{
					htFormData[text] = ToDate((string)htFormData[text]);
				}
			}
			else if (sPField.Type == SPFieldType.MultiChoice && !string.IsNullOrEmpty((string)htFormData[text]))
			{
				htFormData[text] = ConvertMultiChoiceFieldValue((string)htFormData[text], toSharePoint: true);
			}
		}
	}

	internal static string ConvertMultiChoiceFieldValue(string fieldValue, bool toSharePoint)
	{
		if (string.IsNullOrEmpty(fieldValue))
		{
			return string.Empty;
		}
		string result = string.Empty;
		if (toSharePoint)
		{
			StringReader stringReader = null;
			try
			{
				XmlDocument xmlDocument = new XmlDocument();
				stringReader = new StringReader("<Values>" + fieldValue + "</Values>");
				using (XmlReader reader = XmlReader.Create(stringReader))
				{
					stringReader = null;
					xmlDocument.Load(reader);
				}
				XmlNodeList xmlNodeList = xmlDocument.SelectNodes("//*[local-name()='Value']");
				SPFieldMultiChoiceValue sPFieldMultiChoiceValue = new SPFieldMultiChoiceValue();
				foreach (XmlNode item in xmlNodeList)
				{
					if (!string.IsNullOrEmpty(item.InnerText))
					{
						sPFieldMultiChoiceValue.Add(item.InnerText);
					}
				}
				result = sPFieldMultiChoiceValue.ToString();
			}
			catch (XmlException)
			{
			}
			finally
			{
				if (stringReader != null)
				{
					stringReader.Close();
					stringReader = null;
				}
			}
		}
		else
		{
			StringBuilder stringBuilder = new StringBuilder();
			StringWriter stringWriter = null;
			try
			{
				stringWriter = new StringWriter(stringBuilder, CultureInfo.InvariantCulture);
				using XmlTextWriter xmlTextWriter = new XmlTextWriter(stringWriter);
				stringWriter = null;
				SPFieldMultiChoiceValue sPFieldMultiChoiceValue2 = new SPFieldMultiChoiceValue(fieldValue);
				for (int i = 0; i < sPFieldMultiChoiceValue2.Count; i++)
				{
					if (!string.IsNullOrEmpty(sPFieldMultiChoiceValue2[i]))
					{
						xmlTextWriter.WriteStartElement("Value");
						xmlTextWriter.WriteString(sPFieldMultiChoiceValue2[i]);
						xmlTextWriter.WriteEndElement();
					}
				}
			}
			finally
			{
				stringWriter?.Close();
			}
			result = stringBuilder.ToString();
		}
		return result;
	}

	private static void SetDateTimeToUtcInXmlNode(SPContext context, ref XmlDocument xd, XmlNode xn)
	{
		foreach (XmlNode childNode in xn.ChildNodes)
		{
			if (!childNode.HasChildNodes)
			{
				continue;
			}
			if (childNode.ChildNodes.Count == 1 && !childNode.FirstChild.HasChildNodes)
			{
				if (DateTime.TryParseExact(childNode.InnerText, "s", CultureInfo.InvariantCulture, DateTimeStyles.None, out var result))
				{
					result = DateTime.SpecifyKind(result, DateTimeKind.Local);
					DateTime value = context.RegionalSettings.TimeZone.LocalTimeToUTC(result);
					childNode.InnerText = DateTime.SpecifyKind(value, DateTimeKind.Utc).ToString("o", CultureInfo.InvariantCulture);
				}
			}
			else
			{
				SetDateTimeToUtcInXmlNode(context, ref xd, childNode);
			}
		}
	}

	internal static string NormalizeDateTime(SPContext context, string formData)
	{
		if (string.IsNullOrEmpty(formData))
		{
			return formData;
		}
		XmlDocument xd = new XmlDocument();
		StringReader stringReader = null;
		try
		{
			stringReader = new StringReader(formData);
			using XmlTextReader xmlTextReader = new XmlTextReader(stringReader);
			stringReader = null;
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xd.Load(xmlTextReader);
		}
		catch (XmlException)
		{
			return formData;
		}
		finally
		{
			stringReader?.Close();
		}
		XmlNode firstChild = xd.FirstChild;
		if (firstChild.LocalName == "myFields")
		{
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(xd.NameTable);
			xmlNamespaceManager.AddNamespace("dfs", "http://schemas.microsoft.com/office/infopath/2003/dataFormSolution");
			xmlNamespaceManager.AddNamespace("d", "http://schemas.microsoft.com/office/infopath/2009/WSSList/dataFields");
			string xpath = "/dfs:myFields/dfs:dataFields/d:SharePointListItem_RW";
			XmlNode xmlNode = xd.SelectSingleNode(xpath, xmlNamespaceManager);
			if (xmlNode == null)
			{
				return formData;
			}
			SetDateTimeToUtcInXmlNode(context, ref xd, xmlNode);
		}
		return xd.InnerXml;
	}
}
