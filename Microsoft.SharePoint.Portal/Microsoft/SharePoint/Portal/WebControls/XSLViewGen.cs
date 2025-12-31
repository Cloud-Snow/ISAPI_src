using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Xml;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

internal class XSLViewGen : XslCore
{
	private IView bdcView;

	public XSLViewGen(XmlDocument xmlDom, View newView, IView bdcView)
		: base(xmlDom, newView)
	{
		if (bdcView == null)
		{
			throw new ArgumentNullException("bdcView");
		}
		this.bdcView = bdcView;
	}

	public bool SetXSLFromView(bool isDetail)
	{
		if (viewXslDom == null || view == null)
		{
			return false;
		}
		if (!SetXMLParam(GetViewSpecFromView(), "ViewSpec"))
		{
			return false;
		}
		XmlElement xmlElement = (XmlElement)GetParamNode("AllowPaging");
		if (xmlElement == null)
		{
			return false;
		}
		xmlElement.InnerText = (view.AllowPaging ? "1" : "0");
		XmlElement xmlElement2 = (XmlElement)GetParamNode("MaxItemsInPage");
		if (xmlElement2 == null)
		{
			return false;
		}
		xmlElement2.InnerText = view.MaxItemsInPage.ToString(XslCore.cultureToUse);
		if (isDetail)
		{
			XmlElement xmlElement3 = (XmlElement)GetParamNode("StyleName");
			if (xmlElement3 == null)
			{
				return false;
			}
			xmlElement3.InnerText = "RepForm3";
		}
		return true;
	}

	public XmlNode GetViewSpecFromView()
	{
		XmlElement xmlElement = viewXslDom.CreateElement("View");
		XmlNode xmlNode = xmlElement.AppendChild(viewXslDom.CreateElement("RowPath"));
		Dictionary<string, IField> dictionary = new Dictionary<string, IField>();
		foreach (IField field in bdcView.Fields)
		{
			dictionary[field.Name] = field;
		}
		xmlNode.AppendChild(viewXslDom.CreateTextNode(CreateRowPath()));
		XmlNode xmlNode2 = xmlElement.AppendChild(viewXslDom.CreateElement("Fields"));
		int num = 0;
		checked
		{
			for (num = 0; num < view.Fields.Count; num++)
			{
				XmlElement xmlElement2 = (XmlElement)xmlNode2.AppendChild(viewXslDom.CreateElement("Field"));
				string text = view.Fields[num];
				string text2 = XmlConvert.EncodeLocalName(text);
				xmlElement2.SetAttribute("Title", "ColName_" + num.ToString(CultureInfo.CurrentCulture));
				xmlElement2.SetAttribute("Value", "@" + text2);
				string value2;
				if (!dictionary.TryGetValue(view.Fields[num], out var value))
				{
					value2 = "";
				}
				else if (value.TypeDescriptor.GetProperties().ContainsKey("ComplexFormatting"))
				{
					value2 = "text";
				}
				else
				{
					Type type = value.TypeDescriptor.GetParameter().TypeReflector.GetDotNetType(value.TypeDescriptor);
					if (type.IsGenericType && !type.ContainsGenericParameters && type.GetGenericTypeDefinition() == typeof(Nullable<>))
					{
						type = type.GetGenericArguments()[0];
					}
					if (type.IsEnum)
					{
						value2 = "enum";
					}
					else if (type == typeof(Guid))
					{
						value2 = "guid";
					}
					else
					{
						switch (Type.GetTypeCode(type))
						{
						case TypeCode.Boolean:
							value2 = "boolean";
							break;
						case TypeCode.DateTime:
							value2 = "datetime";
							break;
						case TypeCode.String:
							value2 = "text";
							break;
						case TypeCode.SByte:
						case TypeCode.Byte:
						case TypeCode.Int16:
						case TypeCode.UInt16:
						case TypeCode.Int32:
						case TypeCode.UInt32:
						case TypeCode.Int64:
						case TypeCode.UInt64:
						case TypeCode.Single:
						case TypeCode.Double:
						case TypeCode.Decimal:
							value2 = "number";
							break;
						default:
							value2 = "";
							break;
						}
					}
				}
				xmlElement2.SetAttribute("Type", value2);
				if (text == view.TitleField)
				{
					xmlElement2.SetAttribute("HasMenu", "true");
				}
			}
			if (view.DisplayStreamableFields)
			{
				foreach (IMethodInstance value3 in bdcView.Entity.GetMethodInstances(MethodInstanceType.StreamAccessor).Values)
				{
					XmlElement xmlElement3 = (XmlElement)xmlNode2.AppendChild(viewXslDom.CreateElement("Field"));
					xmlElement3.SetAttribute("Title", "ColName_" + num.ToString(CultureInfo.CurrentCulture));
					xmlElement3.SetAttribute("Type", "text");
					xmlElement3.SetAttribute("StreamAccessorName", XmlConvert.EncodeLocalName(value3.Name));
					xmlElement3.SetAttribute("IsStreamableField", "true");
					num++;
				}
			}
			return xmlElement;
		}
	}

	public bool SetXMLParam(XmlNode newNode, string paramName)
	{
		bool result = false;
		XmlNode paramNode = GetParamNode(paramName);
		if (paramNode != null)
		{
			XmlNode firstChild = paramNode.FirstChild;
			if (firstChild != null)
			{
				paramNode.ReplaceChild(newNode, firstChild);
			}
			else
			{
				paramNode.AppendChild(newNode);
			}
			result = true;
		}
		return result;
	}

	private string CreateRowPath()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("/dsQueryResponse/NewDataSet/Row");
		foreach (Filter filterValue in view.FilterValues)
		{
			if (filterValue.Operator == FilterOperator.Contains || filterValue.Operator == FilterOperator.EndsWith || filterValue.Operator == FilterOperator.StartsWith)
			{
				string value = XmlConvert.EncodeLocalName(filterValue.Name);
				string value2 = CreateXpathString(filterValue.Value);
				stringBuilder.Append('[');
				switch (filterValue.Operator)
				{
				case FilterOperator.StartsWith:
					stringBuilder.Append("starts-with(@").Append(value).Append(", ")
						.Append(value2)
						.Append(')');
					break;
				case FilterOperator.EndsWith:
					stringBuilder.Append("substring(@").Append(value).Append(", string-length(@")
						.Append(value)
						.Append(")-")
						.Append(checked(filterValue.Value.Length - 1))
						.Append(") = ")
						.Append(value2);
					break;
				case FilterOperator.Contains:
					stringBuilder.Append("contains(@").Append(value).Append(", ")
						.Append(value2)
						.Append(')');
					break;
				}
				stringBuilder.Append(']');
			}
		}
		return stringBuilder.ToString();
	}

	private static string CreateXpathString(string str)
	{
		int num = -1;
		int num2 = -1;
		checked
		{
			for (int i = 0; i < str.Length; i++)
			{
				switch (str[i])
				{
				case '\'':
					num = i;
					if (num2 == -1)
					{
						continue;
					}
					break;
				case '"':
					num2 = i;
					if (num == -1)
					{
						continue;
					}
					break;
				default:
					continue;
				}
				break;
			}
			if (num == -1)
			{
				return "'" + str + "'";
			}
			if (num2 == -1)
			{
				return "\"" + str + "\"";
			}
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("concat(");
			char c = ((num < num2) ? '"' : '\'');
			int num3 = 0;
			for (int j = 0; j < str.Length; j++)
			{
				if (str[j] == c)
				{
					if (num3 != 0)
					{
						stringBuilder.Append(',');
					}
					stringBuilder.Append(c).Append(str, num3, j - num3).Append(c);
					num3 = j;
					c = ((c == '"') ? '\'' : '"');
				}
			}
			stringBuilder.Append(',').Append(c).Append(str, num3, str.Length - num3)
				.Append(c)
				.Append(')');
			return stringBuilder.ToString();
		}
	}
}
