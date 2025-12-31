using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Threading;
using System.Xml;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Mobile.WebControls;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint;

/// <summary>Represents a calculated field in a list.</summary>
[ClientCallableType(Name = "FieldCalculated", ServerTypeId = "{F9EE4627-2914-46cd-806A-4921F96A0C72}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFieldCalculated : SPField
{
	private NumberFormatInfo m_nfi;

	private bool noHtmlEncode;

	/// <summary>Gets the field type control that is used to render the field.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.WebControls.BaseFieldControl" /> object that represents the control.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			BaseFieldControl baseFieldControl = new CalculatedField();
			baseFieldControl.FieldName = base.InternalName;
			return baseFieldControl;
		}
	}

	/// <summary>Gets the mobile field type control that is used to render the field.    </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl" /> object that represents the control.</returns>
	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl FieldRenderingMobileControl => new Microsoft.SharePoint.MobileControls.SPMobileCalculatedField();

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.Mobile.WebControls.SPMobileBaseFieldControl FieldRenderingMobileWebControl => new Microsoft.SharePoint.Mobile.WebControls.SPMobileCalculatedField();

	internal string ReferencedFieldsSchema => ReferencedFieldsSchemaFromListFields(null);

	/// <summary>Gets or sets the formula that is used for calculation in the field. </summary>
	/// <returns>A string that contains the formula. For information about the different kinds of formulas that you can assign to the Formula property, see Calculated Field Formulas.</returns>
	[ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotEmpty)]
	[ClientCallable]
	public string Formula
	{
		get
		{
			return DisplayFormulaFromListFields(null);
		}
		set
		{
			SetInnerXmlForNode("Formula", SPHttpUtility.XmlValueEncode(value));
		}
	}

	/// <summary>Gets or sets the currency format that is used in the field. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPCurrencyFieldFormats" /> value that specifies the currency format.</returns>
	[Obsolete("This property is no longer supported and will be removed in a future release. Use CurrencyLocaleId as an alternative.")]
	public SPCurrencyFieldFormats Currency
	{
		get
		{
			return (SPCurrencyFieldFormats)CurrencyLocaleId;
		}
		set
		{
			CurrencyLocaleId = (int)value;
		}
	}

	/// <summary>Gets or sets the locale ID that is used for currency on the Web site.</summary>
	/// <returns>A 32-bit integer that specifies the locale ID.</returns>
	public int CurrencyLocaleId
	{
		get
		{
			SPWeb web = base.Fields.Web;
			if (GetFieldIntValue("LCID", out var outInt))
			{
				return outInt;
			}
			return web.CurrencyLocaleID;
		}
		set
		{
			SetFieldAttributeValue("LCID", Convert.ToString(value, CultureInfo.InvariantCulture));
			m_nfi = null;
		}
	}

	/// <summary>Gets or sets the number format that is displayed in the field. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPNumberFormatTypes" /> value that specifies a number format.</returns>
	public SPNumberFormatTypes DisplayFormat
	{
		get
		{
			if (base.HasExternalDataSource)
			{
				return SPNumberFormatTypes.Automatic;
			}
			if (GetFieldIntValue("Decimals", out var outInt) || outInt >= -1 || outInt <= 5)
			{
				return (SPNumberFormatTypes)outInt;
			}
			return SPNumberFormatTypes.Automatic;
		}
		set
		{
			if (value <= SPNumberFormatTypes.Automatic || value > SPNumberFormatTypes.FiveDecimals)
			{
				RemoveFieldAttributeValue("Decimals");
			}
			else
			{
				SetFieldIntValue("Decimals", (int)value);
			}
		}
	}

	/// <summary>Gets or sets how values are formatted in the field. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPFieldType" /> value that specifies how values are formatted.</returns>
	[ClientCallableConstraint(FixedId = "a", Type = ClientCallableConstraintType.ConditionalExpressionTrue, Expression = "{0} == FieldType.Text || {0} == FieldType.Number || {0} == FieldType.Integer || {0} == FieldType.Currency || {0} == FieldType.Boolean || {0} == FieldType.DateTime", Value = "It MUST be FieldType.Text or FieldType.Number or FieldType.Integer or FieldType.Currency or FieldType.Boolean or FieldType.DateTime")]
	[ClientCallable]
	public SPFieldType OutputType
	{
		get
		{
			string fieldAttributeValue = GetFieldAttributeValue("ResultType", 25);
			if (fieldAttributeValue == null)
			{
				return SPFieldType.Text;
			}
			return SPField.GetFieldType(fieldAttributeValue);
		}
		set
		{
			if (value == SPFieldType.Text || value == SPFieldType.Number || value == SPFieldType.Integer || value == SPFieldType.Currency || value == SPFieldType.Boolean || value == SPFieldType.DateTime)
			{
				SetFieldAttributeValue("ResultType", Enum.GetName(SPFieldType.Invalid.GetType(), value));
				return;
			}
			throw new ArgumentOutOfRangeException();
		}
	}

	/// <summary>Gets or sets a Boolean value that determines whether values in the field are displayed as percentages. </summary>
	/// <returns>true to render values in the field as percentages; otherwise, false.</returns>
	public virtual bool ShowAsPercentage
	{
		get
		{
			if (OutputType == SPFieldType.Number)
			{
				return GetFieldBoolValue("Percentage");
			}
			return false;
		}
		set
		{
			if (OutputType != SPFieldType.Number)
			{
				throw new ArgumentOutOfRangeException();
			}
			SetFieldBoolValue("Percentage", value);
		}
	}

	/// <summary>Gets or sets the date and time formatting that is used in the field. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPDateTimeFieldFormatType" /> value that specifies a date and time format.</returns>
	[ClientCallable]
	public SPDateTimeFieldFormatType DateFormat
	{
		get
		{
			string fieldAttributeValue = GetFieldAttributeValue("Format", 16);
			if (fieldAttributeValue != null)
			{
				return (SPDateTimeFieldFormatType)Enum.Parse(typeof(SPDateTimeFieldFormatType), fieldAttributeValue);
			}
			return SPDateTimeFieldFormatType.DateOnly;
		}
		set
		{
			SetFieldAttributeValue("Format", Enum.GetName(SPDateTimeFieldFormatType.DateOnly.GetType(), value));
		}
	}

	private NumberFormatInfo CurrencyFormat
	{
		get
		{
			if (m_nfi == null)
			{
				CultureInfo currentCulture = Thread.CurrentThread.CurrentCulture;
				if (currentCulture.LCID == CurrencyLocaleId && (DisplayFormat == SPNumberFormatTypes.Automatic || DisplayFormat == (SPNumberFormatTypes)currentCulture.NumberFormat.CurrencyDecimalDigits))
				{
					return currentCulture.NumberFormat;
				}
				m_nfi = (NumberFormatInfo)Thread.CurrentThread.CurrentCulture.NumberFormat.Clone();
				SPFieldCurrency.GetCombinedNumberFormatInfo(m_nfi, CurrencyLocaleId, DisplayFormat);
			}
			else if (m_nfi.CurrencyDecimalDigits != (int)DisplayFormat)
			{
				if (DisplayFormat == SPNumberFormatTypes.Automatic)
				{
					m_nfi.CurrencyDecimalDigits = 2;
				}
				else
				{
					m_nfi.CurrencyDecimalDigits = (int)DisplayFormat;
				}
			}
			return m_nfi;
		}
	}

	internal override bool ShowInVersionHistoryDefault => !base.Hidden;

	internal bool NoHtmlEncode
	{
		get
		{
			return noHtmlEncode;
		}
		set
		{
			noHtmlEncode = value;
		}
	}

	public override string JSLink
	{
		get
		{
			string jSLink = base.JSLink;
			if (!string.IsNullOrEmpty(jSLink))
			{
				return jSLink;
			}
			if (GetType() == typeof(SPFieldCalculated))
			{
				return "clienttemplates.js";
			}
			return string.Empty;
		}
		set
		{
			base.JSLink = value;
		}
	}

	internal SPFieldCalculated(SPFieldCollection fields, int index)
		: base(fields, index)
	{
	}

	internal string ReferencedFieldsSchemaFromListFields(SPFieldCollection fldsList)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<Fields>");
		SPFieldCollection availableFields = base.Fields.Web.AvailableFields;
		if (base.FieldReferences == null)
		{
			return null;
		}
		int num = 0;
		IList<Guid> list = null;
		if (fldsList != null)
		{
			list = base.FieldRefIds;
		}
		string[] fieldReferences = base.FieldReferences;
		foreach (string text in fieldReferences)
		{
			SPField sPField = null;
			if (list != null && list.Count > num)
			{
				sPField = fldsList.GetFieldById(list[num], bThrowException: false);
			}
			if (sPField == null)
			{
				sPField = availableFields.GetFieldByInternalName(text, bThrowException: false);
			}
			if (sPField != null)
			{
				if (sPField.InternalName == text)
				{
					stringBuilder.Append(sPField.SchemaXml);
				}
				else
				{
					string internalName = sPField.InternalName;
					sPField.SetFieldAttributeValue("Name", text);
					stringBuilder.Append(sPField.SchemaXml);
					sPField.SetFieldAttributeValue("Name", internalName);
				}
			}
			num++;
		}
		stringBuilder.Append("</Fields>");
		return stringBuilder.ToString();
	}

	internal string DisplayFormulaFromListFields(SPFieldCollection flds)
	{
		string text = null;
		XmlNode nodeFromXmlDom = GetNodeFromXmlDom("Formula");
		GetNodeFromXmlDom("FieldRefs");
		if (nodeFromXmlDom != null)
		{
			text = SPGlobal.HtmlDecode(nodeFromXmlDom.InnerText);
			if (text != null)
			{
				SPWeb web = base.Fields.Web;
				string text2 = null;
				string text3 = null;
				if (base.Fields.List != null)
				{
					text3 = base.Fields.List.InternalName;
				}
				else
				{
					text2 = ReferencedFieldsSchemaFromListFields(flds);
				}
				if (text3 != null || text2 != null)
				{
					try
					{
						text = web.Request.CallCalcEngine(1, web.Url, text3, text, text2);
					}
					catch (SPException)
					{
					}
				}
			}
		}
		return text;
	}

	private static int CountSubstring(string str, string substr)
	{
		int num = 0;
		int num2 = 0;
		while (num2 >= 0)
		{
			num2 = str.IndexOf(substr, num2);
			if (num2 >= 0)
			{
				num++;
				num2 += substr.Length;
			}
		}
		return num;
	}

	internal static void CheckFormulaForTemplate(SPWeb web, XmlDocument xd, XmlElement xroot)
	{
		XmlElement xmlElement = xroot.SelectSingleNode("Formula") as XmlElement;
		XmlNode xmlNode = xroot.SelectSingleNode("FieldRefs");
		if (xmlElement == null || xmlNode != null)
		{
			return;
		}
		string innerText = xmlElement.InnerText;
		List<Guid> list = new List<Guid>();
		string bstrString = SPField.ParseFormula(web, innerText, list, null);
		string formulaBadColumnNameToken = SPField.GetFormulaBadColumnNameToken(web);
		int num = CountSubstring(innerText, formulaBadColumnNameToken);
		string text = web.Request.CallCalcEngine(0, web.Url, null, innerText, bstrString);
		if (string.IsNullOrEmpty(text) || CountSubstring(text, formulaBadColumnNameToken) > num)
		{
			text = web.Request.CallCalcEngine(2, web.Url, null, innerText, xroot.GetAttribute("DisplayName"));
		}
		if (string.IsNullOrEmpty(text))
		{
			text = innerText;
		}
		xmlElement.InnerText = text;
		xmlNode = xd.CreateElement("FieldRefs");
		foreach (Guid item in list)
		{
			SPField sPField = web.AvailableFields[item];
			XmlElement xmlElement2 = xd.CreateElement("FieldRef");
			xmlElement2.SetAttribute("Name", sPField.InternalName);
			xmlElement2.SetAttribute("ID", sPField.Id.ToString("b"));
			xmlNode.AppendChild(xmlElement2);
		}
		if (list.Count > 0)
		{
			xroot.InsertAfter(xmlNode, xmlElement);
		}
	}

	internal static string GetCalcLibErrorString(string strErrorCode)
	{
		return strErrorCode switch
		{
			"0" => SPResource.GetString("CalcLibErrorDiv0"), 
			"1" => SPResource.GetString("CalcLibErrorValue"), 
			"3" => SPResource.GetString("CalcLibErrorNull"), 
			"4" => SPResource.GetString("CalcLibErrorCirc"), 
			"5" => SPResource.GetString("CalcLibErrorNum"), 
			"6" => SPResource.GetString("CalcLibErrorRef"), 
			"7" => SPResource.GetString("CalcLibErrorNA"), 
			_ => SPResource.GetString("CalcLibErrorName"), 
		};
	}

	private string GetFieldValueAsTextOrHtml(object value, bool asHtml)
	{
		if (value == null)
		{
			return string.Empty;
		}
		if (NoHtmlEncode)
		{
			asHtml = false;
		}
		string empty = string.Empty;
		string empty2 = string.Empty;
		if (value is string text)
		{
			empty2 = text;
			int num = SPUtility.StsBinaryCompareIndexOf(empty2, ";#");
			if (num < 0)
			{
				throw new ArgumentOutOfRangeException();
			}
			empty = empty2.Substring(0, num).ToUpper(CultureInfo.InvariantCulture);
			empty2 = empty2.Substring(num + ";#".Length);
			if (OutputType == SPFieldType.Invalid || OutputType == SPFieldType.Error || empty == "ERROR")
			{
				string formattedErrorValue = GetFormattedErrorValue(empty, empty2);
				if (asHtml)
				{
					return SPHttpUtility.HtmlEncode(formattedErrorValue);
				}
				return formattedErrorValue;
			}
			try
			{
				switch (empty)
				{
				case "FLOAT":
				{
					double data = Convert.ToDouble(empty2, CultureInfo.InvariantCulture);
					CultureInfo currentCulture = Thread.CurrentThread.CurrentCulture;
					if (OutputType == SPFieldType.Currency)
					{
						string text2 = SPFieldCurrency.FormatValue(data, CurrencyFormat);
						if (asHtml)
						{
							text2 = SPHttpUtility.HtmlEncode(text2);
						}
						return text2;
					}
					if (asHtml)
					{
						return SPFieldNumber.GetFieldValueAsHtml(data, currentCulture, ShowAsPercentage, DisplayFormat);
					}
					return SPFieldNumber.GetFieldValueAsText(data, currentCulture, ShowAsPercentage, DisplayFormat);
				}
				case "DATETIME":
				{
					if (base.IsXLVWPConnection)
					{
						return empty2;
					}
					DateTime dateTime = SPUtility.CreateSystemDateTimeFromXmlDataDateTimeFormat(empty2);
					SPDateFormat sPDateFormat = ((DateFormat != SPDateTimeFieldFormatType.DateTime) ? SPDateFormat.DateOnly : SPDateFormat.DateTime);
					if (asHtml)
					{
						return SPFieldDateTime.GetFieldValueAsHtml(dateTime, base.Fields.Web, sPDateFormat);
					}
					return SPUtility.FormatDate(base.Fields.Web, dateTime, sPDateFormat, !base.IsFormRendering);
				}
				case "BOOLEAN":
				{
					bool data2;
					switch (empty2)
					{
					case "TRUE":
					case "-1":
					case "1":
						data2 = true;
						break;
					default:
						data2 = false;
						break;
					}
					if (asHtml)
					{
						return SPFieldBoolean.GetFieldValueAsHtml(data2);
					}
					return SPFieldBoolean.GetFieldValueAsText(data2);
				}
				default:
					if (asHtml)
					{
						return SPHttpUtility.HtmlEncode(empty2);
					}
					return empty2;
				}
			}
			catch (ArgumentOutOfRangeException)
			{
				if (asHtml)
				{
					return SPHttpUtility.HtmlEncode(empty2);
				}
				return empty2;
			}
		}
		throw new ArgumentOutOfRangeException();
	}

	private string GetFormattedErrorValue(string strType, string strData)
	{
		if (strType == "ERROR")
		{
			return GetCalcLibErrorString(strData);
		}
		return SPHttpUtility.HtmlEncode(SPResource.GetString("CalcLibErrorName"));
	}

	/// <summary>Returns the field value as plain text.</summary>
	/// <returns>A string that contains the value as plain text, for example, without HTML.</returns>
	/// <param name="value"></param>
	public override string GetFieldValueAsText(object value)
	{
		return GetFieldValueAsTextOrHtml(value, asHtml: false);
	}

	/// <summary>Returns the field value in HTML format in order to render the field value directly on the page.</summary>
	/// <returns>A string that contains the value to HTML format.</returns>
	/// <param name="value"></param>
	public override string GetFieldValueAsHtml(object value)
	{
		return GetFieldValueAsTextOrHtml(value, asHtml: true);
	}
}
