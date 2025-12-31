using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Text.RegularExpressions;
using System.Web;
using System.Web.UI;
using System.Xml;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Mobile.WebControls;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint;

/// <summary>Represents a text field that can contain multiple lines. </summary>
[ClientCallableType(Name = "FieldMultiLineText", ServerTypeId = "{9AE17ECC-11A6-4433-8B51-7ECB865FFE05}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFieldMultiLineText : SPField
{
	private SPPreviewValueSize previewValueSize;

	private bool? isWikiLink;

	private Dictionary<string, object> m_fieldSchema;

	/// <summary>Gets the value type of the field when the field type has its own value type.</summary>
	/// <returns>A System.Type object that represents the value type.</returns>
	public override Type FieldValueType => typeof(string);

	/// <summary>Gets or sets the preview value size that is used for the field.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPPreviewValueSize" /> value that specifies the preview value size.</returns>
	public SPPreviewValueSize PreviewValueSize
	{
		get
		{
			return previewValueSize;
		}
		set
		{
			previewValueSize = value;
		}
	}

	/// <summary>Gets a preview value of field data for a design-time view of the field control in Display and Edit modes when there is no list item data that is associated with the field.</summary>
	/// <returns>An object that represents a preview value of field data.</returns>
	public override object PreviewValueTyped
	{
		get
		{
			StringBuilder stringBuilder = new StringBuilder();
			if (RichText)
			{
				stringBuilder.Append("<div class=\"ms-rtestate-field\">");
			}
			stringBuilder.AppendFormat(CultureInfo.CurrentUICulture, SPResource.GetString(CultureInfo.CurrentUICulture, "FieldPreviewValue"), new object[1] { base.Title });
			switch (PreviewValueSize)
			{
			case SPPreviewValueSize.Medium:
				stringBuilder.Append(" " + SPResource.GetString(CultureInfo.CurrentUICulture, "MultiLineFieldPreviewValueSentence"));
				break;
			case SPPreviewValueSize.Large:
				stringBuilder.Append(" " + SPResource.GetString(CultureInfo.CurrentUICulture, "MultiLineFieldPreviewValueParagraph"));
				break;
			case SPPreviewValueSize.ExtraLarge:
			{
				string text = SPResource.GetString(CultureInfo.CurrentUICulture, "MultiLineFieldPreviewValueParagraph");
				stringBuilder.Append(" " + text);
				if (RichText)
				{
					stringBuilder.Append("<br/><br/>");
				}
				else
				{
					stringBuilder.Append("\r\n\r\n");
				}
				stringBuilder.Append(text);
				break;
			}
			}
			if (RichText)
			{
				stringBuilder.Append("</div>");
			}
			return stringBuilder.ToString();
		}
	}

	/// <summary>Gets the field type control that is used to render the field.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.WebControls.BaseFieldControl" /> object that represents the control.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			BaseFieldControl baseFieldControl = ((!RichText) ? new NoteField() : new RichTextField());
			baseFieldControl.FieldName = base.InternalName;
			return baseFieldControl;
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
			if (GetType() == typeof(SPFieldMultiLineText) && (!RichText || RichTextMode == SPRichTextMode.Compatible || RichTextMode == SPRichTextMode.FullHtml))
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

	/// <summary>Gets a Boolean value that indicates whether wiki links, which appear in the form of double brackets ([[…]]), become translated to HTML links, which use the &lt;a&gt; tag.</summary>
	/// <returns>true if wiki links are translated to HTML links; otherwise, false.</returns>
	[ClientCallable]
	public virtual bool WikiLinking
	{
		[ClientCallableExceptionConstraint(FixedId = "ExternalDataSourcePresent", ErrorType = typeof(NotSupportedException), Condition = "The field has an external data source.")]
		get
		{
			if (isWikiLink.HasValue)
			{
				return isWikiLink.Value;
			}
			if (RichText)
			{
				string fieldAttributeValue = GetFieldAttributeValue("WikiLinking", 14);
				if (fieldAttributeValue == "TRUE" || fieldAttributeValue == "-1")
				{
					isWikiLink = true;
				}
				else
				{
					isWikiLink = false;
				}
			}
			else
			{
				isWikiLink = false;
			}
			return isWikiLink.Value;
		}
	}

	/// <summary>Gets or sets the maximum number of differences that Windows SharePoint Services allows between wiki page versions before it changes to a faster differencing algorithm to prevent slow page loading.</summary>
	/// <returns>A 32-bit integer that specifies the maximum number of differences between page versions.</returns>
	public int DifferencingLimit
	{
		get
		{
			string fieldAttributeValue = GetFieldAttributeValue("DifferencingLimit");
			if (fieldAttributeValue == null)
			{
				return 1500;
			}
			return Convert.ToInt32(fieldAttributeValue, CultureInfo.InvariantCulture);
		}
		set
		{
			if (value > 5000)
			{
				value = 1500;
			}
			SetFieldAttributeValue("DifferencingLimit", Convert.ToString(value, CultureInfo.InvariantCulture));
		}
	}

	/// <summary>Gets the mobile field type control that is used to render the field.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl" /> object that represents the control.</returns>
	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl FieldRenderingMobileControl => new Microsoft.SharePoint.MobileControls.SPMobileNoteField();

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.Mobile.WebControls.SPMobileBaseFieldControl FieldRenderingMobileWebControl => new Microsoft.SharePoint.Mobile.WebControls.SPMobileNoteField();

	/// <summary>Gets or sets the number of lines to display in the field. </summary>
	/// <returns>A 32-bit integer that represents the number of lines.</returns>
	[ClientCallableConstraint(FixedId = "NumberOfLinesMaxValue", Type = ClientCallableConstraintType.MaxValue, Value = 1000)]
	[ClientCallableConstraint(FixedId = "NumberOfLinesMinValue", Type = ClientCallableConstraintType.MinValue, Value = 1)]
	[ClientCallable]
	public int NumberOfLines
	{
		get
		{
			if (GetFieldIntValue("NumLines", out var outInt) && outInt > 0 && outInt < 1001)
			{
				return outInt;
			}
			return 6;
		}
		set
		{
			if (value < 1 || value > 1000)
			{
				throw new ArgumentOutOfRangeException();
			}
			SetFieldAttributeValue("NumLines", Convert.ToString(value));
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether hyperlinks can be used in the field. </summary>
	/// <returns>true if hyperlinks can be used; otherwise, false.</returns>
	[ClientCallable]
	public bool AllowHyperlink
	{
		get
		{
			return GetFieldBoolValue("AllowHyperlink");
		}
		set
		{
			SetFieldBoolValue("AllowHyperlink", value);
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether this text field is in restricted mode.</summary>
	/// <returns>true to specify that the field is in restricted mode; otherwise, false.</returns>
	[ClientCallable]
	public bool RestrictedMode
	{
		get
		{
			XmlAttributeCollection attributes = base.Node.Attributes;
			XmlNode namedItem = attributes.GetNamedItem("RestrictedMode");
			if (namedItem == null || namedItem.Value == "TRUE" || namedItem.Value == "-1")
			{
				return true;
			}
			return false;
		}
		set
		{
			SetFieldBoolValue("RestrictedMode", value);
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether rich text formatting can be used in the field. </summary>
	/// <returns>true if rich text formatting can be used; otherwise, false.</returns>
	[ClientCallable]
	public bool RichText
	{
		get
		{
			return GetFieldBoolValue("RichText", 10);
		}
		set
		{
			SetFieldBoolValue("RichText", value);
		}
	}

	/// <summary>Gets or sets the rich text mode for the field.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRichTextMode" /> value that specifies the rich text mode, which for multiline text fields can be set to Compatible, which is the default value, or to FullHtml.</returns>
	public virtual SPRichTextMode RichTextMode
	{
		get
		{
			return GetFieldAttributeValue("RichTextMode", 35) switch
			{
				"ThemeHtml" => SPRichTextMode.ThemeHtml, 
				"HtmlAsXml" => SPRichTextMode.HtmlAsXml, 
				"FullHtml" => SPRichTextMode.FullHtml, 
				_ => SPRichTextMode.Compatible, 
			};
		}
		set
		{
			if (value == SPRichTextMode.HtmlAsXml || value == SPRichTextMode.ThemeHtml)
			{
				throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentCulture, "HtmlAsXmlUnsupported"));
			}
			SetRichTextMode(value);
		}
	}

	public bool IsolateStyles
	{
		get
		{
			return GetFieldBoolValue("IsolateStyles");
		}
		set
		{
			SetFieldBoolValue("IsolateStyles", value);
		}
	}

	internal bool SupportsEmbedding
	{
		get
		{
			if (RichText)
			{
				return RichTextMode == SPRichTextMode.FullHtml;
			}
			return false;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to append changes to the existing text.</summary>
	/// <returns>true to append changes to the existing text; otherwise, false.</returns>
	[ClientCallable]
	public bool AppendOnly
	{
		get
		{
			return GetFieldBoolValue("AppendOnly", 8);
		}
		set
		{
			SetFieldBoolValue("AppendOnly", value);
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to allow unlimited field length in document libraries.</summary>
	/// <returns>true to allow the field unlimited length; otherwise, false.</returns>
	public bool UnlimitedLengthInDocumentLibrary
	{
		get
		{
			return GetFieldBoolValue("UnlimitedLengthInDocumentLibrary");
		}
		set
		{
			SetFieldBoolValue("UnlimitedLengthInDocumentLibrary", value);
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the multiline text field can be sorted. </summary>
	/// <returns>true if the field can be sorted; otherwise, false.</returns>
	public override bool Sortable => false;

	/// <summary>Gets a Boolean value that indicates whether the multiline text field can be filtered. </summary>
	/// <returns>true if the field can be filtered; otherwise, false.</returns>
	public override bool Filterable => false;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldMultiLineText" /> class based on the specified field collection and field name.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the field collection in which to create the multiline text field.</param>
	/// <param name="fieldName">A string that contains the name of the new field.</param>
	public SPFieldMultiLineText(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldMultiLineText" /> class based on the specified field collection, type name, and display name. Use this constructor to create a field that does not exist in the collection.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the field collection in which to create the multiline text field.</param>
	/// <param name="typeName">A string that specifies the name of the field type definition, for example, SPFieldType.Note.ToString()</param>
	/// <param name="displayName">A string that contains the display name of the new field.</param>
	public SPFieldMultiLineText(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
	}

	internal SPFieldMultiLineText(SPFieldCollection fields, int index)
		: base(fields, index)
	{
	}

	/// <summary>Returns the field value as plain text.</summary>
	/// <returns>A string that contains the value as plain text, for example, without HTML.</returns>
	/// <param name="value">An object that represents the value to convert.</param>
	public override string GetFieldValueAsText(object value)
	{
		if (value == null)
		{
			return string.Empty;
		}
		if (RichText)
		{
			return SPHttpUtility.ConvertSimpleHtmlToText(value.ToString(), -1);
		}
		return value.ToString();
	}

	/// <summary>Returns the field value in HTML format in order to render the value directly on the page.</summary>
	/// <returns>A string that contains the converted value object in HTML format.</returns>
	/// <param name="value"></param>
	public override string GetFieldValueAsHtml(object value)
	{
		return GetFieldValueAsHtml(value, null);
	}

	/// <summary>Returns the field value in HTML format in order to render the value directly on the page based on the specified object and list item.</summary>
	/// <returns>A string that contains the converted value object in HTML format.</returns>
	/// <param name="value"></param>
	/// <param name="item">An <see cref="T:Microsoft.SharePoint.SPListItem" /> object that represents the list item that contains the value.</param>
	public string GetFieldValueAsHtml(object value, SPListItem item)
	{
		using SPChunkedStringBuffer sPChunkedStringBuffer = new SPChunkedStringBuffer();
		GetFieldValueAsHtmlInternal(value, item, sPChunkedStringBuffer);
		return sPChunkedStringBuffer.ToString();
	}

	internal void GetFieldValueAsHtmlInternal(object value, SPListItem item, SPChunkedStringBuffer bufOutput)
	{
		if (value != null)
		{
			string text = ((!base.IsXLVWPRendering && !RichText) ? SPHttpUtility.HtmlEncode(value.ToString()) : value.ToString());
			if (WikiLinking)
			{
				ProcessWikiLinksInternal(text, item, bufOutput);
			}
			else
			{
				bufOutput.Append(text);
			}
		}
	}

	/// <summary>Returns the field value to render in Edit mode in Edit and New forms.</summary>
	/// <returns>A string that contains the field value to render in Edit mode.</returns>
	/// <param name="value">An object that represents the value object to convert.</param>
	public override string GetFieldValueForEdit(object value)
	{
		if (value == null)
		{
			return string.Empty;
		}
		if (WikiLinking && base.ParentList != null)
		{
			return SPUtility.ConvertHtmlLinkToWikiLink(value.ToString(), base.ParentList);
		}
		if (WikiLinking && SPContext.Current != null && SPContext.Current.List != null)
		{
			return SPUtility.ConvertHtmlLinkToWikiLink(value.ToString(), SPContext.Current.List);
		}
		if (RichText)
		{
			return GetFieldValueAsHtml(value);
		}
		return GetFieldValueAsText(value);
	}

	public override object GetFieldValueForClientRender(SPItem item, SPControlMode mode)
	{
		if (item == null || mode == SPControlMode.Invalid)
		{
			return string.Empty;
		}
		string text = null;
		switch (mode)
		{
		case SPControlMode.New:
			text = GetFieldValueForEdit(DefaultValueTyped);
			break;
		case SPControlMode.Edit:
			text = GetFieldValueForEdit(item[base.InternalName]);
			break;
		default:
		{
			string value = item[base.InternalName] as string;
			if (string.IsNullOrEmpty(value))
			{
				break;
			}
			try
			{
				BaseFieldControl fieldRenderingControl = FieldRenderingControl;
				if (fieldRenderingControl != null)
				{
					fieldRenderingControl.ControlMode = SPControlMode.Display;
					StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
					HtmlTextWriter writer = new HtmlTextWriter(stringWriter);
					fieldRenderingControl.RenderControl(writer);
					text = stringWriter.ToString();
				}
			}
			catch (Exception)
			{
			}
			break;
		}
		}
		if (!string.IsNullOrEmpty(text))
		{
			return text;
		}
		return string.Empty;
	}

	/// <summary>Converts the field value object into a validated, serialized string.</summary>
	/// <returns>A string that serializes the value object.</returns>
	/// <param name="value">An object that represents the value object to convert.</param>
	public override string GetValidatedString(object value)
	{
		if (value == null)
		{
			return string.Empty;
		}
		if (WikiLinking && base.ParentList != null)
		{
			uint value2 = (uint)(value.ToString().Length / 1024);
			SQM.SetDpIfMax(SQMDP.DATAID_WIKIPAGESIZE, value2);
			SQM.AddToAvgDp(SQMDP.DATAID_WIKIPAGESIZEAVG, value2);
			string text = value.ToString();
			if (RichText)
			{
				text = RichTextField.RemoveRteCursor(text);
			}
			return SPUtility.ConvertWikiLinkToHtmlLink(text, base.ParentList);
		}
		return value.ToString();
	}

	/// <summary>Processes wiki links at page-rendering time.</summary>
	/// <returns>The resulting processed string.</returns>
	/// <param name="input">A string that contains the input text.</param>
	/// <param name="item">An <see cref="T:Microsoft.SharePoint.SPListItem" /> object that represents the current list item.</param>
	public string ProcessWikiLinks(string input, SPListItem item)
	{
		using SPChunkedStringBuffer sPChunkedStringBuffer = new SPChunkedStringBuffer();
		ProcessWikiLinksInternal(input, item, sPChunkedStringBuffer);
		return sPChunkedStringBuffer.ToString();
	}

	internal void ProcessWikiLinksInternal(string input, SPListItem item, SPChunkedStringBuffer output)
	{
		if (item == null)
		{
			SPContext current = SPContext.Current;
			if (current == null)
			{
				output.Append(input);
				return;
			}
			item = current.ListItem;
		}
		if (item == null || item.IsNew)
		{
			output.Append(input);
			return;
		}
		SPWeb web = item.Web;
		string text = web.ServerRelativeUrl;
		if (text.EndsWith("/"))
		{
			text = text.Substring(0, text.Length - 1);
		}
		SPList parentList = item.ParentList;
		string value;
		bool flag;
		if (parentList != null)
		{
			value = parentList.RootFolder.ServerRelativeUrl;
			flag = SPBaseType.DocumentLibrary == parentList.BaseType || SPListTemplateType.DiscussionBoard == parentList.BaseTemplate;
		}
		else
		{
			value = null;
			flag = false;
		}
		string[] array = SPWikiUtility.RegexWikiLinkV4Split.Split(input);
		string[] array2 = array;
		foreach (string text2 in array2)
		{
			bool flag2 = false;
			bool flag3 = false;
			string text3 = null;
			string text4 = null;
			string str = null;
			string text5 = null;
			Match match = SPWikiUtility.RegexWikiLinkV4Match.Match(text2);
			if (match.Success)
			{
				text3 = match.Groups["url"].Value;
				string value2 = match.Groups["idData"].Value;
				text5 = value2;
				value2 = value2.Replace("&#58;", ":");
				int num = value2.IndexOf(':');
				if (num >= 0)
				{
					value2 = value2.Substring(num + 1);
				}
				num = value2.IndexOf(':');
				if (num >= 0)
				{
					text4 = value2.Substring(0, num);
					value2 = value2.Substring(num + 1);
				}
				num = value2.IndexOf('|');
				if (num >= 0)
				{
					value2.Substring(0, num);
					value2 = value2.Substring(num + 1);
				}
				str = web.Request.DecodeEntities(value2);
				string value3 = match.Groups["linkClass"].Value;
				flag3 = 0 == string.Compare(value3, "ms-missinglink", StringComparison.InvariantCultureIgnoreCase);
				if (!flag3)
				{
					str = match.Groups["display"].Value;
				}
				flag2 = true;
			}
			else
			{
				Match match2 = SPWikiUtility.RegexWikiLinkV3Match.Match(text2);
				if (match2.Success)
				{
					text3 = match2.Groups["url"].Value;
					str = match2.Groups["display"].Value;
					string value4 = match2.Groups["linkClass"].Value;
					flag3 = 0 == string.Compare(value4, "ms-missinglink", StringComparison.InvariantCultureIgnoreCase);
					flag2 = true;
				}
			}
			if (flag2)
			{
				string str2 = text3;
				text3 = HttpUtility.UrlDecode(text3);
				text3 = web.Request.DecodeEntities(text3);
				if (!flag3 && flag && !string.IsNullOrEmpty(value) && text3.StartsWith(value, StringComparison.InvariantCultureIgnoreCase))
				{
					output.Append(text2);
					continue;
				}
				StringBuilder stringBuilder = new StringBuilder();
				stringBuilder.Append(text);
				stringBuilder.Append("/" + SPUtility.GetLayoutsFolder(web) + "/WikiRedirect.aspx?");
				stringBuilder.Append("url");
				stringBuilder.Append('=');
				stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(text3));
				if (SPContext.Current != null && SPContext.Current.HttpRequestContext != null && SPContext.Current.HttpRequestContext.Request != null)
				{
					stringBuilder.Append("&Source=");
					stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(SPContext.Current.HttpRequestContext.Request.RawUrl));
				}
				else if (item.File != null)
				{
					stringBuilder.Append("&Source=");
					stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(item.File.ServerRelativeUrl));
				}
				if (!string.IsNullOrEmpty(text4))
				{
					stringBuilder.Append("&");
					stringBuilder.Append("keyword");
					stringBuilder.Append('=');
					stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(text4));
				}
				string urlToEncode = stringBuilder.ToString();
				urlToEncode = SPHttpUtility.UrlPathEncode(urlToEncode, allowHashParameter: false);
				stringBuilder = null;
				output.Append("<a");
				if (!string.IsNullOrEmpty(text5))
				{
					output.Append(" id=\"");
					output.Append(text5);
					output.Append("\"");
				}
				output.Append(" class=\"");
				output.Append(flag3 ? "ms-missinglink" : "ms-wikilink");
				output.Append("\"");
				if (SPContext.Current != null && SPContext.Current.IsPopUI)
				{
					output.Append(" href=\"");
					output.Append(SPHttpUtility.HtmlEncode(urlToEncode));
					output.Append("\">");
				}
				else
				{
					output.Append(" href=\"");
					output.Append(str2);
					output.Append("\" onclick=\"OpenPopUpPage('");
					output.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(urlToEncode));
					output.Append("'); return false;\">");
				}
				output.Append(str);
				output.Append("</a>");
			}
			else
			{
				output.Append(text2);
			}
		}
	}

	/// <summary>Sets the rich text mode of the multiline text field.</summary>
	/// <param name="mode">An <see cref="T:Microsoft.SharePoint.SPRichTextMode" /> value that specifies the rich text mode.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedMethod)]
	protected void SetRichTextMode(SPRichTextMode mode)
	{
		SetFieldAttributeValue("RichTextMode", mode switch
		{
			SPRichTextMode.ThemeHtml => "ThemeHtml", 
			SPRichTextMode.HtmlAsXml => "HtmlAsXml", 
			SPRichTextMode.FullHtml => "FullHtml", 
			_ => "Compatible", 
		});
	}

	internal override bool IsOperationSupported(SPDataCompOp op)
	{
		if (op != SPDataCompOp.BeginsWith && op != SPDataCompOp.Contains && op != SPDataCompOp.IsNull)
		{
			return op == SPDataCompOp.IsNotNull;
		}
		return true;
	}

	public override object ValidateAndParseValue(SPListItem item, string value)
	{
		CheckRequiredValue(value);
		if (!UnlimitedLengthInDocumentLibrary && SPUtility.InvalidLengthForDocumentLibrary(base.ParentList, value))
		{
			throw new SPFieldValidationException(SPResource.GetString(CultureInfo.CurrentUICulture, "InputLengthGreaterThanMaxLength", 255L));
		}
		if (RichText)
		{
			if (base.Required && SPUtility.IsEmptyRichText(value))
			{
				throw new SPFieldValidationException(SPResource.GetString(CultureInfo.CurrentUICulture, "MissingRequiredField"));
			}
			if (!string.IsNullOrEmpty(value) && SPContext.Current != null && SPContext.Current.Web != null)
			{
				SPStringCallback sPStringCallback = new SPStringCallback();
				SPContext.Current.Web.Request.GetSafeHtml(value, SupportsEmbedding, sPStringCallback);
				value = sPStringCallback.StringResult;
			}
		}
		return ParseValue(item, value);
	}

	public override Dictionary<string, object> GetJsonClientFormFieldSchema(SPControlMode mode)
	{
		if (m_fieldSchema == null)
		{
			m_fieldSchema = base.GetJsonClientFormFieldSchema(mode);
			m_fieldSchema["RichText"] = RichText;
			m_fieldSchema["AppendOnly"] = AppendOnly;
			m_fieldSchema["RichTextMode"] = RichTextMode;
			m_fieldSchema["NumberOfLines"] = NumberOfLines;
			m_fieldSchema["AllowHyperlink"] = AllowHyperlink;
			m_fieldSchema["RestrictedMode"] = RestrictedMode;
			m_fieldSchema["ScriptEditorAdderId"] = ScriptEditorWebPart.WebPartAdderId;
		}
		return m_fieldSchema;
	}
}
