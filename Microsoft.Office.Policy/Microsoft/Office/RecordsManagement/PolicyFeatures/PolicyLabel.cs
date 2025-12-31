using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Xml;
using Microsoft.Office.DocumentManagement;
using Microsoft.Office.RecordsManagement.InformationPolicy;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.RecordsManagement.PolicyFeatures;

/// <summary>Provides the policy ID for the <see cref="T:Microsoft.Office.RecordsManagement.PolicyFeatures.PolicyLabel" /> objects.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PolicyLabel : IPolicyFeature
{
	/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	public enum ConfigurationSegmentType
	{
		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		Literal,
		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		Metadata
	}

	/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	public enum FontStyle
	{
		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		Regular,
		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		Bold,
		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		Italic,
		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		Bold_Italic
	}

	/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	public enum Justification
	{
		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		Center,
		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		Right,
		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		Left
	}

	internal class ConfigurationSegment
	{
		public string content;

		public ConfigurationSegmentType type;
	}

	internal class Configuration
	{
		public ConfigurationSegment[] segments;

		public string fontName;

		public int fontSize;

		public FontStyle fontStyle;

		public Justification justification;

		public double width;

		public double height;

		public bool events;

		public bool forcelock;
	}

	private const string strXmlRootNode = "label";

	private const string strXmlPropertiesNode = "properties";

	private const string strXmlWidthNode = "width";

	private const string strXmlHeightNode = "height";

	private const string strXmlJustificationNode = "justification";

	private const string strXmlJustificationCenter = "center";

	private const string strXmlJustificationLeft = "left";

	private const string strXmlJustificationRight = "right";

	private const string strXmlFontStyleNode = "fontstyle";

	private const string strXmlFontStyleRegular = "regular";

	private const string strXmlFontStyleBold = "bold";

	private const string strXmlFontStyleItalic = "italic";

	private const string strXmlFontStyleBoldItalic = "bold italic";

	private const string strXmlFontNameNode = "font";

	private const string strXmlFontSizeNode = "fontsize";

	private const string strXmlLockNode = "lock";

	private const string strXmlEventNode = "event";

	private const string strXmlEventTypeAttr = "type";

	private const string strXmlEventTypeSave = "save";

	private const string strXmlEventTypePrint = "print";

	private const string strXmlSegmentNode = "segment";

	private const string strXmlSegmentTypeAttr = "type";

	private const string strXmlSegmentTypeMetadata = "metadata";

	private const string strXmlSegmentTypeLiteral = "literal";

	private const string strNamespace = "Microsoft.Office.RecordsManagement.PolicyFeatures";

	private const string strHandlerName = "Policy Label Generator";

	private const int defaultWidth = 3;

	private const int defaultHeight = 1;

	private const int defaultFontSize = 10;

	private const FontStyle defaultFontStyle = FontStyle.Regular;

	private const Justification defaultJustification = Justification.Center;

	private const string strFieldValueInternalName = "DLCPolicyLabelValue";

	private const string strFieldClientValueInternalName = "DLCPolicyLabelClientValue";

	private const string strFieldLockInternalName = "DLCPolicyLabelLock";

	internal const string s_guidLabelValueField = "{460AF194-A8C5-456F-861B-514EF371143B}";

	internal const string s_guidLabelClientValueField = "{CA3198F5-C843-41c7-B355-F4025E09CDF6}";

	internal const string s_guidLabelLockField = "{BAC6E4DF-78C0-4F47-9EA3-92678C4A319F}";

	private static Guid guidLabelValueField = new Guid("{460AF194-A8C5-456F-861B-514EF371143B}");

	private static Guid guidLabelClientValueField = new Guid("{CA3198F5-C843-41c7-B355-F4025E09CDF6}");

	private static Guid guidLabelLockField = new Guid("{BAC6E4DF-78C0-4F47-9EA3-92678C4A319F}");

	/// <summary>Gets the unique identifier of the policy.</summary>
	public static string PolicyId => "Microsoft.Office.RecordsManagement.PolicyFeatures.PolicyLabel";

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.PolicyFeatures.PolicyLabel" /> class.</summary>
	public PolicyLabel()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="feature"></param>
	public void OnGlobalCustomDataChange(PolicyFeature feature)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="policyItem"></param>
	/// <param name="ct"></param>
	public void OnCustomDataChange(PolicyItem policyItem, SPContentType ct)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="site"></param>
	/// <param name="policyItem"></param>
	/// <param name="listItem"></param>
	public bool ProcessListItem(SPSite site, PolicyItem policyItem, SPListItem listItem)
	{
		ValidateItemInternal(policyItem, listItem);
		return true;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="site"></param>
	/// <param name="listItem"></param>
	public bool ProcessListItemOnRemove(SPSite site, SPListItem listItem)
	{
		return false;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="ct"></param>
	public void Register(SPContentType ct)
	{
		Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(ct, "Policy Label Generator", typeof(LabelHandler), SPEventReceiverType.ItemAdded, 1000, SPEventReceiverSynchronization.Synchronous);
		Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(ct, "Policy Label Generator", typeof(LabelHandler), SPEventReceiverType.ItemUpdated, 1001, SPEventReceiverSynchronization.Synchronous);
		Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(ct, "Policy Label Generator", typeof(LabelHandler), SPEventReceiverType.ItemCheckedIn, 1002, SPEventReceiverSynchronization.Synchronous);
		Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(ct, "Policy Label Generator", typeof(LabelHandler), SPEventReceiverType.ItemUncheckedOut, 1003, SPEventReceiverSynchronization.Synchronous);
		Microsoft.Office.DocumentManagement.CommonUtility.EnsureSetupListField(ct, "$Resources:dlccore,LabelColumn_DisplayName;", "DLCPolicyLabelValue", guidLabelValueField, "$Resources:dlccore,LabelColumn_Description;", SPFieldType.Note, fRequired: false, fReadOnly: true, fSealed: true, fHidden: false, fClientHidden: false, "ShowInDisplayForm=\"TRUE\"");
		Microsoft.Office.DocumentManagement.CommonUtility.EnsureSetupListField(ct, Utility.GetResourceString(PolicyResourceManager.Ids.Label_ColumnName_Client), "DLCPolicyLabelClientValue", guidLabelClientValueField, Utility.GetResourceString(PolicyResourceManager.Ids.Label_ColumnDescription_Client), SPFieldType.Note, fRequired: false, fReadOnly: false, fSealed: false, fHidden: true, fClientHidden: false, "");
		Microsoft.Office.DocumentManagement.CommonUtility.EnsureSetupListField(ct, Utility.GetResourceString(PolicyResourceManager.Ids.Label_ColumnName_Lock), "DLCPolicyLabelLock", guidLabelLockField, Utility.GetResourceString(PolicyResourceManager.Ids.Label_ColumnDescription_Lock), SPFieldType.Text, fRequired: false, fReadOnly: false, fSealed: false, fHidden: true, fClientHidden: false, "");
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="ct"></param>
	public void UnRegister(SPContentType ct)
	{
		if (ct == null)
		{
			throw new ArgumentException();
		}
		Microsoft.Office.DocumentManagement.CommonUtility.RemoveEventHandler(ct, "Policy Label Generator", SPEventReceiverType.ItemAdded);
		Microsoft.Office.DocumentManagement.CommonUtility.RemoveEventHandler(ct, "Policy Label Generator", SPEventReceiverType.ItemUpdated);
		Microsoft.Office.DocumentManagement.CommonUtility.RemoveEventHandler(ct, "Policy Label Generator", SPEventReceiverType.ItemCheckedIn);
		Microsoft.Office.DocumentManagement.CommonUtility.RemoveEventHandler(ct, "Policy Label Generator", SPEventReceiverType.ItemUncheckedOut);
	}

	internal static Configuration GetDefaultConfiguration()
	{
		Configuration configuration = new Configuration();
		configuration.segments = null;
		configuration.fontName = null;
		configuration.fontSize = 10;
		configuration.fontStyle = FontStyle.Regular;
		configuration.justification = Justification.Center;
		configuration.width = 3.0;
		configuration.height = 1.0;
		configuration.events = false;
		configuration.forcelock = false;
		return configuration;
	}

	internal static Configuration ConfigurationFromPolicy(string strPolicy)
	{
		Configuration defaultConfiguration = GetDefaultConfiguration();
		XmlDocument xmlDocument = new XmlDocument();
		xmlDocument.PreserveWhitespace = true;
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(strPolicy)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		XmlNode xmlNode = xmlDocument.SelectSingleNode("label/properties");
		if (xmlNode != null)
		{
			XmlNode xmlNode2 = xmlNode.SelectSingleNode("width");
			if (xmlNode2 != null)
			{
				defaultConfiguration.width = double.Parse(xmlNode2.InnerXml, CultureInfo.InvariantCulture);
			}
			xmlNode2 = xmlNode.SelectSingleNode("height");
			if (xmlNode2 != null)
			{
				defaultConfiguration.height = double.Parse(xmlNode2.InnerXml, CultureInfo.InvariantCulture);
			}
			xmlNode2 = xmlNode.SelectSingleNode("justification");
			if (xmlNode2 != null && FJustificationFromString(xmlNode2.InnerXml, out var justification))
			{
				defaultConfiguration.justification = justification;
			}
			xmlNode2 = xmlNode.SelectSingleNode("fontstyle");
			if (xmlNode2 != null && FFontStyleFromString(xmlNode2.InnerXml, out var fontStyle))
			{
				defaultConfiguration.fontStyle = fontStyle;
			}
			xmlNode2 = xmlNode.SelectSingleNode("font");
			if (xmlNode2 != null)
			{
				defaultConfiguration.fontName = xmlNode2.InnerXml;
			}
			xmlNode2 = xmlNode.SelectSingleNode("fontsize");
			if (xmlNode2 != null)
			{
				defaultConfiguration.fontSize = int.Parse(xmlNode2.InnerXml, CultureInfo.InvariantCulture);
			}
			xmlNode2 = xmlNode.SelectSingleNode("lock");
			if (xmlNode2 != null)
			{
				defaultConfiguration.forcelock = true;
			}
		}
		XmlNode xmlNode3 = xmlDocument.SelectSingleNode("label/event");
		if (xmlNode3 != null)
		{
			defaultConfiguration.events = true;
		}
		XmlNodeList xmlNodeList = xmlDocument.SelectNodes("label/segment");
		if (xmlNodeList != null && xmlNodeList.Count > 0)
		{
			string text = null;
			defaultConfiguration.segments = new ConfigurationSegment[xmlNodeList.Count];
			for (int i = 0; i < xmlNodeList.Count; i++)
			{
				defaultConfiguration.segments[i] = new ConfigurationSegment();
				text = ((xmlNodeList[i].Attributes != null && xmlNodeList[i].Attributes["type"] != null) ? xmlNodeList[i].Attributes["type"].Value : null);
				defaultConfiguration.segments[i].content = xmlNodeList[i].InnerXml;
				defaultConfiguration.segments[i].type = ((text == "metadata") ? ConfigurationSegmentType.Metadata : ConfigurationSegmentType.Literal);
			}
		}
		return defaultConfiguration;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="strJustification"></param>
	/// <param name="justification"></param>
	public static bool FJustificationFromString(string strJustification, out Justification justification)
	{
		bool result = false;
		justification = Justification.Center;
		if (string.IsNullOrEmpty(strJustification))
		{
			return false;
		}
		switch (strJustification.ToLower(CultureInfo.InvariantCulture))
		{
		case "center":
			justification = Justification.Center;
			result = true;
			break;
		case "left":
			justification = Justification.Left;
			result = true;
			break;
		case "right":
			justification = Justification.Right;
			result = true;
			break;
		}
		return result;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="strFontStyle"></param>
	/// <param name="fontStyle"></param>
	public static bool FFontStyleFromString(string strFontStyle, out FontStyle fontStyle)
	{
		bool result = false;
		fontStyle = FontStyle.Regular;
		if (string.IsNullOrEmpty(strFontStyle))
		{
			return false;
		}
		switch (strFontStyle.ToLower(CultureInfo.InvariantCulture))
		{
		case "regular":
			fontStyle = FontStyle.Regular;
			result = true;
			break;
		case "bold":
			fontStyle = FontStyle.Bold;
			result = true;
			break;
		case "italic":
			fontStyle = FontStyle.Italic;
			result = true;
			break;
		case "bold italic":
			fontStyle = FontStyle.Bold_Italic;
			result = true;
			break;
		}
		return result;
	}

	internal static string PolicyFromConfiguration(Configuration config)
	{
		XmlDocument xmlDocument = new XmlDocument();
		xmlDocument.PreserveWhitespace = true;
		XmlNode xmlNode = xmlDocument.CreateNode(XmlNodeType.Element, "label", "");
		xmlDocument.AppendChild(xmlNode);
		if (config.width != 3.0 || config.height != 1.0 || config.justification != Justification.Center || config.fontStyle != FontStyle.Regular || config.fontName != null || config.fontSize != 10 || config.forcelock)
		{
			XmlNode xmlNode2 = xmlDocument.CreateNode(XmlNodeType.Element, "properties", "");
			if (config.width != 3.0)
			{
				XmlNode xmlNode3 = xmlDocument.CreateNode(XmlNodeType.Element, "width", "");
				xmlNode3.InnerXml = config.width.ToString(CultureInfo.InvariantCulture);
				xmlNode2.AppendChild(xmlNode3);
			}
			if (config.height != 1.0)
			{
				XmlNode xmlNode4 = xmlDocument.CreateNode(XmlNodeType.Element, "height", "");
				xmlNode4.InnerXml = config.height.ToString(CultureInfo.InvariantCulture);
				xmlNode2.AppendChild(xmlNode4);
			}
			if (config.justification != Justification.Center)
			{
				XmlNode xmlNode5 = xmlDocument.CreateNode(XmlNodeType.Element, "justification", "");
				xmlNode5.InnerXml = config.justification.ToString();
				xmlNode2.AppendChild(xmlNode5);
			}
			if (config.fontStyle != FontStyle.Regular)
			{
				XmlNode xmlNode6 = xmlDocument.CreateNode(XmlNodeType.Element, "fontstyle", "");
				xmlNode6.InnerXml = config.fontStyle.ToString().Replace("_", " ");
				xmlNode2.AppendChild(xmlNode6);
			}
			if (config.fontName != null)
			{
				XmlNode xmlNode7 = xmlDocument.CreateNode(XmlNodeType.Element, "font", "");
				xmlNode7.InnerXml = config.fontName.ToString();
				xmlNode2.AppendChild(xmlNode7);
			}
			if (config.fontSize != 10)
			{
				XmlNode xmlNode8 = xmlDocument.CreateNode(XmlNodeType.Element, "fontsize", "");
				xmlNode8.InnerXml = config.fontSize.ToString(CultureInfo.InvariantCulture);
				xmlNode2.AppendChild(xmlNode8);
			}
			if (config.forcelock)
			{
				XmlNode xmlNode9 = xmlDocument.CreateNode(XmlNodeType.Element, "lock", "");
				xmlNode9.InnerXml = config.forcelock.ToString();
				xmlNode2.AppendChild(xmlNode9);
			}
			xmlNode.AppendChild(xmlNode2);
		}
		if (config.events)
		{
			XmlNode xmlNode10 = xmlDocument.CreateNode(XmlNodeType.Element, "event", "");
			XmlAttribute xmlAttribute = xmlDocument.CreateAttribute("type");
			xmlAttribute.Value = "save";
			xmlNode10.Attributes.Append(xmlAttribute);
			xmlNode.AppendChild(xmlNode10);
			xmlNode10 = xmlDocument.CreateNode(XmlNodeType.Element, "event", "");
			xmlAttribute = xmlDocument.CreateAttribute("type");
			xmlAttribute.Value = "print";
			xmlNode10.Attributes.Append(xmlAttribute);
			xmlNode.AppendChild(xmlNode10);
		}
		if (config.segments != null)
		{
			for (int i = 0; i < config.segments.Length; i++)
			{
				XmlNode xmlNode11 = xmlDocument.CreateNode(XmlNodeType.Element, "segment", "");
				XmlAttribute xmlAttribute2 = xmlDocument.CreateAttribute("type");
				xmlAttribute2.Value = ((config.segments[i].type == ConfigurationSegmentType.Metadata) ? "metadata" : "literal");
				xmlNode11.Attributes.Append(xmlAttribute2);
				xmlNode.AppendChild(xmlNode11);
				xmlNode11.InnerXml = config.segments[i].content;
				xmlNode.AppendChild(xmlNode11);
			}
		}
		return xmlDocument.InnerXml;
	}

	internal static string GetLabelValue(SPListItem spListItem)
	{
		string text = null;
		try
		{
			return (string)spListItem[guidLabelValueField];
		}
		catch (ArgumentException)
		{
			return null;
		}
	}

	internal static void SetLabelValue(SPListItem spListItem, string labelString)
	{
		spListItem[guidLabelValueField] = labelString;
		spListItem.SystemUpdate(incrementListItemVersion: false);
		ULS.SendTraceTag(4035486u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Successfully generated label for item {0} on web {1}.", spListItem.Url, spListItem.Web.Url);
	}

	internal static bool GetLabelLockValue(SPListItem spListItem)
	{
		try
		{
			return bool.Parse((string)spListItem[guidLabelLockField]);
		}
		catch (ArgumentException)
		{
			return false;
		}
	}

	internal static string GenerateLabelValueString(SPListItem item, string strPolicy)
	{
		if (item == null)
		{
			throw new ArgumentException();
		}
		ULS.SendTraceTag(4208093u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Generating label for item {0}, policy {1}.", item.Url, strPolicy);
		StringBuilder stringBuilder = new StringBuilder();
		if (!string.IsNullOrEmpty(strPolicy))
		{
			Configuration configuration = ConfigurationFromPolicy(strPolicy);
			if (configuration.segments != null)
			{
				int num = 0;
				for (int i = 0; i < configuration.segments.Length; i++)
				{
					if (configuration.segments[i].type == ConfigurationSegmentType.Metadata)
					{
						string value = null;
						string text = null;
						try
						{
							text = HttpUtility.HtmlDecode(configuration.segments[i].content);
							SPFieldCollection fields = item.ParentList.Fields;
							SPFieldCollection sPFieldCollection = ((item.ContentType != null) ? item.ContentType.Fields : null);
							SPField sPField = null;
							try
							{
								sPField = fields.GetFieldByInternalName(text);
							}
							catch
							{
							}
							if (sPField == null)
							{
								try
								{
									sPField = sPFieldCollection.GetFieldByInternalName(text);
								}
								catch
								{
								}
							}
							if (sPField == null)
							{
								sPField = fields[text];
							}
							text = sPField.Title;
							Guid id = sPField.Id;
							object obj3 = item[id];
							if (sPField is SPFieldDateTime && obj3 is DateTime)
							{
								DateTime dateTime = DateTime.SpecifyKind((DateTime)obj3, DateTimeKind.Local);
								value = SPUtility.FormatDate(item.Web, dateTime.ToUniversalTime(), SPDateFormat.DateOnly);
							}
							if (string.IsNullOrEmpty(value))
							{
								value = sPField.GetFieldValueAsText(obj3);
							}
						}
						catch
						{
						}
						if (string.IsNullOrEmpty(value))
						{
							stringBuilder.Append("{");
							stringBuilder.Append(text);
							stringBuilder.Append("}");
						}
						else
						{
							stringBuilder.Append(value);
						}
					}
					else
					{
						num = stringBuilder.Length;
						stringBuilder.Append(HttpUtility.HtmlDecode(configuration.segments[i].content));
						stringBuilder.Replace("\\n", "\n", num, stringBuilder.Length - num);
						stringBuilder.Replace("\\t", "    ", num, stringBuilder.Length - num);
					}
				}
			}
		}
		return stringBuilder.ToString();
	}

	internal static void ValidateItemInternal(PolicyItem policyLabels, SPListItem item)
	{
		if (item == null)
		{
			return;
		}
		string labelValue = GetLabelValue(item);
		if (!GetLabelLockValue(item))
		{
			string text = GenerateLabelValueString(item, policyLabels.CustomData);
			if (labelValue != text)
			{
				SetLabelValue(item, text);
			}
		}
	}
}
