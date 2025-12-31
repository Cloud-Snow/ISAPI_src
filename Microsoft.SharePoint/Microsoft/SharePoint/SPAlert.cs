using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Security.Permissions;
using System.Text;
using System.Xml;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents an alert, which generates periodic e-mail notifications sent to a user about the list, list item, document, or document library to which the alert applies. SPAlert provides information about the alert, such as which alert template is used, the alert frequency, and the UserID of the user who created the alert.  </summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPAlert
{
	private const string TAG_Property = "property";

	private const string ATTR_Name = "name";

	private const string ATTR_Value = "value";

	internal const string TAG_Miscellaneous = "miscellaneous";

	internal const int alertTypeBits = 255;

	internal const int alwaysNotifyBit = 1073741824;

	private SPAlertCollection m_Alerts;

	private object[,] m_arrAlertsData;

	private uint m_iRow;

	internal bool m_newAlert;

	private StringDictionary m_Properties;

	private SPPropertyBag m_PropertyBag;

	internal SPAlertCollection Alerts => m_Alerts;

	/// <summary>Gets or sets the title of the alert as displayed in the user interface. </summary>
	/// <returns>A string of up to 255 characters that contains the title.</returns>
	public string Title
	{
		get
		{
			string text = (string)m_arrAlertsData[11u, m_iRow];
			if (text == null || text.Length == 0)
			{
				text = DefaultTitle;
			}
			return text;
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			string text = value;
			if (value != null && value.Length > 256)
			{
				text = value.Substring(0, 256);
			}
			if (text == null || text.Length == 0)
			{
				text = DefaultTitle;
			}
			m_arrAlertsData[11u, m_iRow] = text;
		}
	}

	/// <summary>Gets or sets the string representing the alert template name.</summary>
	public string AlertTemplateName
	{
		get
		{
			return (string)m_arrAlertsData[13u, m_iRow];
		}
		internal set
		{
			m_arrAlertsData[13u, m_iRow] = value;
		}
	}

	/// <summary>Gets or sets the alert template of which the alert is an instance.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPAlertTemplate" /> object that represents the alert template. This property contains null if the alert is a custom alert without a defined template.</returns>
	public SPAlertTemplate AlertTemplate
	{
		get
		{
			string text = (string)m_arrAlertsData[13u, m_iRow];
			if (string.IsNullOrEmpty(text))
			{
				return null;
			}
			return new SPAlertTemplateCollection((SPWebService)m_Alerts.Web.Site.WebApplication.Parent)[text];
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			string text = ((value == null) ? string.Empty : value.Name);
			m_arrAlertsData[13u, m_iRow] = text;
		}
	}

	/// <summary>Gets or sets the syntax query in Collaborative Application Markup Language (CAML) for a filter to apply to the alert.</summary>
	/// <returns>A CAML string that contains the syntax query.</returns>
	public string Filter
	{
		get
		{
			return (string)m_arrAlertsData[14u, m_iRow];
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			m_arrAlertsData[14u, m_iRow] = value;
		}
	}

	/// <summary>Gets the properties of the alert.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Utilities.SPPropertyBag" /> object that represents the properties. </returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPPropertyBag Properties
	{
		get
		{
			if (m_PropertyBag == null || m_PropertyBag.Count == 0)
			{
				m_PropertyBag = new SPPropertyBag(GetProperties, UpdateProperties);
			}
			return m_PropertyBag;
		}
	}

	internal string RawProperties
	{
		get
		{
			return (string)m_arrAlertsData[16u, m_iRow];
		}
		set
		{
			m_PropertyBag = null;
			m_arrAlertsData[16u, m_iRow] = value;
		}
	}

	/// <summary>Gets or sets the GUID that identifies the alert. </summary>
	/// <returns>A string that contains the GUID.</returns>
	public Guid ID
	{
		get
		{
			if (m_newAlert && m_Alerts != null)
			{
				throw new SPException(SPResource.GetString("AlertsPropertyNotAvailableOnPendingAlert"));
			}
			return new Guid((byte[])m_arrAlertsData[0u, m_iRow]);
		}
		internal set
		{
			m_arrAlertsData[0u, m_iRow] = value.ToByteArray();
		}
	}

	/// <summary>Gets or sets the GUID of the list or document library to which the alert applies. </summary>
	/// <returns>A GUID that identifies the list or document library.</returns>
	public Guid ListID
	{
		get
		{
			if (AlertType != SPAlertType.List && AlertType != SPAlertType.Item)
			{
				throw new SPException(SPResource.GetString("AlertsListNotAvailable"));
			}
			return new Guid((byte[])m_arrAlertsData[1u, m_iRow]);
		}
		internal set
		{
			m_arrAlertsData[1u, m_iRow] = value.ToByteArray();
		}
	}

	/// <summary>Gets or sets the pre-filtering GUID for an externally matched alert.</summary>
	/// <returns>A System.Guid that represents the pre-filtering GUID.</returns>
	public Guid MatchId
	{
		get
		{
			if (AlertType != SPAlertType.Custom)
			{
				throw new SPException(SPResource.GetString("AlertsMatchIdNotAvailable"));
			}
			return new Guid((byte[])m_arrAlertsData[1u, m_iRow]);
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			if (AlertType != SPAlertType.Custom)
			{
				throw new SPException(SPResource.GetString("AlertsMatchIdNotAvailable"));
			}
			if (!m_newAlert)
			{
				throw new SPException(SPResource.GetString("AlertsPropertyCannotBeChanged"));
			}
			m_arrAlertsData[1u, m_iRow] = value.ToByteArray();
		}
	}

	/// <summary>Gets or sets the integer that identifies the list item or document to which an alert applies in the parent collection of list items. </summary>
	/// <returns>A 32-bit integer that identifies the list item.</returns>
	public int ItemID
	{
		get
		{
			if (AlertType == SPAlertType.Item)
			{
				return (int)m_arrAlertsData[2u, m_iRow];
			}
			throw new SPException(SPResource.GetString("AlertsNotItem"));
		}
		internal set
		{
			m_arrAlertsData[2u, m_iRow] = value;
		}
	}

	/// <summary>Gets the site-relative URL of the list to which the alert applies. </summary>
	/// <returns>A string that contains the URL.</returns>
	public string ListUrl
	{
		get
		{
			if (AlertType != SPAlertType.List && AlertType != SPAlertType.Item)
			{
				throw new SPException(SPResource.GetString("AlertsListNotAvailable"));
			}
			return (string)m_arrAlertsData[8u, m_iRow];
		}
	}

	/// <summary>Gets or sets the list or document library to which the alert applies. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the list or document library.</returns>
	public SPList List
	{
		get
		{
			if (AlertType != SPAlertType.List && AlertType != SPAlertType.Item)
			{
				throw new SPException(SPResource.GetString("AlertsListNotAvailable"));
			}
			Guid uniqueID = new Guid((byte[])m_arrAlertsData[1u, m_iRow]);
			return m_Alerts.Web.Lists[uniqueID];
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			if (!m_newAlert)
			{
				throw new SPException(SPResource.GetString("AlertsPropertyCannotBeChanged"));
			}
			try
			{
				if (AlertType != SPAlertType.List && AlertType != SPAlertType.Item)
				{
					throw new SPException(SPResource.GetString("AlertsListNotAvailable"));
				}
			}
			catch (NullReferenceException)
			{
				throw new SPException(SPResource.GetString("AlertsAlertTypeRequired"));
			}
			if (AlertType == SPAlertType.Item)
			{
				throw new SPException(SPResource.GetString("AlertsAlertListNotSettableOnItemAlerts"));
			}
			SetListFields(value);
		}
	}

	/// <summary>Gets or sets the list item or document to which the alert applies. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItem" /> object that represents the list item or document.</returns>
	public SPListItem Item
	{
		get
		{
			SPListItem result = null;
			if (AlertType == SPAlertType.Item)
			{
				result = List.GetItemById((int)m_arrAlertsData[2u, m_iRow]);
			}
			return result;
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			if (value == null)
			{
				throw new ArgumentException();
			}
			if (!m_newAlert)
			{
				throw new SPException(SPResource.GetString("AlertsPropertyCannotBeChanged"));
			}
			if (AlertType != SPAlertType.Item)
			{
				throw new SPException(SPResource.GetString("AlertsItemNotAvailable"));
			}
			m_arrAlertsData[2u, m_iRow] = value.ID;
			string text = null;
			if (value.ParentList != null && value.ParentList.BaseType == SPBaseType.DocumentLibrary && value["FileRef"] is string fullOrRelativeUrl)
			{
				text = m_Alerts.Web.GetServerRelativeUrlFromUrl(fullOrRelativeUrl);
			}
			SetListFields(value.ParentList);
			m_arrAlertsData[10u, m_iRow] = text;
		}
	}

	internal int AlertTypeAndScopeBits
	{
		get
		{
			object obj = m_arrAlertsData[12u, m_iRow];
			if (obj != null)
			{
				return (int)obj;
			}
			return 0;
		}
		set
		{
			m_arrAlertsData[12u, m_iRow] = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that causes daily and weekly alerts to always trigger, even if there is no matching event.</summary>
	/// <returns>Set the return value to true to cause the alert to always trigger; otherwise, false.</returns>
	public bool AlwaysNotify
	{
		get
		{
			object obj = m_arrAlertsData[12u, m_iRow];
			if (obj == null)
			{
				return false;
			}
			return 0 != (0x40000000 & (int)obj);
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			object obj = m_arrAlertsData[12u, m_iRow];
			int num = ((obj != null) ? ((int)obj) : 0);
			num &= -1073741825;
			if (value)
			{
				num |= 0x40000000;
			}
			m_arrAlertsData[12u, m_iRow] = num;
		}
	}

	public SPAlertDeliveryChannels DeliveryChannels
	{
		get
		{
			return (SPAlertDeliveryChannels)m_arrAlertsData[17u, m_iRow];
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			m_arrAlertsData[17u, m_iRow] = value;
		}
	}

	/// <summary>Gets or sets the type of object to which the alert applies, which can be a list or document library, a list item or document, or a custom object. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPAlertType" /> value that specifies the type of item to which the alert applies.</returns>
	public SPAlertType AlertType
	{
		get
		{
			object obj = m_arrAlertsData[12u, m_iRow];
			if (obj == null)
			{
				throw new SPException(SPResource.GetString("AlertsAlertTypeRequired"));
			}
			int num = (int)obj;
			return (SPAlertType)(num & 0xFF);
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			if (!m_newAlert)
			{
				throw new SPException(SPResource.GetString("AlertsPropertyCannotBeChanged"));
			}
			object obj = m_arrAlertsData[12u, m_iRow];
			int num = ((obj != null) ? ((int)obj) : 0);
			num &= -256;
			num |= (int)(value & (SPAlertType)255);
			m_arrAlertsData[12u, m_iRow] = num;
		}
	}

	/// <summary>Gets or sets the type of event to which the alert applies. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPEventType" /> value that specifies the types of events applicable to a list, document library, list item, or document.</returns>
	public SPEventType EventType
	{
		get
		{
			int num = (int)m_arrAlertsData[3u, m_iRow];
			if ((num & 0xFFF) == 4095)
			{
				return SPEventType.All;
			}
			return (SPEventType)(num & 0xFFF);
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			m_arrAlertsData[3u, m_iRow] = (int)value;
		}
	}

	/// <summary>Gets or sets the type of event to which the alert applies as a bitmask.</summary>
	/// <returns>An integer that specifies the bitmask.</returns>
	public int EventTypeBitmask
	{
		get
		{
			return (int)m_arrAlertsData[3u, m_iRow];
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			m_arrAlertsData[3u, m_iRow] = value;
		}
	}

	/// <summary>Gets or sets the time interval for sending the alert. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPAlertFrequency" /> value that specifies the time interval.</returns>
	public SPAlertFrequency AlertFrequency
	{
		get
		{
			return (SPAlertFrequency)m_arrAlertsData[4u, m_iRow];
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			m_arrAlertsData[4u, m_iRow] = (int)value;
		}
	}

	/// <summary>Gets or sets the date and time for sending the alert.</summary>
	/// <returns>A System.DateTime structure that specifies the date and time.</returns>
	public DateTime AlertTime
	{
		get
		{
			if (AlertFrequency == SPAlertFrequency.Immediate)
			{
				throw new SPException(SPResource.GetString("AlertsAlertTimeNotAvailable"));
			}
			object obj = m_arrAlertsData[5u, m_iRow];
			if (obj != null)
			{
				try
				{
					if (obj is string)
					{
						string text = obj.ToString();
						string text2 = text.Substring(0, 4);
						string text3 = text.Substring(4, 2);
						string text4 = text.Substring(6);
						return Convert.ToDateTime(text2 + "/" + text3 + "/" + text4, DateTimeFormatInfo.InvariantInfo);
					}
					return (DateTime)obj;
				}
				catch (Exception)
				{
					return DateTime.Now;
				}
			}
			return DateTime.Now;
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			if (AlertFrequency == SPAlertFrequency.Immediate)
			{
				throw new SPException(SPResource.GetString("AlertsAlertTimeNotAvailable"));
			}
			m_arrAlertsData[5u, m_iRow] = value;
		}
	}

	/// <summary>Gets or sets the status of the alert.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPAlertStatus" /> value that specifies the status, which can be On, Off, or Error.</returns>
	public SPAlertStatus Status
	{
		get
		{
			object obj = m_arrAlertsData[6u, m_iRow];
			if (obj != null)
			{
				return (SPAlertStatus)(byte)obj;
			}
			return SPAlertStatus.On;
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			m_arrAlertsData[6u, m_iRow] = (byte)value;
		}
	}

	/// <summary>Gets or sets a user object representing the user who created the alert.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the user. This property returns null if the alert is a system alert.</returns>
	public SPUser User
	{
		get
		{
			int num = (int)m_arrAlertsData[7u, m_iRow];
			if (num != 0)
			{
				return m_Alerts.Web.SiteUsers.GetByID(num);
			}
			return null;
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			m_arrAlertsData[7u, m_iRow] = value?.ID ?? 0;
		}
	}

	/// <summary>Gets or sets the ID of the user who created the alert.</summary>
	/// <returns>A 32-bit integer that identifies the user.</returns>
	public int UserId
	{
		get
		{
			return (int)m_arrAlertsData[7u, m_iRow];
		}
		internal set
		{
			m_arrAlertsData[7u, m_iRow] = value;
		}
	}

	/// <summary>Gets or sets the string in Collaborative Application Markup Language (CAML) that defines the event data to use to populate the e-mail recipient field in the alert.</summary>
	/// <returns>A CAML string that contains the event data for the e-mail recipient field; for example, &lt;FieldRef Name = "assignedto/New"&gt;, where /New is optional.</returns>
	public string DynamicRecipient
	{
		get
		{
			return Properties["DynamicRecipient"];
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			Properties["DynamicRecipient"] = value;
		}
	}

	internal string DefaultTitle
	{
		get
		{
			string text = (string)m_arrAlertsData[9u, m_iRow] + ": ";
			if (AlertType == SPAlertType.List)
			{
				text += SPResource.GetString("AlertsAllItems");
			}
			else if (AlertType == SPAlertType.Item)
			{
				string text2 = (string)m_arrAlertsData[10u, m_iRow];
				text = ((text2 == null) ? (text + SPResource.GetString("AlertItem") + " ID" + Convert.ToString((int)m_arrAlertsData[2u, m_iRow], CultureInfo.InvariantCulture)) : (text + text2));
			}
			return text;
		}
	}

	internal SPAlert(SPAlertCollection alerts, object[,] arrAlertsData, int iRow)
	{
		m_Alerts = alerts;
		m_newAlert = iRow == -1;
		if (m_newAlert)
		{
			uint num = 18u;
			m_arrAlertsData = new object[num, 1];
			m_iRow = 0u;
		}
		else
		{
			m_arrAlertsData = arrAlertsData;
			m_iRow = (uint)iRow;
		}
	}

	internal static string ToMiscXml(StringDictionary data)
	{
		StringBuilder stringBuilder = new StringBuilder();
		XmlTextWriter xmlTextWriter = new XmlTextWriter(new StringWriter(stringBuilder));
		xmlTextWriter.WriteStartElement("miscellaneous");
		IDictionaryEnumerator dictionaryEnumerator = (IDictionaryEnumerator)data.GetEnumerator();
		while (dictionaryEnumerator.MoveNext())
		{
			if (dictionaryEnumerator.Value != null)
			{
				xmlTextWriter.WriteStartElement("property");
				xmlTextWriter.WriteAttributeString("name", dictionaryEnumerator.Key.ToString());
				xmlTextWriter.WriteAttributeString("value", dictionaryEnumerator.Value.ToString());
				xmlTextWriter.WriteEndElement();
			}
		}
		xmlTextWriter.WriteEndElement();
		xmlTextWriter.Close();
		return stringBuilder.ToString();
	}

	internal static StringDictionary ParseMiscXml(string strContent)
	{
		StringDictionary stringDictionary = new StringDictionary();
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(strContent)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		foreach (XmlNode item in xmlDocument.DocumentElement)
		{
			if (item.Name == "property")
			{
				string value = item.Attributes["name"].Value;
				string value2 = item.Attributes["value"].Value;
				stringDictionary.Add(value, value2);
			}
		}
		return stringDictionary;
	}

	private StringDictionary GetProperties()
	{
		string text = (string)m_arrAlertsData[16u, m_iRow];
		if (text != null && text != string.Empty)
		{
			try
			{
				m_Properties = ParseMiscXml(text);
			}
			catch (XmlException)
			{
			}
		}
		if (m_Properties == null)
		{
			m_Properties = new StringDictionary();
		}
		return m_Properties;
	}

	private void UpdateProperties(StringDictionary data)
	{
		string rawProperties = null;
		if (data != null)
		{
			rawProperties = ToMiscXml(data);
		}
		RawProperties = rawProperties;
	}

	internal void SetListFields(SPList list)
	{
		m_arrAlertsData[1u, m_iRow] = list.ID.ToByteArray();
		m_arrAlertsData[9u, m_iRow] = list.Title;
		m_arrAlertsData[8u, m_iRow] = list.RootFolderUrl;
	}

	/// <summary>Updates the SharePoint database with changes made to the alert. </summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void Update()
	{
		Update(m_newAlert);
	}

	/// <summary>Updates the SharePoint database with changes made to the alert and optionally sends a confirmation e-mail message.</summary>
	/// <param name="bSendMail">true to send confirmation e-mail; otherwise, false.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void Update(bool bSendMail)
	{
		SPWeb web = m_Alerts.Web;
		SanityCheck(AlertFrequency, DeliveryChannels);
		m_Alerts.GetUser(out var bSiteAdmin, out var lUserId);
		lUserId = ((User != null) ? User.ID : 0);
		List<Tuple<IAlertUpdateHandler, string>> list = new List<Tuple<IAlertUpdateHandler, string>>();
		string text = null;
		string text2 = null;
		string item = null;
		Tuple<IAlertUpdateHandler, string> tuple = null;
		if (AlertTemplate != null)
		{
			try
			{
				string localizedXml = AlertTemplate.GetLocalizedXml(web.Language);
				XmlDocument xmlDocument = new XmlDocument();
				using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(localizedXml)))
				{
					xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
					xmlDocument.Load(xmlTextReader);
				}
				if (xmlDocument.SelectSingleNode("AlertTemplate/Properties/UpdateHandlerAssembly") != null)
				{
					text = xmlDocument.SelectSingleNode("AlertTemplate/Properties/UpdateHandlerAssembly").InnerText;
					text2 = xmlDocument.SelectSingleNode("AlertTemplate/Properties/UpdateHandlerClassName").InnerText;
					if (xmlDocument.SelectSingleNode("AlertTemplate/Properties/UpdateHandlerProperties") != null)
					{
						item = xmlDocument.SelectSingleNode("AlertTemplate/Properties/UpdateHandlerProperties").InnerText;
					}
					Assembly assembly = SPAssemblyLoader.Load(text);
					Type type = assembly.GetType(text2, throwOnError: true, ignoreCase: false);
					object obj = Activator.CreateInstance(type);
					tuple = Tuple.Create((IAlertUpdateHandler)obj, item);
					list.Add(tuple);
				}
			}
			catch (FileNotFoundException ex)
			{
				ULS.SendTraceTag(913586288u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Unexpected, "{0}", ex.Message);
			}
		}
		tuple = GetInbuiltUpdateHandler();
		if (tuple != null)
		{
			list.Add(tuple);
		}
		if (m_PropertyBag != null)
		{
			m_PropertyBag.Update();
		}
		try
		{
			foreach (Tuple<IAlertUpdateHandler, string> item2 in list)
			{
				if (item2 != null && item2.Item1 != null && !item2.Item1.PreUpdate(this, m_Alerts.Web, m_newAlert, item2.Item2))
				{
					return;
				}
			}
		}
		catch (FileNotFoundException)
		{
		}
		string bstrProperties = (string)m_arrAlertsData[16u, m_iRow];
		bool newAlert = m_newAlert;
		if (m_newAlert)
		{
			try
			{
				int uintKey = ((AlertType == SPAlertType.Item) ? ItemID : 0);
				Guid guidKey = Guid.Empty;
				if (AlertType == SPAlertType.List || AlertType == SPAlertType.Item)
				{
					guidKey = ListID;
				}
				else if (AlertType == SPAlertType.Custom)
				{
					guidKey = MatchId;
				}
				string bstrItemDocUrl = null;
				if (AlertType == SPAlertType.Item && List.BaseType == SPBaseType.DocumentLibrary)
				{
					bstrItemDocUrl = m_Alerts.Web.GetServerRelativeUrlFromUrl(Item["FileRef"].ToString());
				}
				Guid guid = m_Alerts.Add(Title, guidKey, (uint)uintKey, EventTypeBitmask, AlertFrequency, (AlertFrequency == SPAlertFrequency.Immediate) ? DateTime.Now : AlertTime, Status, User, bstrItemDocUrl, AlertTypeAndScopeBits, AlertTemplateName, Filter, bstrProperties, bSendMail, DeliveryChannels, Guid.Empty);
				m_arrAlertsData[0u, m_iRow] = guid.ToByteArray();
				m_newAlert = false;
			}
			catch (NullReferenceException)
			{
				throw new SPException(SPResource.GetString("AlertsPropertyNotSet"));
			}
			catch (ArgumentNullException)
			{
				throw new SPException(SPResource.GetString("AlertsPropertyNotSet"));
			}
		}
		else
		{
			int ulItemId = ((AlertType == SPAlertType.Item) ? ItemID : 0);
			int piFilterEncodeResult = 1;
			try
			{
				web.Request.ModifySubscription(web.Url, (AlertType == SPAlertType.Custom) ? null : List.InternalName, ID.ToString(), AlertType == SPAlertType.Item, (uint)ulItemId, EventTypeBitmask, (int)AlertFrequency, (AlertFrequency == SPAlertFrequency.Immediate) ? DateTime.Now : AlertTime, (int)Status, bSiteAdmin, Title, AlertTypeAndScopeBits, AlertTemplateName, Filter, bstrProperties, bSendMail, lUserId, (int)DeliveryChannels, out piFilterEncodeResult);
			}
			catch (SPException ex5)
			{
				if (ex5.ErrorCode != -2130575217)
				{
					throw;
				}
				SPAlertFilterEncodeResult encRes = (SPAlertFilterEncodeResult)piFilterEncodeResult;
				HandleFilterEncodingrror(encRes, Filter, throwException: true);
			}
		}
		ExecutePostUpdateHandlers(list, newAlert);
	}

	private bool ExecutePostUpdateHandlers(List<Tuple<IAlertUpdateHandler, string>> updateHandlers, bool newAlert)
	{
		try
		{
			foreach (Tuple<IAlertUpdateHandler, string> updateHandler in updateHandlers)
			{
				try
				{
					if (updateHandler != null && updateHandler.Item1 != null && !updateHandler.Item1.PostUpdate(this, m_Alerts.Web, m_newAlert, updateHandler.Item2) && newAlert)
					{
						m_Alerts.Delete(ID);
						return false;
					}
				}
				catch (SPAlertUpdateException ex)
				{
					ULS.SendTraceTag(1069976u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.High, "{0}", ex.Message);
					m_Alerts.Delete(ID);
					throw;
				}
			}
		}
		catch (FileNotFoundException ex2)
		{
			ULS.SendTraceTag(913586289u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Unexpected, "{0}", ex2.Message);
		}
		return true;
	}

	private Tuple<IAlertUpdateHandler, string> GetInbuiltUpdateHandler()
	{
		Tuple<IAlertUpdateHandler, string> result = null;
		if (AlertType != SPAlertType.Custom && List != null && List.HasExternalDataSource)
		{
			result = Tuple.Create<IAlertUpdateHandler, string>(new SPExternalListAlertUpdateHandler(), null);
		}
		return result;
	}

	internal static void SanityCheck(SPAlertFrequency alertFreq, SPAlertDeliveryChannels deliveryChannel)
	{
		if (alertFreq != SPAlertFrequency.Immediate && deliveryChannel == SPAlertDeliveryChannels.Sms)
		{
			throw new ArgumentException(SPResource.GetString("AlertsSmsOnlySupportImmediateAlert"));
		}
	}

	internal static void HandleFilterEncodingrror(SPAlertFilterEncodeResult encRes, string filter, bool throwException)
	{
		string output = "Cannot use filter {0}.";
		string strMessage = "";
		switch (encRes)
		{
		case SPAlertFilterEncodeResult.TooLongFilterError:
			output = "Cannot use filter {0}. The filter is too long.";
			strMessage = SPResource.GetString("AlertsTooLongFilterError");
			break;
		case SPAlertFilterEncodeResult.UnknownError:
			output = "Cannot use filter {0}. Unknown error while encoding the filter.";
			strMessage = SPResource.GetString("AlertsUnknownError");
			break;
		case SPAlertFilterEncodeResult.UnknownOperatorError:
			output = "Cannot use filter {0}. Unknown operator present in the filter.";
			strMessage = SPResource.GetString("AlertsUnknownOperatorError");
			break;
		case SPAlertFilterEncodeResult.TodayTokenOffsetDaysError:
			output = "Cannot use filter {0}. Today token with offset days is not supported by alerts filters.";
			strMessage = SPResource.GetString("AlertsTodayTokenOffsetDaysError");
			break;
		case SPAlertFilterEncodeResult.QueryTagMoreThanOnceError:
			output = "Cannot use filter {0}. Query tag occurs more than once.";
			strMessage = SPResource.GetString("AlertsQueryTagMoreThanOnceError");
			break;
		case SPAlertFilterEncodeResult.StringCompError:
			output = "Cannot use filter {0}. String comparison of type greater than or less than comparison is not supported.";
			strMessage = SPResource.GetString("AlertsStringCompError");
			break;
		}
		ULS.SendTraceTag(1442573u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Medium, output, filter);
		if (throwException)
		{
			throw new SPException(strMessage);
		}
	}
}
