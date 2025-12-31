using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the strings used to localize user profile properties, display names, and descriptions.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class LocalizedStringManager
{
	private const string xmlStartElement = "Loc";

	private const string xmlDisplayNameElement = "Item";

	private const string xmlLcidAttribute = "Lcid";

	private const string xmlTextAttribute = "Text";

	private readonly CoreProperty m_Property;

	internal Dictionary<int, string> m_htStrings;

	private bool m_IsChanged;

	private readonly int m_MaxLength;

	internal bool IsChanged
	{
		get
		{
			return m_IsChanged;
		}
		set
		{
			m_IsChanged = value;
		}
	}

	/// <summary>Gets or sets a localization string for the specified language.</summary>
	/// <returns>The localization string.</returns>
	/// <param name="lcid">A 32-bit integer that indicates the locale identifier for the language. 
	/// </param>
	public string this[int lcid]
	{
		get
		{
			if (m_htStrings.TryGetValue(lcid, out var value))
			{
				return value;
			}
			return null;
		}
		set
		{
			m_Property.AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
			string value2 = Microsoft.Office.Server.UserProfiles.Validation.SqlStringValidate("Localized String", value, m_MaxLength, fTrimRequired: true, fAllowEmpty: true, fIsURI: false);
			if (string.IsNullOrEmpty(value2))
			{
				m_IsChanged = true;
				m_Property.m_IsChanged = true;
				m_htStrings.Remove(lcid);
			}
			else if (!m_htStrings.ContainsKey(lcid) || !m_htStrings[lcid].Equals(value2, StringComparison.OrdinalIgnoreCase))
			{
				m_IsChanged = true;
				m_Property.m_IsChanged = true;
				m_htStrings[lcid] = value2;
			}
		}
	}

	/// <summary>Gets the locale identifier for the default language that is used for localization strings.</summary>
	/// <returns>A 32-bit integer that indicates the locale identifier for the language.</returns>
	public int DefaultLanguage => m_Property.m_UserProfileApplicationProxy.InstalledDefaultLanguage;

	/// <summary>Gets the number of strings contained in the <see cref="T:Microsoft.Office.Server.UserProfiles.LocalizedStringManager" /> object.</summary>
	/// <returns>A 32-bit integer that indicates the number of strings.</returns>
	public int Count => m_htStrings.Count;

	internal LocalizedStringManager(CoreProperty parent, int maxLength)
	{
		m_Property = parent;
		m_htStrings = new Dictionary<int, string>();
		m_MaxLength = maxLength;
	}

	internal void AddInternal(int lcid, string text)
	{
		if (m_htStrings.ContainsKey(lcid))
		{
			ULS.SendTraceTag(830025846u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Duplicate localized string found: PropertyName = {0}, LCID = {1}, OldText = {2}, NewText = {3}.", m_Property.Name, lcid.ToString(CultureInfo.InvariantCulture), m_htStrings[lcid], text);
		}
		m_htStrings[lcid] = text;
	}

	internal static Dictionary<int, string> DeserializeLocalizedStrings(string displayNameXml)
	{
		Dictionary<int, string> dictionary = new Dictionary<int, string>();
		if (string.IsNullOrEmpty(displayNameXml))
		{
			return dictionary;
		}
		using StringReader input = new StringReader(displayNameXml);
		using XmlTextReader xmlTextReader = new XmlTextReader(input);
		xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
		while (xmlTextReader.Read())
		{
			if (xmlTextReader.NodeType != XmlNodeType.Element || !(xmlTextReader.Name == "Item"))
			{
				continue;
			}
			try
			{
				string attribute = xmlTextReader.GetAttribute("Text");
				int key = Convert.ToInt32(xmlTextReader.GetAttribute("Lcid"), CultureInfo.InvariantCulture);
				if (dictionary.ContainsKey(key))
				{
					ULS.SendTraceTag(830025847u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "LocalizedStringManager: Display Name already contains this key (" + key.ToString(CultureInfo.InvariantCulture) + ")");
				}
				dictionary[key] = attribute;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(830025848u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "LocalizedStringManager: XML returned invalid data, ignored: {0}.", ex);
			}
		}
		return dictionary;
	}

	internal string SerializeLocalizedStrings()
	{
		return SerializeLocalizedStrings(m_htStrings);
	}

	internal static string SerializeLocalizedStrings(Dictionary<int, string> htStrings)
	{
		StringBuilder stringBuilder = new StringBuilder(checked(htStrings.Count * 256));
		using (StringWriter w = new StringWriter(stringBuilder, CultureInfo.InvariantCulture))
		{
			using XmlTextWriter xmlTextWriter = new XmlTextWriter(w);
			xmlTextWriter.Formatting = Formatting.None;
			xmlTextWriter.WriteStartDocument();
			xmlTextWriter.WriteStartElement("Loc");
			foreach (int key in htStrings.Keys)
			{
				SerializeOneLocalizedString(xmlTextWriter, htStrings, key);
			}
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteEndDocument();
		}
		return stringBuilder.ToString();
	}

	internal static void SerializeOneLocalizedString(XmlTextWriter xmlWriter, Dictionary<int, string> htStrings, int lcid)
	{
		string value = htStrings[lcid];
		if (!string.IsNullOrEmpty(value))
		{
			xmlWriter.WriteStartElement("Item");
			xmlWriter.WriteAttributeString("Lcid", lcid.ToString(CultureInfo.InvariantCulture));
			xmlWriter.WriteAttributeString("Text", value);
			xmlWriter.WriteEndElement();
		}
	}

	/// <summary>Clears all localization strings in the <see cref="T:Microsoft.Office.Server.UserProfiles.LocalizedStringManager" /> object except those in the default language.</summary>
	public void ClearAllButDefaultLanguage()
	{
		m_Property.AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
		m_IsChanged = true;
		m_Property.m_IsChanged = true;
		if (m_htStrings.TryGetValue(m_Property.DefaultLanguage, out var value))
		{
			m_htStrings.Clear();
			m_htStrings[m_Property.DefaultLanguage] = value;
		}
		else
		{
			m_htStrings.Clear();
		}
	}

	/// <summary>Returns a value indicating whether the <see cref="T:Microsoft.Office.Server.UserProfiles.LocalizedStringManager" /> object contains strings in the specified language.</summary>
	/// <returns>true if the <see cref="T:Microsoft.Office.Server.UserProfiles.LocalizedStringManager" /> contains strings in the specified language; otherwise, false.</returns>
	/// <param name="lcid">A 32-bit integer that indicates the locale identifier for the language. 
	/// </param>
	public bool ContainsKey(int lcid)
	{
		return m_htStrings.ContainsKey(lcid);
	}

	/// <summary>Returns the unique locale identifiers for strings contained in the <see cref="T:Microsoft.Office.Server.UserProfiles.LocalizedStringManager" /> object, removing any duplicates.</summary>
	/// <returns>A 32-bit integer array of locale identifiers.</returns>
	public int[] GetUniqueLcids()
	{
		List<int> list = new List<int>(m_htStrings.Keys);
		list.Sort();
		return list.ToArray();
	}
}
