using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Xml;
using System.Xml.Schema;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.SPOnlineProvisioning;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class SPSiteSubscriptionPropertyCollection : SPSiteSubscriptionSettingsObject, IEnumerable<KeyValuePair<string, object>>, IEnumerable
{
	private Guid m_typeId;

	private Dictionary<string, object> m_Entries;

	private string m_UserAccountDirectoryPathLoaded;

	internal Dictionary<string, object> Entries
	{
		get
		{
			return m_Entries;
		}
		set
		{
			m_Entries = value;
		}
	}

	internal static SPSiteSubscriptionPropertyCollection CreateNew(SPSubscriptionSettingsServiceApplicationProxy applicationProxy, Guid siteSubscriptionId, Guid typeId)
	{
		return new SPSiteSubscriptionPropertyCollection(applicationProxy, siteSubscriptionId, typeId);
	}

	internal static SPSiteSubscriptionPropertyCollection CreateExisting(SPSubscriptionSettingsServiceApplicationProxy applicationProxy, Guid siteSubscriptionId, Guid typeId, Guid id, long version, string xml)
	{
		SPSiteSubscriptionPropertyCollection sPSiteSubscriptionPropertyCollection = new SPSiteSubscriptionPropertyCollection(applicationProxy, siteSubscriptionId, typeId, id, version);
		sPSiteSubscriptionPropertyCollection.Deserialize(xml);
		return sPSiteSubscriptionPropertyCollection;
	}

	internal static SPSiteSubscriptionPropertyCollection CreateNewOrExistingWithTenantStore(SPSubscriptionSettingsServiceApplicationProxy applicationProxy, Guid siteSubscriptionId, Guid typeId)
	{
		SPSiteSubscriptionPropertyCollection sPSiteSubscriptionPropertyCollection = new SPSiteSubscriptionPropertyCollection(applicationProxy, siteSubscriptionId, typeId);
		if (!sPSiteSubscriptionPropertyCollection.UseTenantStore)
		{
			throw new InvalidOperationException("SPSiteSubscriptionPropertyCollection: CreateNewOrExistingWithTenantStore called without TenantStore being setup properly for SiteSubscription '" + siteSubscriptionId.ToString() + "'");
		}
		string propertyNameFromPropertySetIdTypeIdVersion = SPTenantStore.GetPropertyNameFromPropertySetIdTypeIdVersion(SPTenantStore.DefaultPropertySetId, typeId, SPTenantStore.DefaultVersion);
		ULS.SendTraceTag(4747275u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPSiteSubscriptionPropertyCollection: CreateNewOrExistingWithTenantStore: Calling TenantStore to get property '{0}' for Tenant '{1}'...", propertyNameFromPropertySetIdTypeIdVersion, siteSubscriptionId);
		string text = string.Empty;
		using (SPTenantStore sPTenantStore = SPTenantStore.LoadFromSiteSubscriptionId(siteSubscriptionId))
		{
			text = sPTenantStore.GetProperty(propertyNameFromPropertySetIdTypeIdVersion);
		}
		ULS.SendTraceTag(4747276u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSiteSubscriptionPropertyCollection: CreateNewOrExistingWithTenantStore: Got value for property '{0}' for Tenant '{1}': '{2}'. Ready to deserialize...", propertyNameFromPropertySetIdTypeIdVersion, siteSubscriptionId, text);
		if (!string.IsNullOrEmpty(text))
		{
			sPSiteSubscriptionPropertyCollection.Deserialize(text);
		}
		return sPSiteSubscriptionPropertyCollection;
	}

	private SPSiteSubscriptionPropertyCollection(SPSubscriptionSettingsServiceApplicationProxy applicationProxy, Guid siteSubscriptionId, Guid typeId)
		: base(applicationProxy, siteSubscriptionId)
	{
		if (Guid.Empty == siteSubscriptionId)
		{
			throw new ArgumentOutOfRangeException("siteSubscriptionId");
		}
		if (Guid.Empty == typeId)
		{
			throw new ArgumentOutOfRangeException("typeId");
		}
		m_typeId = typeId;
		m_Entries = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
	}

	private SPSiteSubscriptionPropertyCollection(SPSubscriptionSettingsServiceApplicationProxy applicationProxy, Guid siteSubscriptionId, Guid typeId, Guid id, long version)
		: base(applicationProxy, siteSubscriptionId, id, version)
	{
		if (Guid.Empty == siteSubscriptionId)
		{
			throw new ArgumentOutOfRangeException("siteSubscriptionId");
		}
		if (Guid.Empty == typeId)
		{
			throw new ArgumentOutOfRangeException("typeId");
		}
		m_typeId = typeId;
	}

	public void Add(string key, string value)
	{
		ValidateValue(value);
		m_Entries.Add(key, value);
	}

	public void Add(string key, int value)
	{
		m_Entries.Add(key, value);
	}

	public void Add(string key, long value)
	{
		m_Entries.Add(key, value);
	}

	public void Add(string key, bool value)
	{
		m_Entries.Add(key, value);
	}

	public void Add(string key, Guid value)
	{
		m_Entries.Add(key, value);
	}

	public void Add(string key, DateTime value)
	{
		m_Entries.Add(key, value);
	}

	public bool Remove(string key)
	{
		object obj = null;
		if (m_Entries.ContainsKey(key))
		{
			obj = m_Entries[key];
		}
		ULS.SendTraceTag(8763468u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPSiteSubscriptionPropertyCollection_Remove: detected Subscription Settings Property Removal: key [" + key + "], value [" + ((obj == null) ? "<null>" : obj.ToString()) + "], Subscription GUID [" + base.SiteSubscriptionId.ToString() + "].");
		return m_Entries.Remove(key);
	}

	public bool ContainsKey(string key)
	{
		return m_Entries.ContainsKey(key);
	}

	public void SetValue(string key, string value)
	{
		ValidateValue(value);
		m_Entries[key] = value;
	}

	public void SetValue(string key, int value)
	{
		m_Entries[key] = value;
	}

	public void SetValue(string key, long value)
	{
		m_Entries[key] = value;
	}

	public void SetValue(string key, bool value)
	{
		m_Entries[key] = value;
	}

	public void SetValue(string key, Guid value)
	{
		m_Entries[key] = value;
	}

	public void SetValue(string key, DateTime value)
	{
		m_Entries[key] = value;
	}

	IEnumerator<KeyValuePair<string, object>> IEnumerable<KeyValuePair<string, object>>.GetEnumerator()
	{
		return m_Entries.GetEnumerator();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	IEnumerator IEnumerable.GetEnumerator()
	{
		return m_Entries.GetEnumerator();
	}

	protected override string Serialize()
	{
		return XmlFromProperties(m_Entries);
	}

	protected override void Deserialize(string xmlData)
	{
		m_Entries = PropertiesFromXml(xmlData);
		if (SPSiteSubscriptionSettingsObjectType.AdminProperties == m_typeId && SPWebService.ContentService != null && SPWebService.ContentService.UserAccountDirectoryPathIsImmutable)
		{
			object value = null;
			if (m_Entries.TryGetValue("UserAccountDirectoryPath", out value))
			{
				m_UserAccountDirectoryPathLoaded = (string)value;
			}
		}
	}

	protected override void StoreObject(string xmlData)
	{
		if (base.UseTenantStore)
		{
			using (SPTenantStore sPTenantStore = SPTenantStore.LoadFromSiteSubscriptionId(base.SiteSubscriptionId))
			{
				if (!string.IsNullOrEmpty(m_UserAccountDirectoryPathLoaded))
				{
					object value = null;
					if (m_Entries.TryGetValue("UserAccountDirectoryPath", out value))
					{
						string text = (string)value;
						if (text != m_UserAccountDirectoryPathLoaded)
						{
							bool flag = true;
							try
							{
								if (string.Compare(text, m_UserAccountDirectoryPathLoaded, StringComparison.OrdinalIgnoreCase) != 0)
								{
									string text2 = SPTenantHelper.ParseFirstOUFromADOU(text);
									string text3 = SPTenantHelper.ParseFirstOUFromADOU(m_UserAccountDirectoryPathLoaded);
									if (!string.IsNullOrEmpty(text2) && !string.IsNullOrEmpty(text3) && string.Compare(text2, text3, StringComparison.OrdinalIgnoreCase) == 0)
									{
										ULS.SendTraceTag(6824965u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPSiteSubscriptionPropertyCollection_StoreObject: Detected TenantIdentityMove (FirstOU does not change): Allowing ADOU change from [" + m_UserAccountDirectoryPathLoaded + "] to [" + text + "]");
										flag = false;
									}
									else
									{
										ULS.SendTraceTag(6824966u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPSiteSubscriptionPropertyCollection_StoreObject: Detected TenantTakeOver (FirstOU also changed): Disallowing ADOU change from [" + m_UserAccountDirectoryPathLoaded + "] to [" + text + "]");
										flag = true;
									}
								}
							}
							catch (Exception ex)
							{
								ULS.SendTraceTag(6824967u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPSiteSubscriptionPropertyCollection_StoreObject: Exception in parsing FirstOU for Tenant: " + ex.ToString());
								flag = true;
							}
							if (flag)
							{
								throw new SPException("The value of UserAccountDirectoryPath cannot be changed.");
							}
						}
					}
				}
				string propertyNameFromPropertySetIdTypeIdVersion = SPTenantStore.GetPropertyNameFromPropertySetIdTypeIdVersion(SPTenantStore.DefaultPropertySetId, m_typeId, SPTenantStore.DefaultVersion);
				sPTenantStore.AddOrUpdateProperty(propertyNameFromPropertySetIdTypeIdVersion, xmlData);
				if (!base.BypassSubscriptionSettingsServiceOnWrite)
				{
					SPSubscriptionSettingsPropertySetResult subscriptionPropertySet = base.ApplicationProxy.GetSubscriptionPropertySet(base.SiteSubscriptionId, m_typeId);
					if (subscriptionPropertySet != null && subscriptionPropertySet.Exists)
					{
						base.ApplicationProxy.SetPropertySet(new SPSubscriptionSettingsPropertySet(subscriptionPropertySet.PropertySetId, m_typeId, subscriptionPropertySet.Version, xmlData));
					}
					else
					{
						base.ApplicationProxy.SetSubscriptionPropertySet(base.SiteSubscriptionId, new SPSubscriptionSettingsPropertySet(Guid.Empty, m_typeId, base.Version, xmlData));
					}
				}
				return;
			}
		}
		SPSubscriptionSettingsPropertySetInfo sPSubscriptionSettingsPropertySetInfo = null;
		if (Guid.Empty == base.Id)
		{
			sPSubscriptionSettingsPropertySetInfo = base.ApplicationProxy.SetSubscriptionPropertySet(base.SiteSubscriptionId, new SPSubscriptionSettingsPropertySet(base.Id, m_typeId, base.Version, xmlData));
			base.Id = sPSubscriptionSettingsPropertySetInfo.PropertySetId;
		}
		else
		{
			if (!string.IsNullOrEmpty(m_UserAccountDirectoryPathLoaded))
			{
				object value2 = null;
				if (m_Entries.TryGetValue("UserAccountDirectoryPath", out value2))
				{
					string text4 = (string)value2;
					if (text4 != m_UserAccountDirectoryPathLoaded)
					{
						throw new SPException("The value of UserAccountDirectoryPath cannot be changed.");
					}
				}
			}
			sPSubscriptionSettingsPropertySetInfo = base.ApplicationProxy.SetPropertySet(new SPSubscriptionSettingsPropertySet(base.Id, m_typeId, base.Version, xmlData));
		}
		base.Version = sPSubscriptionSettingsPropertySetInfo.Version;
	}

	protected override void RemoveObject()
	{
		if (base.UseTenantStore)
		{
			using (SPTenantStore sPTenantStore = SPTenantStore.LoadFromSiteSubscriptionId(base.SiteSubscriptionId))
			{
				string propertyNameFromPropertySetIdTypeIdVersion = SPTenantStore.GetPropertyNameFromPropertySetIdTypeIdVersion(SPTenantStore.DefaultPropertySetId, m_typeId, SPTenantStore.DefaultVersion);
				sPTenantStore.RemoveProperty(propertyNameFromPropertySetIdTypeIdVersion);
			}
			if (!base.BypassSubscriptionSettingsServiceOnWrite)
			{
				SPSubscriptionSettingsPropertySetResult subscriptionPropertySet = base.ApplicationProxy.GetSubscriptionPropertySet(base.SiteSubscriptionId, m_typeId);
				if (subscriptionPropertySet != null && subscriptionPropertySet.Exists)
				{
					base.ApplicationProxy.DeletePropertySet(subscriptionPropertySet.PropertySetId, m_typeId, subscriptionPropertySet.Version);
				}
			}
		}
		else
		{
			base.ApplicationProxy.DeletePropertySet(base.Id, m_typeId, base.Version);
		}
	}

	internal static string XmlFromProperties(Dictionary<string, object> entries)
	{
		return XmlFromProperties(entries, includeNamespace: false);
	}

	internal static string XmlFromProperties(Dictionary<string, object> entries, bool includeNamespace)
	{
		StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		using (XmlTextWriter writer = new XmlTextWriter(stringWriter))
		{
			SPKeyValuePairSerializer.Serialize(writer, entries, includeNamespace);
		}
		return stringWriter.ToString();
	}

	internal static Dictionary<string, object> PropertiesFromXml(string xmlData)
	{
		return PropertiesFromXml(xmlData, validateXml: false);
	}

	internal static Dictionary<string, object> PropertiesFromXml(string xmlData, bool validateXml)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
		XmlReaderSettings xmlReaderSettings = new XmlReaderSettings();
		if (validateXml)
		{
			string versionedGenericSetupPath = SPUtility.GetVersionedGenericSetupPath("Template\\XML\\SPKeyValuePairs.xsd", 15);
			xmlReaderSettings.Schemas.Add(null, versionedGenericSetupPath);
			xmlReaderSettings.ValidationType = ValidationType.Schema;
			xmlReaderSettings.ValidationFlags = XmlSchemaValidationFlags.ReportValidationWarnings | XmlSchemaValidationFlags.ProcessIdentityConstraints;
			xmlReaderSettings.ValidationEventHandler += SchemaValidationHandler;
		}
		using XmlReader reader = XmlReader.Create(new StringReader(xmlData), xmlReaderSettings);
		foreach (KeyValuePair<string, object> item in SPKeyValuePairSerializer.Deserialize(reader))
		{
			object value = item.Value;
			if (value == null)
			{
				dictionary.Add(item.Key, value);
				continue;
			}
			Type type = value.GetType();
			if (type == typeof(string))
			{
				dictionary.Add(item.Key, (string)value);
				continue;
			}
			if (type == typeof(int))
			{
				dictionary.Add(item.Key, (int)value);
				continue;
			}
			if (type == typeof(long))
			{
				dictionary.Add(item.Key, (long)value);
				continue;
			}
			if (type == typeof(bool))
			{
				dictionary.Add(item.Key, (bool)value);
				continue;
			}
			if (type == typeof(Guid))
			{
				dictionary.Add(item.Key, (Guid)value);
				continue;
			}
			if (type == typeof(DateTime))
			{
				dictionary.Add(item.Key, (DateTime)value);
				continue;
			}
			throw new NotSupportedException(SPResource.GetString("UnsupportedDataTypeException", type));
		}
		return dictionary;
	}

	private static void SchemaValidationHandler(object sender, ValidationEventArgs args)
	{
		throw new SPException(SPResource.GetString("ImportSiteSubscriptionSettingsValidationError", args.Message));
	}

	private static void ValidateValue(string value)
	{
		if (value != null && value.Length > SPWebService.ContentService.MaxSiteSubscriptionSettingsValueLength)
		{
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, "Value cannot be longger than {0}.", new object[1] { SPWebService.ContentService.MaxSiteSubscriptionSettingsValueLength }));
		}
	}
}
