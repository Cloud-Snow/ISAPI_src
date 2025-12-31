using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.UserProfiles.Synchronization;
using Microsoft.ResourceManagement.WebServices;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyMap" /> objects. </summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class PropertyMapCollection
{
	private Connection m_connection;

	private Hashtable m_htAvailableUserAttributes;

	private Hashtable m_htAvailableGroupAttributes;

	private Hashtable m_htImportPropMaps;

	private Hashtable m_htExportPropMaps;

	private bool m_fLoadMapping;

	public Connection Connection => m_connection;

	public PropertyMap this[ProfileTypeProperty property]
	{
		get
		{
			if (property == null)
			{
				return null;
			}
			return this[property.Name];
		}
	}

	/// <summary>Gets the property map in the collection.</summary>
	/// <returns> The that contains the property map in the collection.</returns>
	/// <param name="propertyName"></param>
	public PropertyMap this[string propertyName]
	{
		get
		{
			if (string.IsNullOrEmpty(propertyName))
			{
				return null;
			}
			EnsureMappingsLoaded();
			return (PropertyMap)m_htImportPropMaps[propertyName];
		}
	}

	/// <summary>Gets the number of user profile property maps for this collection.</summary>
	/// <returns>The number of user profile property maps for this collection.</returns>
	public int Count
	{
		get
		{
			EnsureMappingsLoaded();
			return m_htImportPropMaps.Count;
		}
	}

	public int ExportMappingsCount
	{
		get
		{
			EnsureMappingsLoaded();
			return m_htExportPropMaps.Count;
		}
	}

	internal Hashtable AvailableUserAttributes
	{
		get
		{
			if (m_htAvailableUserAttributes == null)
			{
				LoadAvailableAttributes();
			}
			return m_htAvailableUserAttributes;
		}
	}

	internal Hashtable AvailableGroupAttributes
	{
		get
		{
			if (m_htAvailableGroupAttributes == null)
			{
				LoadAvailableAttributes();
			}
			return m_htAvailableGroupAttributes;
		}
	}

	internal PropertyMapCollection(Connection connection)
	{
		m_htImportPropMaps = new Hashtable(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));
		m_htExportPropMaps = new Hashtable(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));
		m_connection = connection;
	}

	public void Add(string connectionAttributeName, ProfileTypeProperty property, bool import, bool export)
	{
		Add(connectionAttributeName, property, import, export, string.Empty);
	}

	public void Add(string connectionAttributeName, ProfileType type, string propertyName, bool import, bool export, string associationName)
	{
		ProfileTypeProperty propertyByName = Connection.Parent.ProfilePropertyManager.GetProfileTypeProperties(type).GetPropertyByName(propertyName);
		Add(connectionAttributeName, propertyByName, import, export, associationName);
	}

	public void Add(string connectionAttributeName, ProfileTypeProperty property, bool import, bool export, string associationName)
	{
		MVConfiguration mVConfiguration = new MVConfiguration();
		MAConfiguration mAConfiguration = new MAConfiguration(((ResourceManager)Connection.originalMaConfiguration).ResourceIdentifier);
		List<string> attributeInclusion = mAConfiguration.AttributeInclusion;
		UserProfileConfigManager.CreateAttributeMapping(mVConfiguration, mAConfiguration, attributeInclusion, property, connectionAttributeName, usePropertyNameAsCDAttributeName: false, export, import, isLDAP: false, DSML.Deserialize(mAConfiguration.Schema));
		mAConfiguration.AttributeInclusion = attributeInclusion;
		mAConfiguration.UpdateConfigParameters();
		((ResourceManager)mAConfiguration).UpdateResource();
		mVConfiguration.UpdateAttributeImportFlow();
		((ResourceManager)mVConfiguration).UpdateResource();
		Connection.originalMaConfiguration = new MAConfiguration(((ResourceManager)mAConfiguration).ResourceIdentifier);
		mVConfiguration = new MVConfiguration();
		LDIFXMAConfiguration lDIFXMAConfiguration = new LDIFXMAConfiguration(((ResourceManager)Connection.Parent.MossConnection.originalMaConfiguration).ResourceIdentifier.GetGuid());
		LDIFXMAPrivateConfiguration lDIFXConfiguration = lDIFXMAConfiguration.LDIFXConfiguration;
		DSML dsml = DSML.Deserialize(lDIFXMAConfiguration.Schema);
		UserProfileConfigManager.EnsureAttributeInMAConfiguration(dsml, lDIFXConfiguration, property);
		lDIFXMAConfiguration.LDIFXConfiguration = lDIFXConfiguration;
		((ResourceManager)lDIFXMAConfiguration).UpdateResource();
		lDIFXMAConfiguration = new LDIFXMAConfiguration(((ResourceManager)lDIFXMAConfiguration).ResourceIdentifier.GetGuid());
		attributeInclusion = lDIFXMAConfiguration.AttributeInclusion;
		UserProfileConfigManager.CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, property, connectionAttributeName, usePropertyNameAsCDAttributeName: true, import, export, isLDAP: false, DSML.Deserialize(mAConfiguration.Schema));
		lDIFXMAConfiguration.AttributeInclusion = attributeInclusion;
		lDIFXMAConfiguration.UpdateConfigParameters();
		((ResourceManager)lDIFXMAConfiguration).UpdateResource();
		mVConfiguration.UpdateAttributeImportFlow();
		((ResourceManager)mVConfiguration).UpdateResource();
		Connection.Parent.MossConnection.originalMaConfiguration = new LDIFXMAConfiguration(((ResourceManager)lDIFXMAConfiguration).ResourceIdentifier.GetGuid());
		_ClearVal();
	}

	/// <summary>Gets the enumerator for the <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyMap" /> objects.</summary>
	/// <returns>The  that contains the enumerator for the <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyMap" /> objects.</returns>
	public IEnumerator GetEnumerator()
	{
		EnsureMappingsLoaded();
		return m_htImportPropMaps.Values.GetEnumerator();
	}

	public IEnumerator GetExportMappingsEnumerator()
	{
		EnsureMappingsLoaded();
		return m_htExportPropMaps.Values.GetEnumerator();
	}

	public IEnumerable<PropertyMap> GetExportMappingsForAttribute(string propertyName)
	{
		if (string.IsNullOrEmpty(propertyName))
		{
			throw new ArgumentNullException("propertyName");
		}
		EnsureMappingsLoaded();
		List<PropertyMap> exportMaps = (List<PropertyMap>)m_htExportPropMaps[propertyName];
		if (exportMaps == null)
		{
			yield break;
		}
		foreach (PropertyMap item in exportMaps)
		{
			yield return item;
		}
	}

	public void AddNewMapping(ProfileType type, string mossPropertyName, string maAttributeName)
	{
		PropertyMap propertyMap = PropertyMap.CreatePropertyMap(this, type, Connection, mossPropertyName, maAttributeName, import: true, export: false);
		if (propertyMap != null)
		{
			propertyMap.Update();
			_ClearVal();
		}
	}

	public void RemoveAllExportMappingsForAttribute(string mossPropertyName)
	{
		EnsureMappingsLoaded();
		List<PropertyMap> list = (List<PropertyMap>)m_htExportPropMaps[mossPropertyName];
		if (list == null)
		{
			return;
		}
		foreach (PropertyMap item in list)
		{
			item.Delete();
		}
		m_htExportPropMaps.Remove(mossPropertyName);
	}

	public void AddNewExportMapping(ProfileType type, string mossPropertyName, string maAttributeName)
	{
		PropertyMap propertyMap = PropertyMap.CreatePropertyMap(this, type, Connection, mossPropertyName, maAttributeName, import: false, export: true);
		if (propertyMap != null)
		{
			propertyMap.Update();
			_ClearVal();
		}
	}

	private void EnsureMappingsLoaded()
	{
		if (m_fLoadMapping || Connection.MAConfiguration == null)
		{
			return;
		}
		MossConnection mossConnection = Connection.Parent.MossConnection;
		if (mossConnection == null || mossConnection == Connection)
		{
			return;
		}
		MVConfiguration mVConfiguration = new MVConfiguration();
		List<ImportFlowObject> objectFlows = mVConfiguration.ImportAttributeFlow.ObjectFlows;
		List<ExportFlow> exportAttributeFlow = mossConnection.MAConfiguration.ExportAttributeFlow;
		foreach (Connection item in Connection.Parent)
		{
			item.PropertyMapping?.EnsureMappingsLoaded(exportAttributeFlow, objectFlows);
		}
	}

	private void EnsureMappingsLoaded(List<ExportFlow> mossExportFlows, List<ImportFlowObject> mvImportFlows)
	{
		if (m_fLoadMapping || Connection.MAConfiguration == null)
		{
			return;
		}
		Guid guid = ((ResourceManager)Connection.MAConfiguration).ResourceIdentifier.GetGuid();
		Guid guid2 = ((ResourceManager)Connection.Parent.MossConnection.MAConfiguration).ResourceIdentifier.GetGuid();
		List<ExportFlow> exportAttributeFlow = Connection.MAConfiguration.ExportAttributeFlow;
		foreach (ImportFlowObject mvImportFlow in mvImportFlows)
		{
			string mVObjectType = mvImportFlow.MVObjectType;
			ProfileType? profileTypeFromObjectClass = UserProfileConfigManager.GetProfileTypeFromObjectClass(mVObjectType);
			if (!profileTypeFromObjectClass.HasValue || (profileTypeFromObjectClass.Value != ProfileType.User && profileTypeFromObjectClass.Value != ProfileType.Organization))
			{
				continue;
			}
			foreach (ImportFlowAttribute attributeFlow in mvImportFlow.AttributeFlows)
			{
				string mVAttribute = attributeFlow.MVAttribute;
				foreach (ImportFlowSource sourceFlow in attributeFlow.SourceFlows)
				{
					if (guid.Equals(sourceFlow.SourceMA))
					{
						string attribute = sourceFlow.attribute;
						IList<string> list = FindExportMappings(mossExportFlows, mVObjectType, mVAttribute);
						if (list == null)
						{
							continue;
						}
						foreach (string item in list)
						{
							PropertyMap propertyMap = PropertyMap.CreatePropertyMap(this, profileTypeFromObjectClass.Value, Connection, item, attribute, import: true, export: false);
							if (propertyMap != null && !m_htImportPropMaps.Contains(propertyMap.ProfileProperty.Name))
							{
								m_htImportPropMaps.Add(propertyMap.ProfileProperty.Name, propertyMap);
							}
						}
					}
					else
					{
						if (!guid2.Equals(sourceFlow.SourceMA))
						{
							continue;
						}
						string attribute2 = sourceFlow.attribute;
						IList<string> list2 = FindExportMappings(exportAttributeFlow, mVObjectType, mVAttribute);
						if (list2 == null)
						{
							continue;
						}
						foreach (string item2 in list2)
						{
							PropertyMap propertyMap2 = PropertyMap.CreatePropertyMap(this, profileTypeFromObjectClass.Value, Connection, attribute2, item2, import: false, export: true);
							if (propertyMap2 != null)
							{
								List<PropertyMap> list3 = (List<PropertyMap>)m_htExportPropMaps[propertyMap2.ProfileProperty.Name];
								if (list3 == null)
								{
									list3 = new List<PropertyMap>();
									m_htExportPropMaps.Add(propertyMap2.ProfileProperty.Name, list3);
								}
								list3.Add(propertyMap2);
							}
						}
					}
				}
			}
		}
		m_fLoadMapping = true;
	}

	private static IList<string> FindExportMappings(List<ExportFlow> exportFlows, string mvObjectClass, string mvAttributeName)
	{
		IList<string> list = null;
		foreach (ExportFlow exportFlow in exportFlows)
		{
			if (exportFlow.MVObjectType != mvObjectClass)
			{
				continue;
			}
			foreach (ExportFlowAttributeMapping item in exportFlow.AttributeFlow)
			{
				if (item.MVAttributes == null || item.MVAttributes.Count == 0 || item.MVAttributes[0] != mvAttributeName)
				{
					continue;
				}
				string cDAttribute = item.CDAttribute;
				if (!string.IsNullOrEmpty(cDAttribute))
				{
					if (list == null)
					{
						list = new List<string>();
					}
					list.Add(cDAttribute);
				}
			}
		}
		return list;
	}

	private void LoadAvailableAttributes()
	{
		EnsureMappingsLoaded();
		Hashtable hashtable = new Hashtable(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));
		Hashtable hashtable2 = new Hashtable(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));
		if (Connection.MAConfiguration != null)
		{
			string objectClassFromProfileType = UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.User, inMetaverse: false, Connection.MAConfiguration);
			string objectClassFromProfileType2 = UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.Group, inMetaverse: false, Connection.MAConfiguration);
			DSML dSML = DSML.Deserialize(Connection.MAConfiguration.Schema);
			DSMLObject dSMLObject = dSML.FindObjectDefinition(objectClassFromProfileType);
			if (dSMLObject != null && dSMLObject.AllAttributes != null)
			{
				foreach (KeyValuePair<string, bool> allAttribute in dSMLObject.AllAttributes)
				{
					DSMLAttribute dSMLAttribute = dSML.FindAttributeDefinition(allAttribute.Key);
					if (dSMLAttribute == null)
					{
						dSMLAttribute = dSML.FindAttributeDefinitionById(allAttribute.Key);
					}
					if (dSMLAttribute != null && !hashtable.Contains(dSMLAttribute.Name))
					{
						hashtable.Add(dSMLAttribute.Name, dSMLAttribute);
					}
				}
			}
			DSMLObject dSMLObject2 = dSML.FindObjectDefinition(objectClassFromProfileType2);
			if (dSMLObject2 != null && dSMLObject2.AllAttributes != null)
			{
				foreach (KeyValuePair<string, bool> allAttribute2 in dSMLObject2.AllAttributes)
				{
					DSMLAttribute dSMLAttribute2 = dSML.FindAttributeDefinition(allAttribute2.Key);
					if (dSMLAttribute2 == null)
					{
						dSMLAttribute2 = dSML.FindAttributeDefinitionById(allAttribute2.Key);
					}
					if (dSMLAttribute2 != null && !hashtable2.Contains(dSMLAttribute2.Name))
					{
						hashtable2.Add(dSMLAttribute2.Name, dSMLAttribute2);
					}
				}
			}
			foreach (DictionaryEntry htExportPropMap in m_htExportPropMaps)
			{
				IList<PropertyMap> list = (IList<PropertyMap>)htExportPropMap.Value;
				foreach (PropertyMap item in list)
				{
					if (item.ProfileProperty.ProfileType == ProfileType.User)
					{
						hashtable.Remove(item.DataSourcePropertyName);
					}
					else if (item.ProfileProperty.ProfileType == ProfileType.Organization)
					{
						hashtable2.Remove(item.DataSourcePropertyName);
					}
				}
			}
		}
		m_htAvailableUserAttributes = hashtable;
		m_htAvailableGroupAttributes = hashtable2;
	}

	internal void _ClearVal()
	{
		m_fLoadMapping = false;
		m_htAvailableUserAttributes = null;
		m_htAvailableGroupAttributes = null;
		m_htImportPropMaps.Clear();
		m_htExportPropMaps.Clear();
	}

	internal List<PropertyMap> GetExportPropertyMaps(ProfileTypeProperty property)
	{
		if (property == null)
		{
			throw new ArgumentNullException("property");
		}
		return GetExportPropertyMaps(property.Name);
	}

	internal List<PropertyMap> GetExportPropertyMaps(string propertyName)
	{
		EnsureMappingsLoaded();
		if (string.IsNullOrEmpty(propertyName))
		{
			return null;
		}
		return (List<PropertyMap>)m_htExportPropMaps[propertyName];
	}
}
