using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.UserProfiles.Synchronization;
using Microsoft.ResourceManagement.WebServices;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a property mapping that defines property mapping between the user profile and the import data source—Microsoft Active Directory directory service.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PropertyMap
{
	private const string NEW_MV_ATTRIBUTE_PREFIX = "SPS_MV_";

	private PropertyMapCollection parent;

	private Connection remoteConnection;

	private bool import;

	private bool export;

	private ProfileTypeProperty propertyMoss;

	private string propertyNameRemoteMAOriginal;

	private string propertyNameRemoteMA;

	public PropertyMapCollection PropertyMapCollection => parent;

	public bool IsImport
	{
		get
		{
			return import;
		}
		set
		{
			import = value;
		}
	}

	public bool IsExport
	{
		get
		{
			return export;
		}
		set
		{
			export = value;
		}
	}

	public ProfileTypeProperty ProfileProperty => propertyMoss;

	public string DataSourcePropertyName
	{
		get
		{
			return propertyNameRemoteMA;
		}
		set
		{
			parent.Connection.Parent.AdminCheck("Access denied! Only site admin can update data source property mapping.");
			if (string.IsNullOrEmpty(value))
			{
				throw new ArgumentNullException("value");
			}
			propertyNameRemoteMA = value.Trim();
		}
	}

	public string OriginalDataSourcePropertyName
	{
		get
		{
			if (propertyNameRemoteMAOriginal != null)
			{
				return propertyNameRemoteMAOriginal;
			}
			return DataSourcePropertyName;
		}
		set
		{
			parent.Connection.Parent.AdminCheck("Access denied! Only site admin can update data source property mapping.");
			if (string.IsNullOrEmpty(value))
			{
				throw new ArgumentNullException("value");
			}
			propertyNameRemoteMAOriginal = value.Trim();
		}
	}

	[Obsolete("This property is no longer needed or used.")]
	public string AssociationName
	{
		get
		{
			if (Connection.Type != ConnectionType.BusinessDataCatalog)
			{
				throw new InvalidOperationException();
			}
			return string.Empty;
		}
		set
		{
			parent.Connection.Parent.AdminCheck("Access denied! Only site admin can update data source property mapping.");
			if (Connection.Type != ConnectionType.BusinessDataCatalog)
			{
				throw new InvalidOperationException();
			}
		}
	}

	public Connection Connection
	{
		get
		{
			return remoteConnection;
		}
		set
		{
			parent.Connection.Parent.AdminCheck("Access denied! Only site admin can update data source property mapping.");
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			remoteConnection = value;
		}
	}

	internal static PropertyMap CreatePropertyMap(PropertyMapCollection parent, ProfileType type, Connection remoteConnection, string propNameMoss, string propNameRemoteMA, bool import, bool export)
	{
		PropertyMap propertyMap = new PropertyMap(parent, type, remoteConnection, propNameMoss, propNameRemoteMA, import, export);
		if (propertyMap != null && propertyMap.propertyMoss != null)
		{
			return propertyMap;
		}
		return null;
	}

	internal PropertyMap(PropertyMapCollection parent, ProfileType type, Connection remoteConnection, string propNameMoss, string propNameRemoteMA, bool import, bool export)
	{
		this.parent = parent;
		this.remoteConnection = remoteConnection;
		ProfilePropertyManager profilePropertyManager = this.parent.Connection.Parent.ProfilePropertyManager;
		ProfileTypePropertyManager profileTypeProperties = profilePropertyManager.GetProfileTypeProperties(type);
		propertyMoss = profileTypeProperties.GetPropertyByName(propNameMoss);
		this.import = import;
		this.export = export;
		propertyNameRemoteMA = propNameRemoteMA;
	}

	private static DSMLAttribute EnsurePropertyIsInMVSchema(DSML dsml, DSMLObject dsmlObject, string attributeName, bool isMultiValue, ref MVConfiguration mvConfig, IList<DSMLSyntax> supportedSyntaxes)
	{
		DSMLAttribute dSMLAttribute = dsml.FindAttributeDefinition(attributeName);
		if (dSMLAttribute == null)
		{
			dSMLAttribute = new DSMLAttribute();
			dSMLAttribute.Indexible = false;
			dSMLAttribute.Name = attributeName;
			dSMLAttribute.ID = attributeName;
			dSMLAttribute.SingleValued = !isMultiValue;
			dSMLAttribute.Syntax = supportedSyntaxes[0];
			dsml.AttributeDefinitions.Add(dSMLAttribute);
			if (dSMLAttribute != null)
			{
				dsmlObject?.Attributes.Add("#" + attributeName, value: false);
			}
		}
		else
		{
			if (supportedSyntaxes.Contains(dSMLAttribute.Syntax))
			{
				return dSMLAttribute;
			}
			attributeName = "SPS_MV_" + supportedSyntaxes[0].ToString() + "_" + attributeName;
			dSMLAttribute = dsml.FindAttributeDefinition(attributeName);
			if (dSMLAttribute != null)
			{
				return dSMLAttribute;
			}
			dSMLAttribute = new DSMLAttribute();
			dSMLAttribute.Indexible = false;
			dSMLAttribute.Name = attributeName;
			dSMLAttribute.ID = attributeName;
			dSMLAttribute.SingleValued = !isMultiValue;
			dSMLAttribute.Syntax = supportedSyntaxes[0];
			dsml.AttributeDefinitions.Add(dSMLAttribute);
			if (dSMLAttribute != null)
			{
				dsmlObject?.Attributes.Add("#" + attributeName, value: false);
			}
		}
		mvConfig.Schema = dsml;
		((ResourceManager)mvConfig).UpdateResource();
		mvConfig = new MVConfiguration();
		return dSMLAttribute;
	}

	private static DSMLAttribute EnsurePropertyIsInMASchema(DSML dsml, DSMLObject dsmlObject, string attributeName, bool isMultiValue, ref MAConfiguration maConfig, IList<DSMLSyntax> supportedSyntaxes)
	{
		List<string> attributeInclusion = maConfig.AttributeInclusion;
		LDIFXMAConfiguration lDIFXMAConfiguration = maConfig as LDIFXMAConfiguration;
		bool flag = false;
		DSMLAttribute dSMLAttribute = dsml.FindAttributeDefinition(attributeName);
		if (dSMLAttribute == null)
		{
			dSMLAttribute = new DSMLAttribute();
			dSMLAttribute.Indexible = false;
			dSMLAttribute.Name = attributeName;
			dSMLAttribute.ID = attributeName;
			dSMLAttribute.SingleValued = !isMultiValue;
			dSMLAttribute.Syntax = supportedSyntaxes[0];
			dsml.AttributeDefinitions.Add(dSMLAttribute);
			if (dSMLAttribute != null)
			{
				dsmlObject?.Attributes.Add("#" + attributeName, value: false);
			}
			maConfig.Schema = DSML.Serialize(dsml);
			flag = true;
		}
		else if (!((lDIFXMAConfiguration != null) ? (supportedSyntaxes[0] == dSMLAttribute.Syntax && dSMLAttribute.SingleValued == !isMultiValue) : supportedSyntaxes.Contains(dSMLAttribute.Syntax)))
		{
			dsml.AttributeDefinitions.Remove(dSMLAttribute);
			dsmlObject?.Attributes.Remove("#" + attributeName);
			maConfig.Schema = DSML.Serialize(dsml);
			if (attributeInclusion.Contains(attributeName))
			{
				attributeInclusion.Remove(attributeName);
				maConfig.AttributeInclusion = attributeInclusion;
			}
			((ResourceManager)maConfig).UpdateResource();
			if (lDIFXMAConfiguration != null)
			{
				lDIFXMAConfiguration = (LDIFXMAConfiguration)(maConfig = new LDIFXMAConfiguration(lDIFXMAConfiguration.ObjectID));
			}
			else
			{
				maConfig = new MAConfiguration(((ResourceManager)maConfig).ResourceIdentifier);
			}
			dSMLAttribute.Syntax = supportedSyntaxes[0];
			dsml.AttributeDefinitions.Add(dSMLAttribute);
			if (dSMLAttribute != null)
			{
				dsmlObject?.Attributes.Add("#" + attributeName, value: false);
			}
			maConfig.Schema = DSML.Serialize(dsml);
			flag = true;
		}
		attributeInclusion = maConfig.AttributeInclusion;
		if (!attributeInclusion.Contains(attributeName))
		{
			attributeInclusion.Add(attributeName);
			maConfig.AttributeInclusion = attributeInclusion;
			flag = true;
		}
		attributeName = dSMLAttribute.Name;
		if (flag)
		{
			if (lDIFXMAConfiguration != null)
			{
				LDIFXMAPrivateConfiguration lDIFXConfiguration = lDIFXMAConfiguration.LDIFXConfiguration;
				if (lDIFXConfiguration != null)
				{
					ObjectAttributeDefinition objectAttributeDefinition = new ObjectAttributeDefinition(attributeName, multival: false, dSMLAttribute.Syntax);
					objectAttributeDefinition.IsMultiValued = isMultiValue;
					LDIFXMAPrivateConfiguration.AddAttributeToConfiguration(lDIFXConfiguration, objectAttributeDefinition, dsmlObject.Name);
					lDIFXMAConfiguration.LDIFXConfiguration = lDIFXConfiguration;
				}
			}
			((ResourceManager)maConfig).UpdateResource();
			if (lDIFXMAConfiguration != null)
			{
				lDIFXMAConfiguration = new LDIFXMAConfiguration(lDIFXMAConfiguration.ObjectID);
				maConfig = lDIFXMAConfiguration;
			}
			else
			{
				maConfig = new MAConfiguration(((ResourceManager)maConfig).ResourceIdentifier);
			}
		}
		return dSMLAttribute;
	}

	public void Delete()
	{
		parent._ClearVal();
		if (import)
		{
			RemoveMapping(propertyMoss.ProfileType, Connection, Connection.Parent.MossConnection, propertyMoss.Name);
		}
		else
		{
			RemoveMapping(propertyMoss.ProfileType, Connection.Parent.MossConnection, Connection, OriginalDataSourcePropertyName);
		}
	}

	private static void RemoveMapping(ProfileType type, Connection srcConn, Connection destConn, string destAttribute)
	{
		MVConfiguration mVConfiguration = new MVConfiguration();
		string objectClassFromProfileType = UserProfileConfigManager.GetObjectClassFromProfileType(type, inMetaverse: false, srcConn.MAConfiguration);
		string objectClassFromProfileType2 = UserProfileConfigManager.GetObjectClassFromProfileType(type, inMetaverse: true, destConn.MAConfiguration);
		string objectClassFromProfileType3 = UserProfileConfigManager.GetObjectClassFromProfileType(type, inMetaverse: false, destConn.MAConfiguration);
		Guid objectID = srcConn.MAConfiguration.ObjectID;
		MAConfiguration mAConfiguration = new MAConfiguration(((ResourceManager)destConn.MAConfiguration).ResourceIdentifier);
		bool flag = true;
		bool flag2 = true;
		string text = null;
		List<ExportFlow> exportAttributeFlow = mAConfiguration.ExportAttributeFlow;
		ExportFlowAttributeMapping exportFlowAttributeMapping = FindExportFlowAttributeMapping(exportAttributeFlow, objectClassFromProfileType3, objectClassFromProfileType2, destAttribute);
		if (exportFlowAttributeMapping != null)
		{
			text = exportFlowAttributeMapping.MVAttributes[0];
			foreach (ExportFlow item in exportAttributeFlow)
			{
				if (string.Compare(item.MVObjectType, objectClassFromProfileType2, StringComparison.OrdinalIgnoreCase) != 0 || string.Compare(item.CDObjectType, objectClassFromProfileType3, StringComparison.OrdinalIgnoreCase) != 0)
				{
					continue;
				}
				foreach (ExportFlowAttributeMapping item2 in item.AttributeFlow)
				{
					if (item2 == exportFlowAttributeMapping || item2.MVAttributes == null)
					{
						continue;
					}
					foreach (string mVAttribute in item2.MVAttributes)
					{
						if (string.Compare(mVAttribute, text, StringComparison.OrdinalIgnoreCase) == 0)
						{
							flag = false;
							break;
						}
					}
				}
			}
		}
		List<ImportFlowObject> objectFlows = mVConfiguration.ImportAttributeFlow.ObjectFlows;
		foreach (ImportFlowObject item3 in objectFlows)
		{
			if (string.Compare(item3.MVObjectType, objectClassFromProfileType2, StringComparison.OrdinalIgnoreCase) != 0)
			{
				continue;
			}
			foreach (ImportFlowAttribute attributeFlow in item3.AttributeFlows)
			{
				if (string.Compare(attributeFlow.MVAttribute, text, StringComparison.OrdinalIgnoreCase) != 0)
				{
					continue;
				}
				foreach (ImportFlowSource sourceFlow in attributeFlow.SourceFlows)
				{
					if (string.Compare(sourceFlow.CDObjectType, objectClassFromProfileType, StringComparison.OrdinalIgnoreCase) != 0 || sourceFlow.SourceMA != objectID)
					{
						flag2 = false;
						break;
					}
				}
			}
		}
		if (!flag && !flag2)
		{
			flag2 = true;
		}
		if (flag2 && mAConfiguration.RemovePropertyMapping(destAttribute, text, objectClassFromProfileType3, objectClassFromProfileType2))
		{
			mAConfiguration.UpdateConfigParameters();
			((ResourceManager)mAConfiguration).UpdateResource();
		}
		if (flag && mVConfiguration.RemovePropertyMapping(text, objectClassFromProfileType, objectClassFromProfileType2, objectID))
		{
			mVConfiguration.UpdateAttributeImportFlow();
			((ResourceManager)mVConfiguration).UpdateResource();
		}
	}

	private static ExportFlowAttributeMapping FindExportFlowAttributeMapping(List<ExportFlow> exportFlows, string cdObjectType, string mvObjectType, string cdAttributeName)
	{
		foreach (ExportFlow exportFlow in exportFlows)
		{
			if (string.Compare(exportFlow.MVObjectType, mvObjectType, StringComparison.OrdinalIgnoreCase) != 0 || string.Compare(exportFlow.CDObjectType, cdObjectType, StringComparison.OrdinalIgnoreCase) != 0)
			{
				continue;
			}
			foreach (ExportFlowAttributeMapping item in exportFlow.AttributeFlow)
			{
				if (string.Compare(item.CDAttribute, cdAttributeName, StringComparison.OrdinalIgnoreCase) == 0 && item.MVAttributes != null && item.MVAttributes.Count > 0)
				{
					return item;
				}
			}
		}
		return null;
	}

	public void Update()
	{
		parent.Connection.Parent.AdminCheck("Access denied! Only site admin can update data source property mapping.");
		if (!import && !export)
		{
			import = true;
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = parent.Connection.Parent.UserProfileApplicationProxy;
		UserProfileConfigManager.EnsureResourceManagementClientAvailable(userProfileApplicationProxy.ILMMachineName, userProfileApplicationProxy.FIMWebClientTimeOut);
		if (import)
		{
			parent[propertyMoss.Name]?.Delete();
		}
		MVConfiguration mvConfig = new MVConfiguration();
		MAConfiguration maConfig = new MAConfiguration(((ResourceManager)Connection.MAConfiguration).ResourceIdentifier);
		MAConfiguration maConfig2 = new LDIFXMAConfiguration(Connection.Parent.MossConnection.MAConfiguration.ObjectID);
		string objectClassFromProfileType = UserProfileConfigManager.GetObjectClassFromProfileType(propertyMoss.ProfileType, inMetaverse: false, maConfig);
		string objectClassFromProfileType2 = UserProfileConfigManager.GetObjectClassFromProfileType(propertyMoss.ProfileType, inMetaverse: true, maConfig);
		string objectClassFromProfileType3 = UserProfileConfigManager.GetObjectClassFromProfileType(propertyMoss.ProfileType, inMetaverse: false, maConfig2);
		string name = ProfileProperty.Name;
		string text = null;
		if (import)
		{
			List<ExportFlow> exportAttributeFlow = maConfig2.ExportAttributeFlow;
			foreach (ExportFlow item in exportAttributeFlow)
			{
				if (string.Compare(item.MVObjectType, objectClassFromProfileType2, StringComparison.OrdinalIgnoreCase) != 0 || string.Compare(item.CDObjectType, objectClassFromProfileType3, StringComparison.OrdinalIgnoreCase) != 0)
				{
					continue;
				}
				foreach (ExportFlowAttributeMapping item2 in item.AttributeFlow)
				{
					if (item2.MappingType == PropertyMappingType.DirectMaping && string.Compare(item2.CDAttribute, name, StringComparison.OrdinalIgnoreCase) == 0)
					{
						text = item2.MVAttributes[0];
						break;
					}
				}
			}
		}
		else
		{
			List<ImportFlowObject> objectFlows = mvConfig.ImportAttributeFlow.ObjectFlows;
			foreach (ImportFlowObject item3 in objectFlows)
			{
				if (string.Compare(item3.MVObjectType, objectClassFromProfileType2, StringComparison.OrdinalIgnoreCase) != 0)
				{
					continue;
				}
				foreach (ImportFlowAttribute attributeFlow in item3.AttributeFlows)
				{
					foreach (ImportFlowSource sourceFlow in attributeFlow.SourceFlows)
					{
						if (sourceFlow.MappingType == PropertyMappingType.DirectMaping && string.Compare(sourceFlow.CDObjectType, objectClassFromProfileType3, StringComparison.OrdinalIgnoreCase) == 0 && sourceFlow.SourceMA == maConfig2.ObjectID && string.Compare(sourceFlow.attribute, name, StringComparison.OrdinalIgnoreCase) == 0)
						{
							text = attributeFlow.MVAttribute;
							break;
						}
					}
				}
			}
		}
		if (string.IsNullOrEmpty(text))
		{
			text = name;
		}
		IList<DSMLSyntax> supportedDsmlSyntaxesFromProfilePropertyDataType = UserProfileConfigManager.GetSupportedDsmlSyntaxesFromProfilePropertyDataType(propertyMoss.CoreProperty.DataTypes[propertyMoss.CoreProperty.Type], propertyMoss.Name);
		DSML dSML = DSML.Deserialize(maConfig2.Schema);
		DSMLObject dsmlObject = dSML.FindObjectDefinition(objectClassFromProfileType3);
		DSMLAttribute dSMLAttribute = EnsurePropertyIsInMASchema(dSML, dsmlObject, name, propertyMoss.CoreProperty.IsMultivalued, ref maConfig2, supportedDsmlSyntaxesFromProfilePropertyDataType);
		DSML schema = mvConfig.Schema;
		dsmlObject = schema.FindObjectDefinition(objectClassFromProfileType2);
		DSMLAttribute dSMLAttribute2 = EnsurePropertyIsInMVSchema(schema, dsmlObject, text, !dSMLAttribute.SingleValued, ref mvConfig, supportedDsmlSyntaxesFromProfilePropertyDataType);
		DSML dSML2 = DSML.Deserialize(maConfig.Schema);
		dsmlObject = dSML2.FindObjectDefinition(objectClassFromProfileType);
		DSMLAttribute dSMLAttribute3 = EnsurePropertyIsInMASchema(dSML2, dsmlObject, propertyNameRemoteMA, !dSMLAttribute2.SingleValued, ref maConfig, supportedDsmlSyntaxesFromProfilePropertyDataType);
		propertyNameRemoteMA = dSMLAttribute3.Name;
		if (import)
		{
			if (mvConfig.AddPropertyMapping(dSMLAttribute3.Name, dSMLAttribute2.Name, objectClassFromProfileType, objectClassFromProfileType2, maConfig.ObjectID, isIntrinsic: false, (dSMLAttribute3.SingleValued == dSMLAttribute2.SingleValued) ? PropertyMappingType.DirectMaping : PropertyMappingType.ScriptedMapping, (dSMLAttribute3.SingleValued == dSMLAttribute2.SingleValued) ? null : ("OOBScriptedRuleMap:" + dSMLAttribute3.Name + "," + dSMLAttribute2.Name)))
			{
				mvConfig.UpdateAttributeImportFlow();
				((ResourceManager)mvConfig).UpdateResource();
			}
			if (maConfig2.AddPropertyMapping(dSMLAttribute.Name, dSMLAttribute2.Name, objectClassFromProfileType3, objectClassFromProfileType2, mvConfig, (dSMLAttribute.SingleValued == dSMLAttribute2.SingleValued) ? PropertyMappingType.DirectMaping : PropertyMappingType.ScriptedMapping, (dSMLAttribute.SingleValued == dSMLAttribute2.SingleValued) ? null : ("OOBScriptedRuleMap:" + dSMLAttribute.Name + "," + dSMLAttribute2.Name), dSML))
			{
				maConfig2.UpdateConfigParameters();
				((ResourceManager)maConfig2).UpdateResource();
			}
		}
		else
		{
			if (mvConfig.AddPropertyMapping(dSMLAttribute.Name, dSMLAttribute2.Name, objectClassFromProfileType3, objectClassFromProfileType2, maConfig2.ObjectID, isIntrinsic: false, (dSMLAttribute.SingleValued == dSMLAttribute2.SingleValued) ? PropertyMappingType.DirectMaping : PropertyMappingType.ScriptedMapping, (dSMLAttribute.SingleValued == dSMLAttribute2.SingleValued) ? null : ("OOBScriptedRuleMap:" + dSMLAttribute.Name + "," + dSMLAttribute2.Name)))
			{
				mvConfig.UpdateAttributeImportFlow();
				((ResourceManager)mvConfig).UpdateResource();
			}
			if (maConfig.AddPropertyMapping(dSMLAttribute3.Name, dSMLAttribute2.Name, objectClassFromProfileType, objectClassFromProfileType2, mvConfig, (dSMLAttribute3.SingleValued == dSMLAttribute2.SingleValued) ? PropertyMappingType.DirectMaping : PropertyMappingType.ScriptedMapping, (dSMLAttribute3.SingleValued == dSMLAttribute2.SingleValued) ? null : ("OOBScriptedRuleMap:" + dSMLAttribute3.Name + "," + dSMLAttribute2.Name), dSML2))
			{
				maConfig.UpdateConfigParameters();
				((ResourceManager)maConfig).UpdateResource();
			}
		}
	}

	/// <summary>Gets a string representation of the property map.</summary>
	/// <returns>String. The string representation of the property map.</returns>
	public override string ToString()
	{
		return remoteConnection.DisplayName + ": " + propertyMoss.Name + " <-> " + propertyNameRemoteMA;
	}

	/// <summary>Returns a value indicating whether the specified object is a property map and is equal to this property map.</summary>
	/// <returns>Boolean true if the object is a property map and is equal to this property map; otherwise, false.</returns>
	/// <param name="pm">Object to be compared to this property map.</param>
	public override bool Equals(object pm)
	{
		if (!(pm is PropertyMap propertyMap))
		{
			return false;
		}
		if (propertyMap.ProfileProperty.Name.Equals(ProfileProperty.Name) && propertyMap.DataSourcePropertyName.Equals(DataSourcePropertyName))
		{
			return propertyMap.Connection.Equals(Connection);
		}
		return false;
	}

	/// <summary>Gets a hash code for this property map.</summary>
	/// <returns>Int32. The hash code of this property map.</returns>
	public override int GetHashCode()
	{
		return propertyMoss.PropertyID.GetHashCode() ^ propertyNameRemoteMA.GetHashCode();
	}
}
