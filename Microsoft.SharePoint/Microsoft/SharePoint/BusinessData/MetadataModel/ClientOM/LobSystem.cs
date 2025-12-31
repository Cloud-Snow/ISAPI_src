using System;
using System.Security.Permissions;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.ClientOM;

[ClientCallableType(ServerTypeId = "84EFF1C0-D351-441f-A57F-F73A0785CCEC")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class LobSystem : ILobSystem, IMetadataObject, ILobSystemStruct, IMetadataStruct
{
	private ILobSystem m_lobSystem;

	[ClientCallable]
	internal string Name => m_lobSystem.Name;

	IMetadataCatalog ILobSystem.Catalog => m_lobSystem.Catalog;

	long IMetadataStruct.Id => m_lobSystem.Id;

	bool IMetadataStruct.IsCached => m_lobSystem.IsCached;

	string IMetadataStruct.Name => m_lobSystem.Name;

	Type ILobSystemStruct.ConnectionManagerType => m_lobSystem.ConnectionManagerType;

	SystemType ILobSystemStruct.SystemType => m_lobSystem.SystemType;

	Type ILobSystemStruct.SystemUtilityType => m_lobSystem.SystemUtilityType;

	internal LobSystem(ILobSystem lobSystem)
	{
		m_lobSystem = lobSystem;
	}

	[ClientCallable]
	internal Microsoft.SharePoint.BusinessData.MetadataModel.Collections.LobSystemInstanceCollection GetLobSystemInstances()
	{
		INamedLobSystemInstanceDictionary lobSystemInstances = m_lobSystem.GetLobSystemInstances();
		Microsoft.SharePoint.BusinessData.MetadataModel.Collections.LobSystemInstanceCollection lobSystemInstanceCollection = new Microsoft.SharePoint.BusinessData.MetadataModel.Collections.LobSystemInstanceCollection(lobSystemInstances.Count);
		foreach (string key in lobSystemInstances.Keys)
		{
			lobSystemInstanceCollection.Add(new LobSystemInstance(lobSystemInstances[key]));
		}
		return lobSystemInstanceCollection;
	}

	INamespacedDataClassDictionaryDictionary ILobSystem.GetDataClasses()
	{
		return m_lobSystem.GetDataClasses();
	}

	INamespacedEntityDictionaryDictionary ILobSystem.GetEntities()
	{
		return m_lobSystem.GetEntities();
	}

	INamedLobSystemInstanceDictionary ILobSystem.GetLobSystemInstances()
	{
		return m_lobSystem.GetLobSystemInstances();
	}

	bool IMetadataObject.ContainsLocalizedDisplayName()
	{
		return m_lobSystem.ContainsLocalizedDisplayName();
	}

	string IMetadataObject.GetDefaultDisplayName()
	{
		return m_lobSystem.GetDefaultDisplayName();
	}

	string IMetadataObject.GetLocalizedDisplayName()
	{
		return m_lobSystem.GetLocalizedDisplayName();
	}

	ILocalizedNameDictionary IMetadataObject.GetLocalizedNames()
	{
		return m_lobSystem.GetLocalizedNames();
	}

	INamedPropertyDictionary IMetadataObject.GetProperties()
	{
		return m_lobSystem.GetProperties();
	}
}
