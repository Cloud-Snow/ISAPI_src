using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.SharedService;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Static.DataAccess;

internal class LobSystemMaterializer : AbstractMaterializer, ILobSystemMaterializer, IMetadataObjectMaterializer, ICachedObjectMaterializer, ICachedRelationshipMaterializer, ICachedMaterializer
{
	protected override int MaxObjectCount => 1000;

	protected override Type InterfaceType => typeof(ILobSystem);

	internal LobSystemMaterializer(MaterializerFactory materializerFactory)
		: base(materializerFactory)
	{
	}

	public NamedLobSystemDictionary GetNamedLobSystemDictionary(string wildcardedLobSystemName)
	{
		LobSystemStruct[] lobSystemsLikeName = base.MaterializerFactory.MetadataCatalog.ServiceApplicationProxy.GetLobSystemsLikeName(wildcardedLobSystemName, CultureInfo.CurrentUICulture.LCID, base.MaterializerFactory.MetadataCatalog.PartitionId);
		ULS.SendTraceTag(962998899u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Queried {0} LobSystem records", lobSystemsLikeName.Length);
		uint[] array = new uint[lobSystemsLikeName.Length];
		ProcessRecordSet(array, lobSystemsLikeName);
		return GetNamedLobSystemDictionary(array);
	}

	public NamedLobSystemDictionary GetNamedLobSystemDictionary(uint[] lobSystemIds)
	{
		NamedLobSystemDictionary namedLobSystemDictionary = new NamedLobSystemDictionary(lobSystemIds.Length);
		AcquireCacheReadLock();
		try
		{
			foreach (uint id in lobSystemIds)
			{
				ILobSystem lobSystem = (ILobSystem)GetByIdInternal(id);
				namedLobSystemDictionary.Set(lobSystem.Name, lobSystem);
			}
			return namedLobSystemDictionary;
		}
		finally
		{
			ReleaseCacheReadLock();
		}
	}

	protected virtual void ValidateLobSystems(uint[] lobSystemIds)
	{
		AcquireCacheReadLock();
		try
		{
			IDictionary<string, string> dictionary = new Dictionary<string, string>(lobSystemIds.Length);
			foreach (uint id in lobSystemIds)
			{
				LobSystem lobSystem = (LobSystem)GetByIdInternal(id);
				if (!dictionary.ContainsKey(lobSystem.Name))
				{
					dictionary[lobSystem.Name] = lobSystem.Name;
					continue;
				}
				throw new DuplicateMetadataObjectException(lobSystem, "Name", ExceptionHelper.Instance);
			}
		}
		finally
		{
			ReleaseCacheReadLock();
		}
	}

	protected override MetadataObjectStruct LoadMetdataObjectStructFromDatabaseById(uint id)
	{
		return base.MaterializerFactory.MetadataCatalog.ServiceApplicationProxy.GetLobSystemById(id, performErrorCheck: false, base.MaterializerFactory.MetadataCatalog.PartitionId);
	}
}
