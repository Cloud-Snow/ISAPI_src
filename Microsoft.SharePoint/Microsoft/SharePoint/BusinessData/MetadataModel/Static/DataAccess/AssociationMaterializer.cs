using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.SharedService;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Static.DataAccess;

internal class AssociationMaterializer : IAssociationMaterializer, IMetadataObjectMaterializer, ICachedObjectMaterializer, ICachedRelationshipMaterializer, ICachedMaterializer
{
	private MethodInstanceMaterializer methodInstanceMaterializer;

	protected virtual int MaxObjectCount => 30000;

	public uint RelationshipCacheInvalidationStamp => methodInstanceMaterializer.RelationshipCacheInvalidationStamp;

	public uint ObjectCacheInvalidationStamp => methodInstanceMaterializer.ObjectCacheInvalidationStamp;

	protected virtual Type InterfaceType => typeof(IAssociation);

	internal AssociationMaterializer(MethodInstanceMaterializer methodInstanceMaterializer)
	{
		this.methodInstanceMaterializer = methodInstanceMaterializer;
	}

	public MetadataObject GetById(uint id)
	{
		try
		{
			return methodInstanceMaterializer.GetById(id);
		}
		catch (MetadataObjectNotFoundException)
		{
			throw new MetadataObjectNotFoundException(InterfaceType, "Id=" + id, ExceptionHelper.Instance);
		}
	}

	public virtual void InvalidateCache()
	{
		methodInstanceMaterializer.InvalidateCache();
	}

	public virtual void InvalidateCachedObjects()
	{
		methodInstanceMaterializer.InvalidateCachedObjects();
	}

	public virtual void InvalidateCachedRelationships()
	{
		methodInstanceMaterializer.InvalidateCachedRelationships();
	}

	public uint[] GetAssociationIdsForDestinationEntityId(uint entityId)
	{
		return GetAssociationIdsForEntityInRole(entityId, 1);
	}

	public uint[] GetAssociationIdsForSourceEntityId(uint entityId)
	{
		return GetAssociationIdsForEntityInRole(entityId, 0);
	}

	private uint[] GetAssociationIdsForEntityInRole(uint entityId, byte role)
	{
		AssociationStruct[] associationsForEntityAndRole = methodInstanceMaterializer.MaterializerFactory.MetadataCatalog.ServiceApplicationProxy.GetAssociationsForEntityAndRole(entityId, role, activeOnly: true, methodInstanceMaterializer.MaterializerFactory.MetadataCatalog.PartitionId);
		if (associationsForEntityAndRole.Length > 30000)
		{
			throw new ExceededMetadataObjectLimitException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_AssociationMaterializer_cs0"), new object[2] { 30000, InterfaceType.Name }), InterfaceType, 30000, ExceptionHelper.Instance);
		}
		ULS.SendTraceTag(962998884u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Queried {0} Association records for {1} Entity with Id '{2}'", role, associationsForEntityAndRole.Length, entityId);
		uint[] array = new uint[associationsForEntityAndRole.Length];
		methodInstanceMaterializer.ProcessRecordSet(array, associationsForEntityAndRole);
		ValidateAssociations(array);
		return array;
	}

	public uint[] GetAssociationIdsForAssociationGroupId(uint associationGroupId, out bool[] reverseBits)
	{
		AssociationReferenceStruct[] associationReferencesForAssociationGroup = methodInstanceMaterializer.MaterializerFactory.MetadataCatalog.ServiceApplicationProxy.GetAssociationReferencesForAssociationGroup(associationGroupId, methodInstanceMaterializer.MaterializerFactory.MetadataCatalog.PartitionId);
		if (associationReferencesForAssociationGroup.Length > 20)
		{
			throw new ExceededMetadataObjectLimitException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_AssociationGroupMaterializer_cs0"), new object[2] { 20, InterfaceType.Name }), InterfaceType, 20, ExceptionHelper.Instance);
		}
		ULS.SendTraceTag(1647866230u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Queried {0} AssociationReference records for AssociationGroup with Id '{1}'", associationReferencesForAssociationGroup.Length, associationGroupId);
		IDictionary<uint, bool> dictionary = new Dictionary<uint, bool>(associationReferencesForAssociationGroup.Length);
		for (int i = 0; i < associationReferencesForAssociationGroup.Length; i++)
		{
			if (associationReferencesForAssociationGroup[i].AssociationId != 0)
			{
				dictionary.Add(associationReferencesForAssociationGroup[i].AssociationId, associationReferencesForAssociationGroup[i].IsReverse);
			}
		}
		uint[] array = new uint[dictionary.Count];
		reverseBits = new bool[dictionary.Count];
		dictionary.Keys.CopyTo(array, 0);
		dictionary.Values.CopyTo(reverseBits, 0);
		return array;
	}

	public uint[] GetAssociationIdsForDataClassId(uint classId)
	{
		AssociationStruct[] associationsForDataClass = methodInstanceMaterializer.MaterializerFactory.MetadataCatalog.ServiceApplicationProxy.GetAssociationsForDataClass(classId, methodInstanceMaterializer.MaterializerFactory.MetadataCatalog.PartitionId);
		if (associationsForDataClass.Length > 30000)
		{
			throw new ExceededMetadataObjectLimitException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_AssociationMaterializer_cs0"), new object[2] { 30000, InterfaceType.Name }), InterfaceType, 30000, ExceptionHelper.Instance);
		}
		ULS.SendTraceTag(962998885u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Queried {0} Association records for Data Class with Id '{1}'", associationsForDataClass.Length, classId);
		uint[] array = new uint[associationsForDataClass.Length];
		methodInstanceMaterializer.ProcessRecordSet(array, associationsForDataClass);
		ValidateAssociations(array);
		return array;
	}

	public NamedAssociationDictionary GetNamedAssociationDictionary(uint[] associationIds)
	{
		NamedAssociationDictionary namedAssociationDictionary = new NamedAssociationDictionary(associationIds.Length);
		methodInstanceMaterializer.AcquireCacheReadLock();
		try
		{
			foreach (uint id in associationIds)
			{
				IAssociation association = (IAssociation)methodInstanceMaterializer.GetByIdInternal(id);
				namedAssociationDictionary.Set(association.Name, association);
			}
			return namedAssociationDictionary;
		}
		finally
		{
			methodInstanceMaterializer.ReleaseCacheReadLock();
		}
	}

	public IList<IAssociation> GetAssociationsList(uint[] associationids)
	{
		IList<IAssociation> list = new List<IAssociation>();
		methodInstanceMaterializer.AcquireCacheReadLock();
		try
		{
			foreach (uint id in associationids)
			{
				IAssociation item = (IAssociation)methodInstanceMaterializer.GetByIdInternal(id);
				list.Add(item);
			}
			return list;
		}
		finally
		{
			methodInstanceMaterializer.ReleaseCacheReadLock();
		}
	}

	protected void ValidateAssociations(uint[] associationIds)
	{
		methodInstanceMaterializer.AcquireCacheReadLock();
		try
		{
			foreach (uint id in associationIds)
			{
				Association association = (Association)methodInstanceMaterializer.GetByIdInternal(id);
				if (association.MethodInstanceType != MethodInstanceType.AssociationNavigator && association.MethodInstanceType != MethodInstanceType.Associator && association.MethodInstanceType != MethodInstanceType.Disassociator && association.MethodInstanceType != MethodInstanceType.BulkAssociatedIdEnumerator && association.MethodInstanceType != MethodInstanceType.BulkAssociationNavigator)
				{
					throw new InvalidMetadataObjectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_AssociationMaterializer_cs1"), association, "MethodInstanceType", ExceptionHelper.Instance);
				}
			}
		}
		finally
		{
			methodInstanceMaterializer.ReleaseCacheReadLock();
		}
	}
}
