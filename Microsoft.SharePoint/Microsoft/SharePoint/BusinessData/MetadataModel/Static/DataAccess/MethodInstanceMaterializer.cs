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

internal class MethodInstanceMaterializer : AbstractMaterializer, IMethodInstanceMaterializer, IMetadataObjectMaterializer, ICachedObjectMaterializer, ICachedRelationshipMaterializer, ICachedMaterializer
{
	protected override int MaxObjectCount => 25000;

	protected override Type InterfaceType => typeof(IMethodInstance);

	internal MethodInstanceMaterializer(MaterializerFactory materializerFactory)
		: base(materializerFactory)
	{
	}

	public NamedMethodInstanceDictionary GetNamedMethodInstanceDictionary(uint[] methodInstanceIds)
	{
		NamedMethodInstanceDictionary namedMethodInstanceDictionary = new NamedMethodInstanceDictionary(methodInstanceIds.Length);
		AcquireCacheReadLock();
		try
		{
			foreach (uint id in methodInstanceIds)
			{
				IMethodInstance methodInstance = (IMethodInstance)GetByIdInternal(id);
				namedMethodInstanceDictionary.Set(methodInstance.Name, methodInstance);
			}
			return namedMethodInstanceDictionary;
		}
		finally
		{
			ReleaseCacheReadLock();
		}
	}

	public uint[] GetMethodInstanceIdsForDataClass(uint dataClassId)
	{
		MethodInstanceStruct[] methodInstancesForDataClass = base.MaterializerFactory.MetadataCatalog.ServiceApplicationProxy.GetMethodInstancesForDataClass(dataClassId, base.MaterializerFactory.MetadataCatalog.PartitionId);
		if (methodInstancesForDataClass.Length > 750)
		{
			throw new ExceededMetadataObjectLimitException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_MethodInstanceMaterializer_cs2"), new object[2] { 750, InterfaceType.Name }), InterfaceType, 750, ExceptionHelper.Instance);
		}
		ULS.SendTraceTag(962998903u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Queried {0} MethodInstance records for Method with Id '{1}'", methodInstancesForDataClass.Length, dataClassId);
		uint[] array = new uint[methodInstancesForDataClass.Length];
		ProcessRecordSet(array, methodInstancesForDataClass);
		ValidateMethodInstancesForDataClass(array);
		return array;
	}

	public uint[] GetMethodInstanceIdsForMethod(uint methodId)
	{
		IDataClass dataClass = ((Method)base.MaterializerFactory.CreateMethodMaterializer().GetById(methodId)).GetDataClass();
		uint[] methodInstanceIdsForDataClass = GetMethodInstanceIdsForDataClass((uint)dataClass.Id);
		IList<uint> list = new List<uint>();
		AcquireCacheReadLock();
		try
		{
			uint[] array = methodInstanceIdsForDataClass;
			foreach (uint id in array)
			{
				IMethodInstance methodInstance = (IMethodInstance)GetByIdInternal(id);
				if (methodInstance.GetMethod().Id == methodId)
				{
					list.Add((uint)methodInstance.Id);
				}
			}
		}
		finally
		{
			ReleaseCacheReadLock();
		}
		uint[] array2 = new uint[list.Count];
		list.CopyTo(array2, 0);
		if (array2.Length > 15)
		{
			throw new ExceededMetadataObjectLimitException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_MethodInstanceMaterializer_cs0"), new object[2] { 15, InterfaceType.Name }), InterfaceType, 15, ExceptionHelper.Instance);
		}
		return array2;
	}

	public uint GetFinderMethodInstanceIdForEntity(uint entityId)
	{
		uint[] methodInstanceIdsForDataClass = GetMethodInstanceIdsForDataClass(entityId);
		AcquireCacheReadLock();
		try
		{
			uint[] array = methodInstanceIdsForDataClass;
			foreach (uint id in array)
			{
				IMethodInstance methodInstance = (IMethodInstance)GetByIdInternal(id);
				if (methodInstance.MethodInstanceType == MethodInstanceType.Finder)
				{
					return (uint)methodInstance.Id;
				}
			}
			throw new MetadataObjectNotFoundException(InterfaceType, "MethodInstanceType=" + MethodInstanceType.Finder, ExceptionHelper.Instance);
		}
		finally
		{
			ReleaseCacheReadLock();
		}
	}

	public uint GetSpecificFinderMethodInstanceIdForEntity(uint entityId)
	{
		uint[] methodInstanceIdsForDataClass = GetMethodInstanceIdsForDataClass(entityId);
		AcquireCacheReadLock();
		try
		{
			uint[] array = methodInstanceIdsForDataClass;
			foreach (uint id in array)
			{
				IMethodInstance methodInstance = (IMethodInstance)GetByIdInternal(id);
				if (methodInstance.MethodInstanceType == MethodInstanceType.SpecificFinder)
				{
					return (uint)methodInstance.Id;
				}
			}
			throw new MetadataObjectNotFoundException(InterfaceType, "MethodInstanceType=" + MethodInstanceType.SpecificFinder, ExceptionHelper.Instance);
		}
		finally
		{
			ReleaseCacheReadLock();
		}
	}

	public uint GetCheckAccessMethodInstanceIdForEntity(uint entityId)
	{
		uint[] methodInstanceIdsForDataClass = GetMethodInstanceIdsForDataClass(entityId);
		AcquireCacheReadLock();
		try
		{
			uint[] array = methodInstanceIdsForDataClass;
			foreach (uint id in array)
			{
				IMethodInstance methodInstance = (IMethodInstance)GetByIdInternal(id);
				if (methodInstance.MethodInstanceType == MethodInstanceType.AccessChecker)
				{
					return (uint)methodInstance.Id;
				}
			}
			throw new MetadataObjectNotFoundException(InterfaceType, "MethodInstanceType=" + MethodInstanceType.AccessChecker, ExceptionHelper.Instance);
		}
		finally
		{
			ReleaseCacheReadLock();
		}
	}

	protected void ValidateMethodInstancesForDataClass(uint[] methodInstanceIds)
	{
		AcquireCacheReadLock();
		try
		{
			bool flag = false;
			IDictionary<string, string> dictionary = new Dictionary<string, string>(methodInstanceIds.Length);
			foreach (uint id in methodInstanceIds)
			{
				IMethodInstance methodInstance = (IMethodInstance)GetByIdInternal(id);
				if (!dictionary.ContainsKey(methodInstance.Name))
				{
					dictionary[methodInstance.Name] = methodInstance.Name;
					if (methodInstance.MethodInstanceType != MethodInstanceType.GenericInvoker && !(methodInstance.GetMethod().GetDataClass() is Entity))
					{
						throw new InvalidMetadataObjectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_MethodInstanceMaterializer_cs1"), methodInstance, "MethodInstanceType", ExceptionHelper.Instance);
					}
					if (methodInstance.MethodInstanceType == MethodInstanceType.AccessChecker)
					{
						if (flag)
						{
							throw new DuplicateMetadataObjectException(methodInstance, "MethodInstanceType", ExceptionHelper.Instance);
						}
						flag = true;
					}
					continue;
				}
				throw new DuplicateMetadataObjectException(methodInstance, "Name", ExceptionHelper.Instance);
			}
		}
		finally
		{
			ReleaseCacheReadLock();
		}
	}

	protected override MetadataObjectStruct LoadMetdataObjectStructFromDatabaseById(uint id)
	{
		return base.MaterializerFactory.MetadataCatalog.ServiceApplicationProxy.GetMethodInstanceById(id, performErrorCheck: false, base.MaterializerFactory.MetadataCatalog.PartitionId);
	}
}
