using System;
using System.Globalization;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.SharedService;
using Microsoft.SharePoint.BusinessData.SharedService.Structs.ExtensionMethods;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Static.DataAccess;

internal class TypeDescriptorMaterializer : AbstractMaterializer, ITypeDescriptorMaterializer, IMetadataObjectMaterializer, ICachedObjectMaterializer, ICachedRelationshipMaterializer, ICachedMaterializer
{
	protected override int MaxObjectCount => 500000;

	protected override Type InterfaceType => typeof(ITypeDescriptor);

	internal TypeDescriptorMaterializer(MaterializerFactory materializerFactory)
		: base(materializerFactory)
	{
	}

	public uint GetRootTypeDescriptorId(uint parameterId)
	{
		TypeDescriptorStruct rootTypeDescriptorForParameter = base.MaterializerFactory.MetadataCatalog.ServiceApplicationProxy.GetRootTypeDescriptorForParameter(parameterId, base.MaterializerFactory.MetadataCatalog.PartitionId);
		if (rootTypeDescriptorForParameter == null)
		{
			throw new MetadataObjectNotFoundException(InterfaceType, "ParameterId=" + parameterId, ExceptionHelper.Instance);
		}
		TypeDescriptor typeDescriptor = (TypeDescriptor)rootTypeDescriptorForParameter.CreateShell(base.MaterializerFactory.MetadataCatalog);
		rootTypeDescriptorForParameter.GetBuilder().MaterializeInto(typeDescriptor, rootTypeDescriptorForParameter);
		return (uint)typeDescriptor.Id;
	}

	public uint[] GetChildTypeDescriptorIds(uint parentTypeDescriptorId)
	{
		TypeDescriptorStruct[] childTypeDescriptorsForTypeDescriptor = base.MaterializerFactory.MetadataCatalog.ServiceApplicationProxy.GetChildTypeDescriptorsForTypeDescriptor(parentTypeDescriptorId, base.MaterializerFactory.MetadataCatalog.PartitionId);
		if (childTypeDescriptorsForTypeDescriptor.Length > 300)
		{
			throw new ExceededMetadataObjectLimitException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_TypeDescriptorMaterializer_cs0"), new object[2] { 300, InterfaceType.Name }), InterfaceType, 300, ExceptionHelper.Instance);
		}
		ULS.SendTraceTag(962999089u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Queried {0} TypeDescriptor records for TypeDescriptor with Id '{1}'", childTypeDescriptorsForTypeDescriptor.Length, parentTypeDescriptorId);
		uint[] array = new uint[childTypeDescriptorsForTypeDescriptor.Length];
		ProcessRecordSet(array, childTypeDescriptorsForTypeDescriptor);
		ValidateChildTypeDescriptorsForParent(array, parentTypeDescriptorId);
		return array;
	}

	public uint[] GetTypeDescriptorIdsForFilterDescriptor(uint filterDescriptorId)
	{
		TypeDescriptorStruct[] typeDescriptorsForFilterDescriptor = base.MaterializerFactory.MetadataCatalog.ServiceApplicationProxy.GetTypeDescriptorsForFilterDescriptor(filterDescriptorId, base.MaterializerFactory.MetadataCatalog.PartitionId);
		if (typeDescriptorsForFilterDescriptor.Length > 20)
		{
			throw new ExceededMetadataObjectLimitException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_TypeDescriptorMaterializer_cs0"), new object[2] { 300, InterfaceType.Name }), InterfaceType, 300, ExceptionHelper.Instance);
		}
		ULS.SendTraceTag(962999090u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Queried {0} TypeDescriptor records for FilterDescriptor with Id '{1}'", typeDescriptorsForFilterDescriptor.Length, filterDescriptorId);
		uint[] array = new uint[typeDescriptorsForFilterDescriptor.Length];
		ProcessRecordSet(array, typeDescriptorsForFilterDescriptor);
		return array;
	}

	public TypeDescriptorCollection GetTypeDescriptorCollection(uint[] typeDescriptorIds)
	{
		TypeDescriptorCollection typeDescriptorCollection = new TypeDescriptorCollection(typeDescriptorIds.Length);
		AcquireCacheReadLock();
		try
		{
			foreach (uint id in typeDescriptorIds)
			{
				ITypeDescriptor t = (ITypeDescriptor)GetByIdInternal(id);
				typeDescriptorCollection.Add(t);
			}
			return typeDescriptorCollection;
		}
		finally
		{
			ReleaseCacheReadLock();
		}
	}

	protected void ValidateChildTypeDescriptorsForParent(uint[] childTypeDescriptorIds, uint parentTypeDescriptorId)
	{
		IParameter parameter = ((TypeDescriptor)base.MaterializerFactory.CreateTypeDescriptorMaterializer().GetById(parentTypeDescriptorId)).GetParameter();
		AcquireCacheReadLock();
		try
		{
			foreach (uint id in childTypeDescriptorIds)
			{
				TypeDescriptor typeDescriptor = (TypeDescriptor)GetByIdInternal(id);
				if (typeDescriptor.GetParameter().Id != parameter.Id)
				{
					throw new InvalidMetadataObjectException(typeDescriptor, "Parameter", ExceptionHelper.Instance);
				}
			}
		}
		finally
		{
			ReleaseCacheReadLock();
		}
	}

	protected override MetadataObjectStruct LoadMetdataObjectStructFromDatabaseById(uint id)
	{
		return base.MaterializerFactory.MetadataCatalog.ServiceApplicationProxy.GetTypeDescriptorById(id, performErrorCheck: false, base.MaterializerFactory.MetadataCatalog.PartitionId);
	}
}
