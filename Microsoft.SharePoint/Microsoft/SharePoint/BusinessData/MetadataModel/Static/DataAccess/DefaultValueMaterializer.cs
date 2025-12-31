using System.Collections;
using System.Collections.Specialized;
using System.Globalization;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.Administration;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.SharedService;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Static.DataAccess;

internal class DefaultValueMaterializer : IDefaultValueMaterializer
{
	private uint cacheInvalidateStamp;

	private MaterializerFactory materializerFactory;

	public uint CacheInvalidationStamp => cacheInvalidateStamp;

	internal DefaultValueMaterializer(MaterializerFactory materializerFactory)
	{
		this.materializerFactory = materializerFactory;
	}

	public void InvalidateCachedRelationships()
	{
		if (cacheInvalidateStamp < uint.MaxValue)
		{
			cacheInvalidateStamp++;
		}
		else
		{
			cacheInvalidateStamp = 0u;
		}
	}

	public IDictionary GetDefaultValuesForTypeDescriptor(uint typeDescriptorId)
	{
		IDictionary dictionary = new HybridDictionary();
		DefaultValueStruct[] array = null;
		try
		{
			array = materializerFactory.MetadataCatalog.ServiceApplicationProxy.GetDefaultValuesForTypeDescriptor(typeDescriptorId, materializerFactory.MetadataCatalog.PartitionId);
		}
		catch (Microsoft.SharePoint.BusinessData.Administration.MetadataObjectNotFoundException ex)
		{
			throw new Microsoft.BusinessData.MetadataModel.MetadataObjectNotFoundException(ex.MetadataObjectType, ex.SearchCriteria, ExceptionHelper.Instance);
		}
		catch (Microsoft.SharePoint.BusinessData.Administration.InvalidMetadataObjectException)
		{
			throw new Microsoft.BusinessData.MetadataModel.InvalidMetadataObjectException(materializerFactory.CreateTypeDescriptorMaterializer().GetById(typeDescriptorId), "DefaultValue", ExceptionHelper.Instance);
		}
		if (array.Length > 15)
		{
			throw new Microsoft.BusinessData.MetadataModel.ExceededMetadataObjectLimitException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DefaultValueMaterializer_cs2"), new object[2] { typeDescriptorId, 15 }));
		}
		for (int i = 0; i < array.Length; i++)
		{
			TypeDescriptor typeDescriptor = (TypeDescriptor)materializerFactory.CreateTypeDescriptorMaterializer().GetById(array[i].TypeDescriptorId);
			dictionary[array[i].MethodInstanceId] = array[i].GetValue(typeDescriptor.GetParameter().TypeReflector, typeDescriptor);
		}
		return dictionary;
	}
}
