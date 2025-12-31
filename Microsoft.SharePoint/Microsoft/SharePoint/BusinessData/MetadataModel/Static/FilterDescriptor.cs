using System;
using System.Globalization;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.MetadataModel.Static.DataAccess;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Static;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class FilterDescriptor : MetadataObject, IFilterDescriptor, IMetadataObject, IMetadataStruct, IFilterDescriptorInternal
{
	internal const string MethodFieldName = "method";

	internal const string FilterImplTypeFieldName = "filterImplType";

	internal const string FilterTypeFieldName = "filterType";

	internal const string FilterFieldFieldName = "filterField";

	private object syncRoot1 = new object();

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private Type filterImplType;

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private FilterType filterType;

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private string filterField;

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private Method method;

	private uint methodObjectCacheInvalidationStamp;

	private Microsoft.SharePoint.BusinessData.MetadataModel.Collections.TypeDescriptorCollection typeDescriptors;

	private uint typeDescriptorRelationshipCacheInvalidationStamp;

	private uint typeDescriptorObjectCacheInvalidationStamp;

	private string systemWildcardCharacter;

	private string systemWildcardCharacterEscapeFormat;

	private uint propertyCacheInvalidationStamp;

	public Type FilterType => filterImplType;

	public FilterType Type => filterType;

	public string FilterField => filterField;

	internal FilterDescriptor(DatabaseBackedMetadataCatalog metadataCatalog)
		: base(metadataCatalog)
	{
		Initialize();
	}

	internal static FilterDescriptor GetById(uint metadataObjectId, MaterializerFactory materializerFactory)
	{
		return (FilterDescriptor)materializerFactory.CreateFilterDescriptorMaterializer().GetById(metadataObjectId);
	}

	public IMethod GetMethod()
	{
		IMethodMaterializer methodMaterializer = base.MaterializerFactory.CreateMethodMaterializer();
		if (methodObjectCacheInvalidationStamp != methodMaterializer.ObjectCacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (methodObjectCacheInvalidationStamp != methodMaterializer.ObjectCacheInvalidationStamp)
				{
					method = (Method)methodMaterializer.GetById(Convert.ToUInt32(method.Id));
					methodObjectCacheInvalidationStamp = methodMaterializer.ObjectCacheInvalidationStamp;
				}
			}
		}
		return method;
	}

	public ITypeDescriptorCollection GetTypeDescriptors()
	{
		uint[] array = null;
		ITypeDescriptorMaterializer typeDescriptorMaterializer = base.MaterializerFactory.CreateTypeDescriptorMaterializer();
		if (typeDescriptors == null || typeDescriptorRelationshipCacheInvalidationStamp != typeDescriptorMaterializer.RelationshipCacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (typeDescriptors == null || typeDescriptorRelationshipCacheInvalidationStamp != typeDescriptorMaterializer.RelationshipCacheInvalidationStamp)
				{
					array = typeDescriptorMaterializer.GetTypeDescriptorIdsForFilterDescriptor((uint)base.Id);
					typeDescriptorRelationshipCacheInvalidationStamp = typeDescriptorMaterializer.RelationshipCacheInvalidationStamp;
					typeDescriptors = null;
				}
			}
		}
		if (typeDescriptors == null || typeDescriptorObjectCacheInvalidationStamp != typeDescriptorMaterializer.ObjectCacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (typeDescriptors == null || typeDescriptorObjectCacheInvalidationStamp != typeDescriptorMaterializer.ObjectCacheInvalidationStamp)
				{
					if (array == null)
					{
						array = typeDescriptorMaterializer.GetTypeDescriptorIdsForFilterDescriptor((uint)base.Id);
					}
					typeDescriptors = typeDescriptorMaterializer.GetTypeDescriptorCollection(array);
					typeDescriptorObjectCacheInvalidationStamp = typeDescriptorMaterializer.ObjectCacheInvalidationStamp;
				}
			}
		}
		return typeDescriptors;
	}

	internal string GetSystemWildcardCharacter()
	{
		IPropertyMaterializer propertyMaterializer = base.MaterializerFactory.CreatePropertyMaterializer();
		if (systemWildcardCharacter == null || propertyCacheInvalidationStamp != propertyMaterializer.RelationshipCacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (systemWildcardCharacter == null || propertyCacheInvalidationStamp != propertyMaterializer.RelationshipCacheInvalidationStamp)
				{
					systemWildcardCharacter = "*";
					systemWildcardCharacterEscapeFormat = "\\{0}";
					INamedPropertyDictionary namedPropertyDictionary = GetMethod().GetDataClass().GetLobSystem().GetProperties();
					if (namedPropertyDictionary.ContainsKey("WildcardCharacter"))
					{
						systemWildcardCharacter = namedPropertyDictionary["WildcardCharacter"] as string;
						systemWildcardCharacter = systemWildcardCharacter.Trim();
					}
					if (namedPropertyDictionary.ContainsKey("WildcardCharacterEscapeFormat"))
					{
						systemWildcardCharacterEscapeFormat = namedPropertyDictionary["WildcardCharacterEscapeFormat"] as string;
						systemWildcardCharacterEscapeFormat = systemWildcardCharacterEscapeFormat.Trim();
					}
					if (string.IsNullOrEmpty(systemWildcardCharacter) || string.IsNullOrEmpty(systemWildcardCharacterEscapeFormat))
					{
						throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FilterDescriptor_SystemWildcardPropertyError")), GetMethod().GetDataClass().GetLobSystem(), "Properties", ExceptionHelper.Instance);
					}
					propertyCacheInvalidationStamp = propertyMaterializer.RelationshipCacheInvalidationStamp;
				}
			}
		}
		return systemWildcardCharacter;
	}

	internal string GetSystemWildcardCharacterEscapeFormat()
	{
		IPropertyMaterializer propertyMaterializer = base.MaterializerFactory.CreatePropertyMaterializer();
		if (systemWildcardCharacterEscapeFormat == null || propertyCacheInvalidationStamp != propertyMaterializer.RelationshipCacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (systemWildcardCharacterEscapeFormat == null || propertyCacheInvalidationStamp != propertyMaterializer.RelationshipCacheInvalidationStamp)
				{
					systemWildcardCharacter = "*";
					systemWildcardCharacterEscapeFormat = "\\{0}";
					INamedPropertyDictionary namedPropertyDictionary = GetMethod().GetDataClass().GetLobSystem().GetProperties();
					if (namedPropertyDictionary.ContainsKey("WildcardCharacterEscapeFormat"))
					{
						systemWildcardCharacterEscapeFormat = namedPropertyDictionary["WildcardCharacterEscapeFormat"] as string;
						systemWildcardCharacterEscapeFormat = systemWildcardCharacterEscapeFormat.Trim();
					}
					if (namedPropertyDictionary.ContainsKey("WildcardCharacter"))
					{
						systemWildcardCharacter = namedPropertyDictionary["WildcardCharacter"] as string;
						systemWildcardCharacter = systemWildcardCharacter.Trim();
					}
					if (string.IsNullOrEmpty(systemWildcardCharacter) || string.IsNullOrEmpty(systemWildcardCharacterEscapeFormat))
					{
						throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FilterDescriptor_SystemWildcardPropertyError")), GetMethod().GetDataClass().GetLobSystem(), "Properties", ExceptionHelper.Instance);
					}
					propertyCacheInvalidationStamp = propertyMaterializer.RelationshipCacheInvalidationStamp;
				}
			}
		}
		return systemWildcardCharacterEscapeFormat;
	}

	protected new void Initialize()
	{
		filterImplType = null;
		filterType = (FilterType)0;
		filterField = null;
		method = null;
		methodObjectCacheInvalidationStamp = uint.MaxValue;
		typeDescriptors = null;
		typeDescriptorRelationshipCacheInvalidationStamp = uint.MaxValue;
		typeDescriptorObjectCacheInvalidationStamp = uint.MaxValue;
	}

	string IFilterDescriptorInternal.GetSystemWildcardCharacter()
	{
		string result = "*";
		INamedPropertyDictionary namedPropertyDictionary = GetMethod().GetDataClass().GetLobSystem().GetProperties();
		if (namedPropertyDictionary.ContainsKey("WildcardCharacter"))
		{
			result = namedPropertyDictionary["WildcardCharacter"] as string;
		}
		return result;
	}

	string IFilterDescriptorInternal.GetSystemWildcardCharacterEscapeFormat()
	{
		string result = "\\{0}";
		INamedPropertyDictionary namedPropertyDictionary = GetMethod().GetDataClass().GetLobSystem().GetProperties();
		if (namedPropertyDictionary.ContainsKey("WildcardCharacterEscapeFormat"))
		{
			result = namedPropertyDictionary["WildcardCharacterEscapeFormat"] as string;
		}
		return result;
	}
}
