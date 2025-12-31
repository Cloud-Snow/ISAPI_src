using System;
using System.Globalization;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataAccess;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Filters are the fundamental way in which the Business Data Catalog captures user (or system) input and plumbs it through to the backend API invocation. FilterDescriptors describe where in a complex series of parameters, a filter value should be inserted. This is accomplished by 'tagging' the TypeDEscriptors representing complex parameters of a Method definition to flag where the insertion should happen. It is important to note that the backend must supply the functionality for filtering; the FilterDescriptors merely form a mechanism to surface this to the end user. FilterDescriptor objects are owned (contained) inside Method objects. They are subsequently referred by TypeDescriptor objects. </summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class FilterDescriptor : MetadataObject
{
	/// <summary>A constant that represents a case-sensitive property name.</summary>
	public const string CaseSensitivePropertyName = "CaseSensitive";

	/// <summary>A constant that represents the default property name.</summary>
	public const string IsDefaultPropertyName = "IsDefault";

	internal const string MethodIdFieldName = "methodId";

	internal const string FilterTypeFieldName = "filterType";

	private static IFilterDescriptorMaterializer filterDescriptorMaterializer = MaterializerFactory.CreateFilterDescriptorMaterializer();

	private static IMethodMaterializer methodMaterializer = MaterializerFactory.CreateMethodMaterializer();

	private static ITypeDescriptorMaterializer typeDescriptorMaterializer = MaterializerFactory.CreateTypeDescriptorMaterializer();

	private static IPropertyMaterializer propertyMaterializer = MaterializerFactory.CreatePropertyMaterializer();

	private object syncRoot1 = new object();

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private Type filterType;

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private uint methodId;

	private uint[] typeDescriptorIds;

	private uint typeDescriptorCacheInvalidationStamp;

	private string systemWildcardCharacter;

	private string systemWildcardCharacterEscapeFormat;

	private uint propertyCacheInvalidationStamp;

	/// <summary>Gets the data type of the filter.</summary>
	/// <returns>The data type of the filter.</returns>
	public Type FilterType => filterType;

	internal FilterDescriptor()
	{
		Initialize();
	}

	/// <summary>Gets a filter given its ID.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.FilterDescriptor" /> object.</returns>
	/// <param name="metadataObjectId"> The ID of the filter.</param>
	public static FilterDescriptor GetById(uint metadataObjectId)
	{
		PortalLog.EnterFunctionTag(925986873u, ULSCat.msoulscat_SPS_BusinessData, "FilterDescriptor.GetById");
		FilterDescriptor result = (FilterDescriptor)filterDescriptorMaterializer.GetById(metadataObjectId);
		PortalLog.LeaveFunctionTag(925986913u, ULSCat.msoulscat_SPS_BusinessData, "FilterDescriptor.GetById");
		return result;
	}

	/// <summary>Gets the method associated with the filter.</summary>
	/// <returns>A Method object.</returns>
	public Method GetMethod()
	{
		PortalLog.EnterFunctionTag(925986914u, ULSCat.msoulscat_SPS_BusinessData, "FilterDescriptor.GetMethod");
		Method result = (Method)methodMaterializer.GetById(methodId);
		PortalLog.LeaveFunctionTag(925986915u, ULSCat.msoulscat_SPS_BusinessData, "FilterDescriptor.GetMethod");
		return result;
	}

	/// <summary>Gets the TypeDescriptor objects associated with the filter.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.TypeDescriptorCollection" /> collection.</returns>
	public TypeDescriptorCollection GetTypeDescriptors()
	{
		PortalLog.EnterFunctionTag(925986916u, ULSCat.msoulscat_SPS_BusinessData, "FilterDescriptor.GetTypeDescriptorCollection");
		if (typeDescriptorIds == null || typeDescriptorCacheInvalidationStamp != typeDescriptorMaterializer.CacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (typeDescriptorIds == null || typeDescriptorCacheInvalidationStamp != typeDescriptorMaterializer.CacheInvalidationStamp)
				{
					typeDescriptorIds = typeDescriptorMaterializer.GetTypeDescriptorIdsForFilterDescriptor(base.Id);
					typeDescriptorCacheInvalidationStamp = typeDescriptorMaterializer.CacheInvalidationStamp;
				}
			}
		}
		TypeDescriptorCollection typeDescriptorCollection = typeDescriptorMaterializer.GetTypeDescriptorCollection(typeDescriptorIds);
		PortalLog.LeaveFunctionTag(925986917u, ULSCat.msoulscat_SPS_BusinessData, "FilterDescriptor.GetTypeDescriptorCollection");
		return typeDescriptorCollection;
	}

	internal string GetSystemWildcardCharacter()
	{
		if (systemWildcardCharacter == null || propertyCacheInvalidationStamp != propertyMaterializer.CacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (systemWildcardCharacter == null || propertyCacheInvalidationStamp != propertyMaterializer.CacheInvalidationStamp)
				{
					systemWildcardCharacter = "*";
					systemWildcardCharacterEscapeFormat = "\\{0}";
					NamedPropertyDictionary namedPropertyDictionary = GetMethod().GetDataClass().GetLobSystem().GetProperties();
					if (namedPropertyDictionary.ContainsKey("WildcardCharacter"))
					{
						systemWildcardCharacter = namedPropertyDictionary["WildcardCharacter"] as string;
					}
					if (namedPropertyDictionary.ContainsKey("WildcardCharacterEscapeFormat"))
					{
						systemWildcardCharacterEscapeFormat = namedPropertyDictionary["WildcardCharacterEscapeFormat"] as string;
					}
					if (string.IsNullOrEmpty(systemWildcardCharacter) || string.IsNullOrEmpty(systemWildcardCharacterEscapeFormat))
					{
						throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_FilterDescriptor_SystemWildcardPropertyError)), GetMethod().GetDataClass().GetLobSystem(), "Properties");
					}
					propertyCacheInvalidationStamp = propertyMaterializer.CacheInvalidationStamp;
				}
			}
		}
		return systemWildcardCharacter;
	}

	internal string GetSystemWildcardCharacterEscapeFormat()
	{
		if (systemWildcardCharacterEscapeFormat == null || propertyCacheInvalidationStamp != propertyMaterializer.CacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (systemWildcardCharacterEscapeFormat == null || propertyCacheInvalidationStamp != propertyMaterializer.CacheInvalidationStamp)
				{
					systemWildcardCharacter = "*";
					systemWildcardCharacterEscapeFormat = "\\{0}";
					NamedPropertyDictionary namedPropertyDictionary = GetMethod().GetDataClass().GetLobSystem().GetProperties();
					if (namedPropertyDictionary.ContainsKey("WildcardCharacterEscapeFormat"))
					{
						systemWildcardCharacterEscapeFormat = namedPropertyDictionary["WildcardCharacterEscapeFormat"] as string;
					}
					if (namedPropertyDictionary.ContainsKey("WildcardCharacter"))
					{
						systemWildcardCharacter = namedPropertyDictionary["WildcardCharacter"] as string;
					}
					if (string.IsNullOrEmpty(systemWildcardCharacter) || string.IsNullOrEmpty(systemWildcardCharacterEscapeFormat))
					{
						throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_FilterDescriptor_SystemWildcardPropertyError)), GetMethod().GetDataClass().GetLobSystem(), "Properties");
					}
					propertyCacheInvalidationStamp = propertyMaterializer.CacheInvalidationStamp;
				}
			}
		}
		return systemWildcardCharacterEscapeFormat;
	}

	/// <summary>Initializes a <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.FilterDescriptor" /> object.</summary>
	protected new void Initialize()
	{
		filterType = null;
		methodId = 0u;
		typeDescriptorIds = null;
		typeDescriptorCacheInvalidationStamp = uint.MaxValue;
	}
}
