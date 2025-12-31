using System;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataAccess;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents a source of business data, business logic, or both. SAP R/3 IDES, Siebel 7.5, and AdventureWorks SQL Server 2000 sample database are examples of LobSystem objects.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class LobSystem : MetadataObject
{
	public const string SystemWildcardCharacterPropertyName = "WildcardCharacter";

	public const string SystemWildcardCharacterEscapeFormatPropertyName = "WildcardCharacterEscapeFormat";

	internal const string LobSystemUtilityTypeFieldName = "lobSystemUtilityType";

	internal const string LobSystemEntityTypeFieldName = "lobSystemEntityType";

	internal const string LobSystemEntityConstructorSharedFieldName = "lobSystemEntityConstructorShared";

	internal const string LobSystemEntityConstructorIndividualFieldName = "lobSystemEntityConstructorIndividual";

	internal const string LobSystemConnectionManagerTypeFieldName = "lobSystemConnectionManagerType";

	private static ILobSystemMaterializer lobSystemMaterializer = MaterializerFactory.CreateLobSystemMaterializer();

	private static ILobSystemInstanceMaterializer lobSystemInstanceMaterializer = MaterializerFactory.CreateLobSystemInstanceMaterializer();

	private static IDataClassMaterializer dataClassMaterializer = MaterializerFactory.CreateDataClassMaterializer();

	private static IEntityMaterializer entityMaterializer = MaterializerFactory.CreateEntityMaterializer();

	private object syncRoot1 = new object();

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private Type lobSystemUtilityType;

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private Type lobSystemEntityType;

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private Type lobSystemConnectionManagerType;

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private ConstructorInfo lobSystemEntityConstructorShared;

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private ConstructorInfo lobSystemEntityConstructorIndividual;

	private uint[] lobSystemInstanceIds;

	private uint lobSystemInstanceCacheInvalidationStamp;

	private uint[] dataClassIds;

	private uint dataClassCacheInvalidationStamp;

	private uint[] entityIds;

	private uint entityCacheInvalidationStamp;

	/// <summary>Specifies whether the business application's connection manager is of type Web Service or database.</summary>
	/// <returns>A string containing Microsoft.Office.Server.ApplicationRegistry.SystemSpecific.WebService.WebServiceConnectionManager or Microsoft.Office.Server.ApplicationRegistry.SystemSpecific.Database.DatabaseConnectionManager.</returns>
	public Type ConnectionManagerType => lobSystemConnectionManagerType;

	/// <summary>Specifies whether the business application's system utility is of type Web Service or database.</summary>
	/// <returns>A string containing Microsoft.Office.Server.ApplicationRegistry.SystemSpecific.WebService.WebServiceSystemUtility or Microsoft.Office.Server.ApplicationRegistry.SystemSpecific.Database.DatabaseSystemUtility.</returns>
	public Type SystemUtilityType => lobSystemUtilityType;

	/// <summary>Specifies whether the business application's entity instance is of type Web Service or database.</summary>
	/// <returns>A string containing Microsoft.Office.Server.ApplicationRegistry.SystemSpecific.WebService.WebServiceSystemUtility or Microsoft.Office.Server.ApplicationRegistry.SystemSpecific.Database.DatabaseSystemUtility.</returns>
	public Type SystemEntityType => lobSystemEntityType;

	public ConstructorInfo SystemEntityConstructor => lobSystemEntityConstructorShared;

	public ConstructorInfo SystemEntityConstructorIndividual => lobSystemEntityConstructorIndividual;

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystem" /> object given its ID.</summary>
	/// <returns>An LobSystem object.</returns>
	/// <param name="metadataObjectId">The ID of the metadata object.</param>
	public static LobSystem GetById(uint metadataObjectId)
	{
		PortalLog.EnterFunctionTag(925986922u, ULSCat.msoulscat_SPS_BusinessData, "LobSystem.GetById");
		LobSystem result = (LobSystem)lobSystemMaterializer.GetById(metadataObjectId);
		PortalLog.LeaveFunctionTag(925986923u, ULSCat.msoulscat_SPS_BusinessData, "LobSystem.GetById");
		return result;
	}

	internal LobSystem()
	{
		Initialize();
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance" /> objects that belong to this <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystem" /> instance.</summary>
	/// <returns>A list of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance" /> objects.</returns>
	public NamedLobSystemInstanceDictionary GetLobSystemInstances()
	{
		PortalLog.EnterFunctionTag(925986924u, ULSCat.msoulscat_SPS_BusinessData, "LobSystem.GetLobSystemInstances");
		if (lobSystemInstanceIds == null || lobSystemInstanceCacheInvalidationStamp != lobSystemInstanceMaterializer.CacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (lobSystemInstanceIds == null || lobSystemInstanceCacheInvalidationStamp != lobSystemInstanceMaterializer.CacheInvalidationStamp)
				{
					lobSystemInstanceIds = lobSystemInstanceMaterializer.GetLobSystemInstanceIdsForSystem(base.Id);
					lobSystemInstanceCacheInvalidationStamp = lobSystemInstanceMaterializer.CacheInvalidationStamp;
				}
			}
		}
		NamedLobSystemInstanceDictionary namedLobSystemInstanceDictionary = lobSystemInstanceMaterializer.GetNamedLobSystemInstanceDictionary(lobSystemInstanceIds);
		PortalLog.LeaveFunctionTag(925986925u, ULSCat.msoulscat_SPS_BusinessData, "LobSystem.GetLobSystemInstances");
		return namedLobSystemInstanceDictionary;
	}

	/// <summary>Gets the data classes associated with this <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystem" /> object.</summary>
	/// <returns>A list of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataClass" /> objects.</returns>
	public NamedDataClassDictionary GetDataClasses()
	{
		PortalLog.EnterFunctionTag(925986926u, ULSCat.msoulscat_SPS_BusinessData, "LobSystem.GetNamedDataClassDictionary");
		if (dataClassIds == null || dataClassCacheInvalidationStamp != dataClassMaterializer.CacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (dataClassIds == null || dataClassCacheInvalidationStamp != dataClassMaterializer.CacheInvalidationStamp)
				{
					dataClassIds = dataClassMaterializer.GetDataClassIdsForSystem(base.Id);
					dataClassCacheInvalidationStamp = dataClassMaterializer.CacheInvalidationStamp;
				}
			}
		}
		NamedDataClassDictionary namedDataClassDictionary = dataClassMaterializer.GetNamedDataClassDictionary(dataClassIds);
		PortalLog.LeaveFunctionTag(925986927u, ULSCat.msoulscat_SPS_BusinessData, "LobSystem.GetNamedDataClassDictionary");
		return namedDataClassDictionary;
	}

	/// <summary>Gets the entities defined in the <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystem" /> object.</summary>
	/// <returns>A list of entities.</returns>
	public NamedEntityDictionary GetEntities()
	{
		PortalLog.EnterFunctionTag(925986928u, ULSCat.msoulscat_SPS_BusinessData, "LobSystem.GetNamedEntityDictionary");
		if (entityIds == null || entityCacheInvalidationStamp != entityMaterializer.CacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (entityIds == null || entityCacheInvalidationStamp != entityMaterializer.CacheInvalidationStamp)
				{
					entityIds = entityMaterializer.GetEntityIdsForSystem(base.Id);
					entityCacheInvalidationStamp = entityMaterializer.CacheInvalidationStamp;
				}
			}
		}
		NamedEntityDictionary namedEntityDictionary = entityMaterializer.GetNamedEntityDictionary(entityIds);
		PortalLog.LeaveFunctionTag(925986929u, ULSCat.msoulscat_SPS_BusinessData, "LobSystem.GetNamedEntityDictionary");
		return namedEntityDictionary;
	}

	/// <summary>Initializes an <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystem" /> object.</summary>
	protected new void Initialize()
	{
		lobSystemConnectionManagerType = null;
		lobSystemEntityType = null;
		lobSystemEntityConstructorShared = null;
		lobSystemEntityConstructorIndividual = null;
		lobSystemUtilityType = null;
		lobSystemInstanceIds = null;
		lobSystemInstanceCacheInvalidationStamp = uint.MaxValue;
		dataClassIds = null;
		dataClassCacheInvalidationStamp = uint.MaxValue;
		entityIds = null;
		entityCacheInvalidationStamp = uint.MaxValue;
	}
}
