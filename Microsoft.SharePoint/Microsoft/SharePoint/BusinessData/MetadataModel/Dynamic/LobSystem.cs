using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Security.Permissions;
using System.Xml;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Parser;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.SystemSpecific.Db;
using Microsoft.SharePoint.BusinessData.SystemSpecific.DotNetAssembly;
using Microsoft.SharePoint.BusinessData.SystemSpecific.OData;
using Microsoft.SharePoint.BusinessData.SystemSpecific.Wcf;
using Microsoft.SharePoint.BusinessData.SystemSpecific.WebService;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class LobSystem : MetadataObject, ILobSystem, IMetadataObject, ILobSystemStruct, IMetadataStruct, IParseContextLobSystem, IParseContextMetadataObject, ICompositeAssemblyProvider, IScopedNameProvider
{
	private IMetadataCatalog catalog;

	private Type connectionManagerType;

	private Type systemUtilityType;

	private SystemType systemType;

	private NamedLobSystemInstanceDictionary lobSystemInstances;

	private NamespacedDataClassDictionaryDictionary dataClasses;

	private NamespacedEntityDictionaryDictionary entities;

	internal static RuntimeTypeHandle TypeHandle = typeof(LobSystem).TypeHandle;

	string IScopedNameProvider.ScopedName
	{
		get
		{
			if (Catalog is FileBackedMetadataCatalog fileBackedMetadataCatalog && fileBackedMetadataCatalog.AppWebId != Guid.Empty)
			{
				return fileBackedMetadataCatalog.AppWebId.ToString() + base.Name + fileBackedMetadataCatalog.AppBdcModelVersion.ToString(CultureInfo.InvariantCulture);
			}
			return base.Name;
		}
	}

	public IMetadataCatalog Catalog => catalog;

	public Type ConnectionManagerType
	{
		get
		{
			if (connectionManagerType == null)
			{
				switch (SystemType)
				{
				case SystemType.Database:
					connectionManagerType = typeof(DbConnectionManager);
					break;
				case SystemType.DotNetAssembly:
					connectionManagerType = typeof(DotNetAssemblyConnectionManager);
					break;
				case SystemType.WebService:
					connectionManagerType = typeof(WebServiceConnectionManager);
					break;
				case SystemType.Custom:
					connectionManagerType = GetCustomConnectionManagerType();
					break;
				case SystemType.Wcf:
					connectionManagerType = typeof(WcfConnectionManager);
					break;
				case SystemType.OData:
					connectionManagerType = typeof(ODataConnectionManager);
					break;
				}
			}
			return connectionManagerType;
		}
	}

	public Type SystemUtilityType
	{
		get
		{
			if (systemUtilityType == null)
			{
				switch (SystemType)
				{
				case SystemType.Database:
					systemUtilityType = typeof(DbSystemUtility);
					break;
				case SystemType.DotNetAssembly:
					systemUtilityType = typeof(DotNetAssemblySystemUtility);
					break;
				case SystemType.WebService:
					systemUtilityType = typeof(WebServiceSystemUtility);
					break;
				case SystemType.Wcf:
					systemUtilityType = typeof(WcfSystemUtility);
					break;
				case SystemType.OData:
					systemUtilityType = typeof(ODataSystemUtility);
					break;
				case SystemType.Custom:
					systemUtilityType = GetCustomSystemUtilityType();
					break;
				}
			}
			return systemUtilityType;
		}
	}

	public SystemType SystemType => systemType;

	internal LobSystem(string name, IDynamicMetadataProvider provider, SystemType type, IMetadataCatalog metadataCatalog)
		: base(name, provider)
	{
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		systemType = type;
		catalog = metadataCatalog;
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	CompositeAssembly ICompositeAssemblyProvider.GetCompositeAssembly()
	{
		using (new SPMonitoredScope("Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.LobSystem.GetCompositeAssembly:  SystemUtilityType : " + SystemUtilityType))
		{
			if (Activator.CreateInstance(SystemUtilityType) is ISystemProxyGenerator systemProxyGenerator)
			{
				byte[] array = BdcEventBroker.Instance.NotifyOnPreGenerateProxyAssembly(this, Catalog);
				ProxyGenerationResult proxyGenerationResult = null;
				if (array != null)
				{
					proxyGenerationResult = new ProxyGenerationResult();
					proxyGenerationResult.CompiledBytes = array;
				}
				else
				{
					proxyGenerationResult = systemProxyGenerator.GenerateProxyAssembly(this, GetProperties());
				}
				if (proxyGenerationResult.CompiledBytes != null)
				{
					BdcEventBroker.Instance.NotifyOnPostGenerateProxyAssembly(proxyGenerationResult.CompiledBytes, this, Catalog);
				}
				if (!proxyGenerationResult.IsValid)
				{
					throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ProxyAssemblyCache_cs2"), new object[1] { base.Name }));
				}
				if (proxyGenerationResult.CompiledBytes != null)
				{
					return CompositeAssembly.CreateCompositeAssembly(this, proxyGenerationResult);
				}
				return new CompositeAssembly(proxyGenerationResult.Assembly);
			}
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ProxyAssemblyCache_cs2"), new object[1] { base.Name }));
		}
	}

	public INamedLobSystemInstanceDictionary GetLobSystemInstances()
	{
		if (lobSystemInstances == null)
		{
			if (base.DynamicMetadataProvider != null)
			{
				lobSystemInstances = base.DynamicMetadataProvider.GetLobSystemInstances(this);
			}
			else
			{
				lobSystemInstances = new NamedLobSystemInstanceDictionary();
			}
		}
		return lobSystemInstances;
	}

	public INamespacedDataClassDictionaryDictionary GetDataClasses()
	{
		if (dataClasses == null)
		{
			if (base.DynamicMetadataProvider != null)
			{
				dataClasses = base.DynamicMetadataProvider.GetDataClasses(this);
			}
			else
			{
				dataClasses = new NamespacedDataClassDictionaryDictionary();
			}
		}
		return dataClasses;
	}

	public INamespacedEntityDictionaryDictionary GetEntities()
	{
		if (entities == null)
		{
			if (base.DynamicMetadataProvider != null)
			{
				entities = base.DynamicMetadataProvider.GetEntities(this);
			}
			else
			{
				entities = new NamespacedEntityDictionaryDictionary();
			}
		}
		return entities;
	}

	private Type GetCustomSystemUtilityType()
	{
		Type type;
		try
		{
			object value = null;
			if (!GetProperties().TryGetValue("SystemUtilityTypeName", out value))
			{
				throw new MissingMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_LobSystemAdmin_MissingCustomSystemUtilityTypeNameProperty"), new object[1] { base.Name }));
			}
			string text = value as string;
			if (string.IsNullOrEmpty(text))
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_LobSystemAdmin_InvalidCustomSystemUtilityTypeNameProperty"), new object[1] { base.Name }));
			}
			type = Type.GetType(text, throwOnError: true);
		}
		catch (TypeLoadException innerException)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_LobSystemAdmin_TypeLoad"), "systemUtilityTypeName", innerException);
		}
		catch (FileNotFoundException innerException2)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_LobSystemAdmin_TypeFileNotFound"), "systemUtilityTypeName", innerException2);
		}
		catch (FileLoadException innerException3)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_LobSystemAdmin_TypeFileLoad"), "systemUtilityTypeName", innerException3);
		}
		if (!typeof(ISystemUtility).IsAssignableFrom(type))
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_LobSystemAdmin_BadSubclassSysUtil"), "systemUtilityTypeName");
		}
		return type;
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	private Type GetCustomConnectionManagerType()
	{
		Type customSystemUtilityType = GetCustomSystemUtilityType();
		Type result = typeof(NullConnectionManager);
		ISystemUtility systemUtility = null;
		try
		{
			systemUtility = Activator.CreateInstance(customSystemUtilityType) as ISystemUtility;
		}
		catch (TargetInvocationException ex)
		{
			ULS.SendTraceTag(963997814u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Unable to instantiate System Utility of Type '{0}'", SystemUtilityType);
			Exception ex2 = ex;
			int num = 1;
			while (ex2 != null)
			{
				ULS.SendTraceTag(963997815u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Inner exception {0} : ", num);
				ULS.SendTraceTag(963997816u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex2.ToString());
				ex2 = ex2.InnerException;
				num++;
			}
			throw;
		}
		if (systemUtility.DefaultConnectionManager != null)
		{
			result = systemUtility.DefaultConnectionManager.GetType();
		}
		return result;
	}

	internal static LobSystem ReadXml(XmlReader xmlReader, ParseContext parseContext, PackageContents packageContents, IMetadataCatalog metadataCatalog)
	{
		if (xmlReader == null)
		{
			throw new ArgumentNullException("xmlReader");
		}
		if (parseContext == null)
		{
			throw new ArgumentNullException("parseContext");
		}
		if (metadataCatalog == null)
		{
			throw new ArgumentNullException("metadataCatalog");
		}
		if ((packageContents & PackageContents.Model) != PackageContents.Model)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_ReadXml_NeedsModel"), "packageContents");
		}
		bool duplicateLobDetected = false;
		return LobSystemParser.ReadXml(xmlReader, parseContext, packageContents, delegate(string name, string displayName, bool isCached, SystemType type)
		{
			LobSystem lobSystem = new LobSystem(name, null, type, metadataCatalog);
			lobSystem.SetDefaultDisplayName((displayName != null) ? displayName : name);
			return lobSystem;
		}, delegate(LobSystem lobSystem, string unused)
		{
			lobSystem.ReadResources(xmlReader, parseContext, packageContents);
			return true;
		}, (string name) => (LobSystem)metadataCatalog.GetLobSystem(name), delegate(LobSystem lobSystem)
		{
			LobSystemInstance lobSystemInstance = LobSystemInstance.ReadXml(xmlReader, parseContext, lobSystem, packageContents, metadataCatalog);
			if (!lobSystem.AddLobSystemInstance(lobSystemInstance))
			{
				parseContext.AddError(string.Format(CultureInfo.CurrentCulture, "Not adding LobSystemInstance with Name '{0}' to LobSystem '{1}' as a similarly named version is already present.", new object[2]
				{
					lobSystemInstance.Name,
					lobSystemInstance.GetLobSystem().Name
				}));
			}
			BdcEventBroker.Instance.NotifyDynamicMetadataObjectCreation(lobSystemInstance.GetType(), lobSystemInstance, parseContext, metadataCatalog);
			return lobSystemInstance;
		}, delegate(LobSystem lobSystem)
		{
			Entity entity = Entity.ReadXml(xmlReader, parseContext, lobSystem, packageContents, metadataCatalog);
			lobSystem.AddDataClass(entity);
			if (!lobSystem.AddEntity(entity))
			{
				parseContext.AddError(string.Format(CultureInfo.CurrentCulture, "Not adding Entity with Namespace '{0}', Name '{1}' and Version '{2}' to LobSystem '{3}' as the same, or a more recent version is already present.", entity.Namespace, entity.Name, entity.Version, entity.GetLobSystem().Name));
			}
			else
			{
				BdcEventBroker.Instance.NotifyDynamicMetadataObjectCreation(entity.GetType(), entity, parseContext, metadataCatalog);
			}
			return entity;
		}, null, sliced: false, out duplicateLobDetected);
	}

	internal static LobSystem MergeXml(XmlReader xmlReader, ParseContext parseContext, PackageContents packageContents, IMetadataCatalog metadataCatalog)
	{
		if (xmlReader == null)
		{
			throw new ArgumentNullException("xmlReader");
		}
		if (parseContext == null)
		{
			throw new ArgumentNullException("parseContext");
		}
		if (metadataCatalog == null)
		{
			throw new ArgumentNullException("metadataCatalog");
		}
		if ((packageContents & PackageContents.Model) == PackageContents.Model)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_MergeXml_CannotHaveModel"), "packageContents");
		}
		return LobSystemParser.MergeXml(xmlReader, parseContext, packageContents, (string name) => (LobSystem)metadataCatalog.GetLobSystem(name), delegate(LobSystem lobSystem)
		{
			lobSystem.ReadResources(xmlReader, parseContext, packageContents);
		}, (LobSystem lobSystem) => LobSystemInstance.MergeXml(xmlReader, parseContext, lobSystem, packageContents, metadataCatalog), (LobSystem lobSystem) => Entity.MergeXml(xmlReader, parseContext, lobSystem, packageContents, metadataCatalog));
	}

	protected override void ReadResources(XmlReader xmlReader, ParseContext parseContext, PackageContents packageContents)
	{
		base.ReadResources(xmlReader, parseContext, packageContents);
		base.ReadXmlSecurity(xmlReader, parseContext, commit: true);
	}

	internal bool AddDataClass(DataClass dataClass)
	{
		NamespacedDataClassDictionaryDictionary namespacedDataClassDictionaryDictionary = GetDataClasses() as NamespacedDataClassDictionaryDictionary;
		if (namespacedDataClassDictionaryDictionary == null)
		{
			if (dataClasses != null)
			{
				namespacedDataClassDictionaryDictionary = new NamespacedDataClassDictionaryDictionary(dataClasses.Count);
				foreach (KeyValuePair<string, INamedDataClassDictionary> dataClass2 in dataClasses)
				{
					namespacedDataClassDictionaryDictionary.Set(dataClass2.Key, dataClass2.Value);
				}
			}
			else
			{
				namespacedDataClassDictionaryDictionary = new NamespacedDataClassDictionaryDictionary();
			}
			dataClasses = namespacedDataClassDictionaryDictionary;
		}
		NamedDataClassDictionary namedDataClassDictionary = null;
		if (!namespacedDataClassDictionaryDictionary.ContainsKey(dataClass.Namespace))
		{
			namedDataClassDictionary = new NamedDataClassDictionary();
			namespacedDataClassDictionaryDictionary.Set(dataClass.Namespace, namedDataClassDictionary);
		}
		else
		{
			namedDataClassDictionary = namespacedDataClassDictionaryDictionary[dataClass.Namespace] as NamedDataClassDictionary;
			if (namedDataClassDictionary == null)
			{
				INamedDataClassDictionary value = null;
				namespacedDataClassDictionaryDictionary.TryGetValue(dataClass.Namespace, out value);
				if (value != null)
				{
					namedDataClassDictionary = new NamedDataClassDictionary(value.Count);
					foreach (KeyValuePair<string, IDataClass> item in value)
					{
						namedDataClassDictionary.Set(item.Key, item.Value);
					}
				}
				else
				{
					namedDataClassDictionary = new NamedDataClassDictionary();
				}
				namespacedDataClassDictionaryDictionary.Set(dataClass.Namespace, namedDataClassDictionary);
			}
		}
		IDataClass value2 = null;
		namedDataClassDictionary.TryGetValue(dataClass.Name, out value2);
		if (value2 != null && value2.Version.CompareTo(dataClass.Version) >= 0)
		{
			return false;
		}
		namedDataClassDictionary.Set(dataClass.Name, dataClass);
		return true;
	}

	internal bool AddEntity(Entity entity)
	{
		NamespacedEntityDictionaryDictionary namespacedEntityDictionaryDictionary = GetEntities() as NamespacedEntityDictionaryDictionary;
		if (namespacedEntityDictionaryDictionary == null)
		{
			if (entities != null)
			{
				namespacedEntityDictionaryDictionary = new NamespacedEntityDictionaryDictionary(entities.Count);
				foreach (KeyValuePair<string, INamedEntityDictionary> entity2 in entities)
				{
					namespacedEntityDictionaryDictionary.Set(entity2.Key, entity2.Value);
				}
			}
			else
			{
				namespacedEntityDictionaryDictionary = new NamespacedEntityDictionaryDictionary();
			}
			entities = namespacedEntityDictionaryDictionary;
		}
		NamedEntityDictionary namedEntityDictionary = null;
		if (!namespacedEntityDictionaryDictionary.ContainsKey(entity.Namespace))
		{
			namedEntityDictionary = new NamedEntityDictionary();
			namespacedEntityDictionaryDictionary.Set(entity.Namespace, namedEntityDictionary);
		}
		else
		{
			namedEntityDictionary = namespacedEntityDictionaryDictionary[entity.Namespace] as NamedEntityDictionary;
			if (namedEntityDictionary == null)
			{
				INamedEntityDictionary value = null;
				namespacedEntityDictionaryDictionary.TryGetValue(entity.Namespace, out value);
				if (value != null)
				{
					namedEntityDictionary = new NamedEntityDictionary(value.Count);
					foreach (KeyValuePair<string, IEntity> item in value)
					{
						namedEntityDictionary.Set(item.Key, item.Value);
					}
				}
				else
				{
					namedEntityDictionary = new NamedEntityDictionary();
				}
				namespacedEntityDictionaryDictionary.Set(entity.Namespace, namedEntityDictionary);
			}
		}
		IEntity value2 = null;
		namedEntityDictionary.TryGetValue(entity.Name, out value2);
		if (value2 != null && value2.Version.CompareTo(entity.Version) >= 0)
		{
			return false;
		}
		namedEntityDictionary.Set(entity.Name, entity);
		return true;
	}

	private bool AddLobSystemInstance(LobSystemInstance lsi)
	{
		NamedLobSystemInstanceDictionary namedLobSystemInstanceDictionary = GetLobSystemInstances() as NamedLobSystemInstanceDictionary;
		if (namedLobSystemInstanceDictionary == null)
		{
			if (lobSystemInstances != null)
			{
				namedLobSystemInstanceDictionary = new NamedLobSystemInstanceDictionary(lobSystemInstances.Count);
				foreach (KeyValuePair<string, ILobSystemInstance> lobSystemInstance in lobSystemInstances)
				{
					namedLobSystemInstanceDictionary.Set(lobSystemInstance.Key, lobSystemInstance.Value);
				}
			}
			else
			{
				namedLobSystemInstanceDictionary = new NamedLobSystemInstanceDictionary();
			}
			lobSystemInstances = namedLobSystemInstanceDictionary;
		}
		if (!namedLobSystemInstanceDictionary.ContainsKey(lsi.Name))
		{
			namedLobSystemInstanceDictionary.Set(lsi.Name, lsi);
			return true;
		}
		return false;
	}
}
