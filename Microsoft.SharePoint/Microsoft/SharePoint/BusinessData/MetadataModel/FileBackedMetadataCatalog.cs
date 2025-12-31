using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;
using System.Xml.Schema;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.Infrastructure.Throttle;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic;
using Microsoft.SharePoint.BusinessData.Parser;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.SharedService;
using Microsoft.SharePoint.BusinessData.SystemSpecific;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Lifecycle;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.BusinessData.MetadataModel;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class FileBackedMetadataCatalog : MarshalByRefObject, IMetadataCatalog, IDisposable
{
	private const string RegKeyValueOfficeClientPath = "Path";

	private const string BdcMetadataSchemaFile = "BDCMetadata.xsd";

	private const string BdcMetadataResourceSchemaFile = "BDCMetadataResource.xsd";

	private static XmlSchemaSet metadataPackageSchemaSet;

	private static XmlSchemaSet metadataResourcePackageSchemaSet;

	private bool disposed;

	private IDictionary<string, IDictionary<string, Pair<Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity, SortedDictionary<Version, Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity>>>> entities = new Dictionary<string, IDictionary<string, Pair<Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity, SortedDictionary<Version, Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity>>>>();

	private NamedLobSystemDictionary lobSystems = new NamedLobSystemDictionary();

	private IDictionary<string, Model> models = new Dictionary<string, Model>(5);

	private ILoadController loadController;

	internal SPAppInstance AppInstance { get; private set; }

	internal Guid AppWebId { get; private set; }

	internal int AppBdcModelVersion { get; set; }

	public IRuntimeHelper Helper => RuntimeHelper.Instance;

	public IExecutionContext CurrentExecutionContext => Microsoft.SharePoint.BusinessData.Runtime.ExecutionContext.Current;

	public FileBackedMetadataCatalog()
	{
		Initialize();
	}

	public FileBackedMetadataCatalog(SPWeb parentWeb)
		: this()
	{
		if (parentWeb.IsAppWeb)
		{
			AppInstance = SprocWrappers.GetAppInstanceById(parentWeb.Site.SqlSession, parentWeb.Site.ID, parentWeb.ParentWebId, parentWeb.AppInstanceId, Thread.CurrentThread.CurrentUICulture.LCID);
			AppWebId = parentWeb.ID;
		}
	}

	~FileBackedMetadataCatalog()
	{
		Dispose(disposing: false);
	}

	public void SubscribeOnPreGenerateProxyAssemblyBytes(OnPreGenerateProxyAssemblyBytes onPreGenerateProxyAssemblyBytesDelegate)
	{
		BdcEventBroker.Instance.SubscribeOnPreGenerateProxyAssembly(onPreGenerateProxyAssemblyBytesDelegate, this);
	}

	public void SubscribeOnPostGenerateProxyAssemblyBytes(OnPostGenerateProxyAssemblyBytes onPostGenerateProxyAssemblyBytesDelegate)
	{
		BdcEventBroker.Instance.SubscribeOnPostGenerateProxyAssembly(onPostGenerateProxyAssemblyBytesDelegate, this);
	}

	public IEntity GetEntity(string @namespace, string name)
	{
		if (@namespace == null)
		{
			throw new ArgumentNullException("namespace");
		}
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		IDictionary<string, Pair<Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity, SortedDictionary<Version, Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity>>> value = null;
		entities.TryGetValue(@namespace, out value);
		if (value == null)
		{
			ULS.SendTraceTag(2471646u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Entity Namespace '{0}' was not found.", new object[1] { @namespace }));
			throw new MetadataObjectNotFoundException(typeof(IEntity), string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_EntityNamespaceNotFound"), new object[1] { @namespace }), ExceptionHelper.Instance);
		}
		if (!value.ContainsKey(name))
		{
			ULS.SendTraceTag(2471647u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "The requested Entity '{1}' under Namespace '{0}' was not found.", new object[2] { @namespace, name }));
			throw new MetadataObjectNotFoundException(typeof(IEntity), string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_EntityNameSpaceAndNameNotFound"), new object[2] { @namespace, name }), ExceptionHelper.Instance);
		}
		return GetEntity(value[name]);
	}

	public ILobSystem GetLobSystem(string name)
	{
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		return lobSystems[name];
	}

	public INamedEntityDictionary GetEntities(string @namespace, string wildcardedName)
	{
		if (@namespace == null)
		{
			throw new ArgumentNullException("namespace");
		}
		if (wildcardedName == null)
		{
			throw new ArgumentNullException("wildcardedName");
		}
		Regex regex = new Regex(CreateWildcardedStringRegex(wildcardedName));
		NamedEntityDictionary namedEntityDictionary = new NamedEntityDictionary();
		IDictionary<string, Pair<Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity, SortedDictionary<Version, Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity>>> value = null;
		entities.TryGetValue(@namespace, out value);
		if (value != null)
		{
			foreach (KeyValuePair<string, Pair<Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity, SortedDictionary<Version, Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity>>> item in value)
			{
				if (regex.IsMatch(item.Key))
				{
					namedEntityDictionary.Set(item.Key, GetEntity(item.Value));
				}
			}
		}
		return namedEntityDictionary;
	}

	public INamespacedEntityDictionaryDictionary GetEntities(string wildcardedName)
	{
		if (wildcardedName == null)
		{
			throw new ArgumentNullException("wildcardedName");
		}
		Regex regex = new Regex(CreateWildcardedStringRegex(wildcardedName));
		NamespacedEntityDictionaryDictionary namespacedEntityDictionaryDictionary = new NamespacedEntityDictionaryDictionary();
		foreach (KeyValuePair<string, IDictionary<string, Pair<Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity, SortedDictionary<Version, Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity>>>> entity in entities)
		{
			foreach (KeyValuePair<string, Pair<Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity, SortedDictionary<Version, Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity>>> item in entity.Value)
			{
				if (regex.Match(item.Key).Success)
				{
					INamedEntityDictionary value = null;
					namespacedEntityDictionaryDictionary.TryGetValue(entity.Key, out value);
					if (value == null)
					{
						value = new NamedEntityDictionary();
						namespacedEntityDictionaryDictionary.Set(entity.Key, value);
					}
					((NamedEntityDictionary)value).Set(item.Key, GetEntity(item.Value));
				}
			}
		}
		return namespacedEntityDictionaryDictionary;
	}

	public INamedLobSystemDictionary GetLobSystems(string wildcardedName)
	{
		if (wildcardedName == null)
		{
			throw new ArgumentNullException("wildcardedName");
		}
		Regex regex = new Regex(CreateWildcardedStringRegex(wildcardedName));
		NamedLobSystemDictionary namedLobSystemDictionary = new NamedLobSystemDictionary();
		foreach (KeyValuePair<string, ILobSystem> lobSystem in lobSystems)
		{
			if (regex.Match(lobSystem.Key).Success)
			{
				namedLobSystemDictionary.Set(lobSystem.Key, lobSystem.Value);
			}
		}
		return namedLobSystemDictionary;
	}

	public string[] ImportPackage(string xml, bool loadModel, bool loadLocalizedNames, bool loadPermissions, bool loadProperties, bool loadInlineProxy)
	{
		if (xml == null)
		{
			throw new ArgumentNullException("xml");
		}
		if (!loadModel && !loadLocalizedNames && !loadPermissions && !loadProperties && !loadInlineProxy)
		{
			throw new InvalidOperationException(Resources.ResourceManager.GetString("ApplicationRegistry_FileBackedMetadataCatalog_NoPackageContentFlags"));
		}
		PackageContents packageContents = PackageContents.None;
		if (loadModel)
		{
			packageContents |= PackageContents.Model;
		}
		if (loadLocalizedNames)
		{
			packageContents |= PackageContents.LocalizedNames;
		}
		if (loadPermissions)
		{
			packageContents |= PackageContents.Permissions;
		}
		if (loadProperties)
		{
			packageContents |= PackageContents.Properties;
		}
		if (loadInlineProxy)
		{
			packageContents |= PackageContents.InlineProxies;
		}
		ParseContext parseContext = new ParseContext();
		ImportPackage(xml, parseContext, packageContents);
		return parseContext.Errors;
	}

	public string[] ImportPackage(string xml)
	{
		if (xml == null)
		{
			throw new ArgumentNullException("xml");
		}
		ParseContext parseContext = new ParseContext();
		ImportPackage(xml, parseContext, PackageContents.Model | PackageContents.LocalizedNames | PackageContents.Permissions | PackageContents.Properties);
		return parseContext.Errors;
	}

	public void ImportPackage(string xml, ParseContext context, PackageContents packageContents)
	{
		if (xml == null)
		{
			throw new ArgumentNullException("xml");
		}
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		MemoryStream memoryStream = new MemoryStream(Encoding.Unicode.GetBytes(xml));
		try
		{
			ImportPackage(memoryStream, context, packageContents);
		}
		finally
		{
			memoryStream.Close();
		}
	}

	public void ImportPackage(Stream stream, ParseContext context, PackageContents packageContents)
	{
		if (stream == null)
		{
			throw new ArgumentNullException("stream");
		}
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.IsDirty)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_AppRegistry_ContextDirty"));
		}
		XmlTextReader xmlTextReader = null;
		try
		{
			xmlTextReader = new XmlTextReader(stream);
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			ImportPackage(xmlTextReader, context, packageContents);
		}
		finally
		{
			xmlTextReader?.Close();
		}
	}

	public void ImportPackage(XmlReader reader, ParseContext context, PackageContents packageContents)
	{
		if (reader == null)
		{
			throw new ArgumentNullException("reader");
		}
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.IsDirty)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_AppRegistry_ContextDirty"));
		}
		XmlReaderSettings xmlReaderSettings = new XmlReaderSettings();
		xmlReaderSettings.ConformanceLevel = ConformanceLevel.Document;
		xmlReaderSettings.ValidationType = ValidationType.Schema;
		xmlReaderSettings.IgnoreComments = true;
		xmlReaderSettings.IgnoreWhitespace = true;
		if ((packageContents & PackageContents.Model) == PackageContents.Model)
		{
			xmlReaderSettings.Schemas = metadataPackageSchemaSet;
		}
		else
		{
			xmlReaderSettings.Schemas = metadataResourcePackageSchemaSet;
		}
		XmlReader xmlReader = XmlReader.Create(reader, xmlReaderSettings);
		IXmlLineInfo xmlLineInfo = xmlReader as IXmlLineInfo;
		try
		{
			Model model = null;
			context.IsDirty = true;
			ULS.SendTraceTag(1987077477u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Starting Import of package. ");
			if ((packageContents & PackageContents.Model) == PackageContents.Model)
			{
				model = ReadXml(xmlReader, context, packageContents);
				AddModel(model, context);
				ULS.SendTraceTag(1987077478u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Completed Import of package {0}. ", model.Name);
			}
			else
			{
				MergeXml(xmlReader, context, packageContents);
				ULS.SendTraceTag(1987077495u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Completed Merge of Resource file.");
			}
		}
		catch (XmlException ex)
		{
			models.Clear();
			entities.Clear();
			lobSystems.Clear();
			throw new PackageFormatException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_ApplicationRegistry_PackageFormatException"), new object[3] { ex.Message, ex.LineNumber, ex.LinePosition }), ex, context);
		}
		catch (XmlSchemaValidationException ex2)
		{
			models.Clear();
			entities.Clear();
			lobSystems.Clear();
			throw new PackageFormatException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_ApplicationRegistry_PackageFormatException"), new object[3] { ex2.Message, ex2.LineNumber, ex2.LinePosition }), ex2, context);
		}
		catch (PackageFormatException ex3)
		{
			models.Clear();
			entities.Clear();
			lobSystems.Clear();
			if (xmlLineInfo != null)
			{
				throw new PackageFormatException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_ApplicationRegistry_PackageFormatException"), new object[3] { ex3.Message, xmlLineInfo.LineNumber, xmlLineInfo.LinePosition }), ex3.InnerException ?? ex3, context);
			}
			throw;
		}
		catch (Exception ex4)
		{
			models.Clear();
			entities.Clear();
			lobSystems.Clear();
			if (xmlLineInfo != null)
			{
				throw new PackageFormatException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_ApplicationRegistry_PackageFormatException"), new object[3] { ex4.Message, xmlLineInfo.LineNumber, xmlLineInfo.LinePosition }), ex4, context);
			}
			throw new PackageFormatException(ex4.Message, ex4);
		}
		finally
		{
			xmlReader.Close();
		}
	}

	internal Model ReadXml(XmlReader xmlReader, ParseContext parseContext, PackageContents packageContents)
	{
		if (xmlReader == null)
		{
			throw new ArgumentNullException("xmlReader");
		}
		if (parseContext == null)
		{
			throw new ArgumentNullException("parseContext");
		}
		if ((packageContents & PackageContents.Model) != PackageContents.Model)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_ReadXml_NeedsModel"), "packageContents");
		}
		return ModelParser.ReadXml(xmlReader, parseContext, packageContents, delegate(string name, bool isCached)
		{
			Model model = new Model(name);
			BdcEventBroker.Instance.NotifyDynamicMetadataObjectCreation(model.GetType(), model, parseContext, this);
			return model;
		}, delegate(Model model)
		{
			MetadataObjectParser.ReadXmlLocalizedNames(xmlReader, parseContext, commit: false, new HybridDictionary());
			MetadataObjectParser.ReadXmlProperties(xmlReader, parseContext, commit: false, new HybridDictionary(), model.Name, typeof(Model));
			AccessControlListParser.ReadXml(xmlReader, parseContext, (packageContents & PackageContents.Permissions) != PackageContents.Permissions);
		}, delegate
		{
			if ((packageContents & PackageContents.Model) == PackageContents.Model)
			{
				Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.LobSystem lobSystem = Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.LobSystem.ReadXml(xmlReader, parseContext, packageContents, this);
				AddLobSystem(lobSystem, parseContext);
				BdcEventBroker.Instance.NotifyDynamicMetadataObjectCreation(lobSystem.GetType(), lobSystem, parseContext, this);
				return lobSystem;
			}
			throw new InvalidProgramException();
		});
	}

	internal void MergeXml(XmlReader xmlReader, ParseContext parseContext, PackageContents packageContents)
	{
		if (xmlReader == null)
		{
			throw new ArgumentNullException("xmlReader");
		}
		if (parseContext == null)
		{
			throw new ArgumentNullException("parseContext");
		}
		if ((packageContents & PackageContents.Model) == PackageContents.Model)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_MergeXml_CannotHaveModel"), "packageContents");
		}
		ModelParser.MergeXml(xmlReader, parseContext, packageContents, (string name) => new Model(""), delegate(Model model)
		{
			MetadataObjectParser.ReadXmlLocalizedNames(xmlReader, parseContext, commit: false, new HybridDictionary());
			MetadataObjectParser.ReadXmlProperties(xmlReader, parseContext, commit: false, new HybridDictionary(), model.Name, typeof(Model));
			AccessControlListParser.ReadXml(xmlReader, parseContext, (packageContents & PackageContents.Permissions) != PackageContents.Permissions);
		}, delegate
		{
			if ((packageContents & PackageContents.Model) != PackageContents.Model)
			{
				return Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.LobSystem.MergeXml(xmlReader, parseContext, packageContents, this);
			}
			throw new InvalidProgramException();
		});
	}

	private void AddModel(Model model, ParseContext parseContext)
	{
		if (models.ContainsKey(model.Name))
		{
			throw new PackageFormatException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FileBackedMetadataCatalog_ModelLoaded"), new object[1] { model.Name }), parseContext);
		}
		models[model.Name] = model;
	}

	private void AddLobSystem(Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.LobSystem lobSystem, ParseContext parseContext)
	{
		ILobSystem value = null;
		lobSystems.TryGetValue(lobSystem.Name, out value);
		if (value == null)
		{
			lobSystems.Set(lobSystem.Name, lobSystem);
		}
		else
		{
			bool flag = false;
			if (lobSystem.GetProperties().Count == value.GetProperties().Count)
			{
				flag = true;
				foreach (KeyValuePair<string, object> property in lobSystem.GetProperties())
				{
					object value2 = null;
					value.GetProperties().TryGetValue(property.Key, out value2);
					if (value2 != null && !value2.Equals(property.Value))
					{
						flag = false;
						break;
					}
				}
			}
			if (!flag || !value.ConnectionManagerType.TypeHandle.Equals(lobSystem.ConnectionManagerType.TypeHandle) || !value.SystemUtilityType.TypeHandle.Equals(lobSystem.SystemUtilityType.TypeHandle))
			{
				throw new PackageFormatException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_LobSystemAdmin_Collision"), new object[1] { lobSystem.Name }), parseContext);
			}
			parseContext.AddError(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_LobSystemAdmin_AlreadyLoaded"), new object[1] { lobSystem.Name }));
		}
		MergeEntities(value, lobSystem, parseContext);
	}

	private void MergeEntities(ILobSystem old, Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.LobSystem newLobSystem, ParseContext parseContext)
	{
		Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.LobSystem lobSystem = old as Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.LobSystem;
		if (old != null && lobSystem == null)
		{
			throw new PackageFormatException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_EntityAdmin_CannotMerge2"), new object[3]
			{
				newLobSystem.Name,
				newLobSystem.GetType().FullName,
				lobSystem.GetType().FullName
			}), parseContext);
		}
		foreach (Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity item in (IEnumerable<IEntity>)newLobSystem.GetEntities())
		{
			if (item != null)
			{
				if (lobSystem != null)
				{
					lobSystem.AddDataClass(item);
					if (!lobSystem.AddEntity(item))
					{
						parseContext.AddError(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FileBackedMetadataCatalog_SkipEntity"), item.Namespace, item.Name, item.Version, item.GetLobSystem().Name));
					}
					item.SetLobSystem(lobSystem);
				}
				AddEntity(item, parseContext);
			}
			else
			{
				parseContext.AddError(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FileBackedMetadataCatalog_IgnoreEntity"), item.Namespace, item.Name, item.Version, item.GetLobSystem().Name, typeof(Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity).FullName));
			}
		}
	}

	private void AddEntity(Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity entity, ParseContext parseContext)
	{
		IDictionary<string, Pair<Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity, SortedDictionary<Version, Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity>>> value = null;
		entities.TryGetValue(entity.Namespace, out value);
		if (value == null)
		{
			value = new Dictionary<string, Pair<Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity, SortedDictionary<Version, Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity>>>(1);
			value[entity.Name] = new Pair<Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity, SortedDictionary<Version, Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity>>(entity, null);
			entities[entity.Namespace] = value;
			return;
		}
		if (!value.ContainsKey(entity.Name))
		{
			value[entity.Name] = new Pair<Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity, SortedDictionary<Version, Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity>>(entity, null);
			return;
		}
		Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity entity2 = null;
		Pair<Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity, SortedDictionary<Version, Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity>> pair = value[entity.Name];
		if (pair.First != null)
		{
			if (!(pair.First.Version == entity.Version))
			{
				SortedDictionary<Version, Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity> sortedDictionary = new SortedDictionary<Version, Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity>(VersionComparer.Instance);
				sortedDictionary[entity.Version] = entity;
				sortedDictionary[pair.First.Version] = pair.First;
				value[entity.Name] = new Pair<Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity, SortedDictionary<Version, Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity>>(null, sortedDictionary);
				return;
			}
			entity2 = pair.First;
		}
		else
		{
			if (!pair.Second.ContainsKey(entity.Version))
			{
				pair.Second[entity.Version] = entity;
				return;
			}
			entity2 = pair.Second[entity.Version];
		}
		HandleEntityCollision(entity, entity2, parseContext);
	}

	private void HandleEntityCollision(Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity entity, Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity collidingEntity, ParseContext parseContext)
	{
		if (collidingEntity.GetLobSystem().Name.Equals(entity.GetLobSystem().Name))
		{
			parseContext.AddError(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FileBackedMetadataCatalog_EntityCollision"), new object[3] { entity.Namespace, entity.Name, entity.Version }));
			return;
		}
		throw new PackageFormatException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FileBackedMetadataCatalog_EntityCollision2"), collidingEntity.GetLobSystem().Name, entity.Namespace, entity.Name, entity.Version, entity.GetLobSystem().Name), parseContext);
	}

	private void Dispose(bool disposing)
	{
		if (!disposed)
		{
			disposed = true;
			if (disposing)
			{
				BdcEventBroker.Instance.ReleaseEventsForScope(this);
				GC.SuppressFinalize(this);
			}
		}
	}

	public void Dispose()
	{
		Dispose(disposing: true);
	}

	[FileIOPermission(SecurityAction.Assert, Unrestricted = true)]
	private void Initialize()
	{
		metadataPackageSchemaSet = new XmlSchemaSet();
		metadataResourcePackageSchemaSet = new XmlSchemaSet();
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			string versionedGenericSetupPath = SPUtility.GetVersionedGenericSetupPath("Template\\xml", 15);
			metadataPackageSchemaSet.Add("http://schemas.microsoft.com/windows/2007/BusinessDataCatalog", Path.Combine(versionedGenericSetupPath, "BDCMetadata.xsd"));
			metadataResourcePackageSchemaSet.Add("http://schemas.microsoft.com/windows/2007/BusinessDataCatalog/Resources", Path.Combine(versionedGenericSetupPath, "BDCMetadataResource.xsd"));
		});
		loadController = new LoadController(PersistedLoadControllerThrottleData.Instance);
	}

	private Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity GetEntity(Pair<Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity, SortedDictionary<Version, Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity>> entitySortedDictionaryUnion)
	{
		Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity first = entitySortedDictionaryUnion.First;
		if (first != null)
		{
			return first;
		}
		SortedDictionary<Version, Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.Entity> second = entitySortedDictionaryUnion.Second;
		if (second != null)
		{
			IEnumerator<Version> enumerator = second.Keys.GetEnumerator();
			if (enumerator.MoveNext())
			{
				return second[enumerator.Current];
			}
			throw new InvalidProgramException();
		}
		throw new InvalidProgramException();
	}

	private string CreateWildcardedStringRegex(string clientString)
	{
		StringBuilder stringBuilder = new StringBuilder(clientString.Length + 2);
		stringBuilder.Append('^');
		for (int i = 0; i < clientString.Length; i++)
		{
			if (clientString[i] == '\\')
			{
				if (i + 1 >= clientString.Length)
				{
					throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FileBackedMetadataCatalog_WildcardStringEndsWithEscape"), new object[1] { clientString }), "clientString");
				}
				if (clientString[i + 1] == '\\')
				{
					stringBuilder.Append('\\');
					stringBuilder.Append('\\');
					i++;
					continue;
				}
				if (clientString[i + 1] != '*')
				{
					throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FileBackedMetadataCatalog_WildcardStringBadEscape"), new object[1] { clientString }), "clientString");
				}
				stringBuilder.Append("\\*");
				i++;
			}
			else if (clientString[i] == '*')
			{
				stringBuilder.Append('.');
				stringBuilder.Append('*');
				stringBuilder.Append('?');
				if (i + 1 < clientString.Length && clientString[i + 1] == '*')
				{
					throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FileBackedMetadataCatalog_SequentialWildcards"), new object[1] { clientString }), "clientString");
				}
			}
			else if (clientString[i] == '.' || clientString[i] == '$' || clientString[i] == '^' || clientString[i] == '{' || clientString[i] == '}' || clientString[i] == '[' || clientString[i] == '(' || clientString[i] == '|' || clientString[i] == ')' || clientString[i] == '*' || clientString[i] == '+' || clientString[i] == '?')
			{
				stringBuilder.Append('\\');
				stringBuilder.Append(clientString[i]);
			}
			else
			{
				stringBuilder.Append(clientString[i]);
			}
		}
		stringBuilder.Append('$');
		return stringBuilder.ToString();
	}

	public IExecutionContext CreateExecutionContext()
	{
		return new Microsoft.SharePoint.BusinessData.Runtime.ExecutionContext();
	}

	public ILoadController GetLoadController()
	{
		return loadController;
	}
}
