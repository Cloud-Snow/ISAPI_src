using System;
using System.Collections.Generic;
using System.Globalization;
using System.Reflection;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.SystemSpecific;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.SystemSpecific.Wcf;
using Microsoft.SharePoint.BusinessData.SystemSpecific.WebService;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific.DotNetAssembly;

internal class DotNetAssemblyConnectionManager : AbstractConnectionManager
{
	private ILobSystemInstance lobSystemInstance;

	private Dictionary<IEntity, object> entityObjectsCache;

	private object syncRoot = new object();

	private Assembly lobSystemDotNetAssembly;

	private DependentAssemblyResolver assemblyResolver;

	private int nonPortConnectionCount;

	static DotNetAssemblyConnectionManager()
	{
		BdcSoapHttpClientProtocol.ExtensionType = typeof(BdcSoapClientProtocolExtension);
		BdcSoapHttpClientProtocol.ThrottledWebResponseType = typeof(ThrottledWebResponse);
	}

	public override void Initialize(ILobSystemInstance lsi)
	{
		if (lsi == null)
		{
			throw new ArgumentNullException("lsi");
		}
		base.Initialize(lsi);
		lobSystemInstance = lsi;
		assemblyResolver = new DependentAssemblyResolver(lsi.GetLobSystem());
	}

	public override object GetConnection()
	{
		LobSystemInstanceRuntime.EnsureBdcIsUnPartitioned(lobSystemInstance);
		object obj = null;
		if (!IsLobSystemPortConnection())
		{
			lock (syncRoot)
			{
				if (entityObjectsCache == null)
				{
					entityObjectsCache = new Dictionary<IEntity, object>(2);
				}
				nonPortConnectionCount++;
			}
			ULS.SendTraceTag(963998003u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Will return connection for the dot net assembly associated with LobSystem.");
			obj = GetDotNetAssemblyForLobSystem();
		}
		else
		{
			obj = GetPortObject();
		}
		IncrementPool();
		assemblyResolver.Initialize();
		return obj;
	}

	public override void CloseConnection(object conn)
	{
		ULS.SendTraceTag(963998005u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Closing connection.");
		try
		{
			if (conn is IDisposable disposable)
			{
				disposable.Dispose();
			}
			if (IsLobSystemPortConnection())
			{
				return;
			}
			lock (syncRoot)
			{
				if (--nonPortConnectionCount != 0)
				{
					return;
				}
				foreach (object value in entityObjectsCache.Values)
				{
					if (value is IDisposable disposable2)
					{
						disposable2.Dispose();
					}
				}
				entityObjectsCache.Clear();
			}
		}
		finally
		{
			DecrementPool();
			assemblyResolver.Release();
		}
	}

	internal object GetEntityObject(IEntity entity)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		string text = entity.GetProperties()["Class"].ToString();
		ULS.SendTraceTag(963998006u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Resolving entity object with the Type '{0}'", text);
		lock (syncRoot)
		{
			if (entityObjectsCache == null)
			{
				entityObjectsCache = new Dictionary<IEntity, object>(2);
			}
			if (entityObjectsCache.ContainsKey(entity))
			{
				return entityObjectsCache[entity];
			}
			Type type = null;
			try
			{
				type = DotNetTypeReflector.Instance.ResolveDotNetType(text, lobSystemInstance.GetLobSystem());
			}
			catch (TypeLoadException ex)
			{
				ULS.SendTraceTag(963998007u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Unable to load type with the name '{0}', exception thrown : {1}", text, ex.ToString());
			}
			if (type == null)
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DotNetAssemblyConnectionManager_cs1"), new object[3]
				{
					entity.Name,
					"Class",
					entity.GetProperties()["Class"]
				}));
			}
			ULS.SendTraceTag(963998008u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Creating entity object of Type '{0}'", text);
			object obj = null;
			try
			{
				obj = Activator.CreateInstance(type);
			}
			catch (TargetInvocationException ex2)
			{
				if (ex2.InnerException != null)
				{
					throw ex2.InnerException;
				}
				throw;
			}
			catch (MissingMethodException)
			{
				throw new BdcException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DotNetAssemblyConnectionManager_cs6"), new object[3] { text, "Class", entity.Name }));
			}
			entityObjectsCache.Add(entity, obj);
			return obj;
		}
	}

	internal Assembly GetDotNetAssemblyForLobSystem()
	{
		if (lobSystemDotNetAssembly == null)
		{
			lock (syncRoot)
			{
				if (lobSystemDotNetAssembly == null)
				{
					ILobSystem lobSystem = lobSystemInstance.GetLobSystem();
					INamespacedEntityDictionaryDictionary entities = lobSystem.GetEntities();
					Assembly assembly = null;
					foreach (INamedEntityDictionary value in entities.Values)
					{
						foreach (IEntity value2 in value.Values)
						{
							Assembly classObjectAssemblyIfGaced = GetClassObjectAssemblyIfGaced(value2);
							if (classObjectAssemblyIfGaced != null)
							{
								if (assembly != null && assembly != classObjectAssemblyIfGaced)
								{
									throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DotNetAssemblyConnectionManager_cs5"), new object[2] { lobSystemInstance.Name, lobSystem.Name }));
								}
								assembly = classObjectAssemblyIfGaced;
							}
						}
					}
					if (assembly == null)
					{
						lobSystemDotNetAssembly = ProxyAssemblyCache.Value.GetProxyAssembly(lobSystem);
					}
					else
					{
						lobSystemDotNetAssembly = assembly;
					}
				}
			}
		}
		return lobSystemDotNetAssembly;
	}

	internal bool IsProxyExtensionObjectConnection()
	{
		return lobSystemInstance.GetProperties().ContainsKey("WebServicePortProxyType");
	}

	internal bool IsLobSystemPortConnection()
	{
		if (!lobSystemInstance.GetProperties().ContainsKey("LobSystemPortType"))
		{
			return IsProxyExtensionObjectConnection();
		}
		return true;
	}

	private object GetPortObject()
	{
		object result = null;
		string text = null;
		text = ((lobSystemInstance.GetProperties().ContainsKey("LobSystemPortType") || !lobSystemInstance.GetProperties().ContainsKey("WebServicePortProxyType")) ? (lobSystemInstance.GetProperties()["LobSystemPortType"] as string) : SystemType.WebService.ToString());
		ULS.SendTraceTag(1634561328u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Port object to be resolved for object of Type '{0}'.", text);
		bool flag = true;
		try
		{
			switch ((SystemType)Enum.Parse(typeof(SystemType), text))
			{
			case SystemType.WebService:
				result = GetBdcSoapClientProtocolExtensionObject();
				break;
			case SystemType.Wcf:
				result = WcfConnectionManager.GetPortObject(GetDotNetAssemblyForLobSystem(), lobSystemInstance);
				break;
			default:
				flag = false;
				break;
			}
		}
		catch (ArgumentException)
		{
			flag = false;
		}
		if (!flag)
		{
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DotNetAssemblyConnectionManager_cs4"), new object[2] { "LobSystemPortType", text }));
		}
		return result;
	}

	private object GetBdcSoapClientProtocolExtensionObject()
	{
		Type type = GetDotNetAssemblyForLobSystem().GetType(lobSystemInstance.GetProperties()["WebServicePortProxyType"].ToString());
		if (type == null)
		{
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DotNetAssemblyConnectionManager_cs2"), new object[3]
			{
				lobSystemInstance.Name,
				"WebServicePortProxyType",
				lobSystemInstance.GetProperties()["WebServicePortProxyType"]
			}));
		}
		object obj;
		try
		{
			obj = Activator.CreateInstance(type);
		}
		catch (TargetInvocationException ex)
		{
			if (ex.InnerException != null)
			{
				throw ex.InnerException;
			}
			throw;
		}
		if (!(obj is BdcSoapHttpClientProtocol bdcSoapHttpClientProtocol))
		{
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DotNetAssemblyConnectionManager_cs3"), lobSystemInstance.Name, "WebServicePortProxyType", lobSystemInstance.GetProperties()["WebServicePortProxyType"], typeof(BdcSoapHttpClientProtocol).FullName));
		}
		bdcSoapHttpClientProtocol.LobSystemInstance = lobSystemInstance;
		return bdcSoapHttpClientProtocol;
	}

	private Assembly GetClassObjectAssemblyIfGaced(IEntity entity)
	{
		if (entity == null)
		{
			throw new ArgumentException("entity");
		}
		if (!entity.GetProperties().ContainsKey("Class"))
		{
			ULS.SendTraceTag(1701143346u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Entity {0} does not contain {1} property.", entity.Name, "Class");
			throw new MissingMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DotNetAssemblySystemUtility_cs1"), new object[3]
			{
				entity.Name,
				"Class",
				SystemType.DotNetAssembly.ToString()
			}));
		}
		string text = entity.GetProperties()["Class"].ToString();
		IList<string> list = Microsoft.BusinessData.Infrastructure.Util.Split(',', text);
		if (list.Count == 2)
		{
			return null;
		}
		Type type = Type.GetType(text, throwOnError: false);
		if (type == null)
		{
			ULS.SendTraceTag(1651127088u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Unable to load type with the name '{0}'", text);
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DotNetAssemblyConnectionManager_cs1"), new object[3]
			{
				entity.Name,
				"Class",
				entity.GetProperties()["Class"]
			}));
		}
		return type.Assembly;
	}
}
