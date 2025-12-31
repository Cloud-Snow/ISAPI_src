using System;
using System.Collections.Generic;
using System.Reflection;
using System.Security.Permissions;
using System.Threading;
using Microsoft.Office.Server.ApplicationRegistry.Infrastructure;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataAccess;
using Microsoft.Office.Server.ApplicationRegistry.Runtime;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents an LobSystemInstance object that is registered in the Business Data Catalog.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class LobSystemInstance : MetadataObject
{
	public const string NumberOfConnectionsPropertyName = "NumberOfConnections";

	public const string UseForSearchPropertyName = "UseForSearch";

	internal const string LobSystemIdFieldName = "lobSystemId";

	private static ILobSystemInstanceMaterializer lobSystemInstanceMaterializer = MaterializerFactory.CreateLobSystemInstanceMaterializer();

	private static ILobSystemMaterializer lobSystemMaterializer = MaterializerFactory.CreateLobSystemMaterializer();

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private uint lobSystemId;

	private IDictionary<Thread, object> threadConnectionDictionary = new Dictionary<Thread, object>();

	/// <summary>Gets the current connection to the business application.</summary>
	/// <returns>An object.</returns>
	public object CurrentConnection
	{
		get
		{
			lock (threadConnectionDictionary)
			{
				if (PortalLog.ShouldLog(PortalLogLevel.Information, ULSCat.msoulscat_SPS_BusinessData))
				{
					PortalLog.LogStringTag(925987120u, ULSCat.msoulscat_SPS_BusinessData, "Checking for current connection to SystemInstance: " + base.Name);
				}
				if (threadConnectionDictionary.ContainsKey(Thread.CurrentThread))
				{
					return threadConnectionDictionary[Thread.CurrentThread];
				}
				return null;
			}
		}
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance" /> object given its ID.</summary>
	/// <returns>An <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance" /> object.</returns>
	/// <param name="metadataObjectId">The ID of the metadata object.</param>
	public static LobSystemInstance GetById(uint metadataObjectId)
	{
		PortalLog.EnterFunctionTag(925986930u, ULSCat.msoulscat_SPS_BusinessData, "LobSystemInstance.GetById");
		LobSystemInstance result = (LobSystemInstance)lobSystemInstanceMaterializer.GetById(metadataObjectId);
		PortalLog.LeaveFunctionTag(925986931u, ULSCat.msoulscat_SPS_BusinessData, "LobSystemInstance.GetById");
		return result;
	}

	internal LobSystemInstance()
	{
		Initialize();
	}

	/// <summary>Gets the parent <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystem" /> object.</summary>
	public LobSystem GetLobSystem()
	{
		PortalLog.EnterFunctionTag(925986932u, ULSCat.msoulscat_SPS_BusinessData, "LobSystemInstance.GetLobSystem");
		LobSystem result = (LobSystem)lobSystemMaterializer.GetById(lobSystemId);
		PortalLog.LeaveFunctionTag(925986933u, ULSCat.msoulscat_SPS_BusinessData, "LobSystemInstance.GetLobSystem");
		return result;
	}

	/// <summary>Gets the data classes associated with the <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance" /> object.</summary>
	/// <returns>A list of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataClass" /> objects.</returns>
	public NamedDataClassDictionary GetDataClasses()
	{
		PortalLog.EnterFunctionTag(925986934u, ULSCat.msoulscat_SPS_BusinessData, "LobSystemInstance.GetNamedDataClassDictionary");
		NamedDataClassDictionary dataClasses = GetLobSystem().GetDataClasses();
		PortalLog.LeaveFunctionTag(925986935u, ULSCat.msoulscat_SPS_BusinessData, "LobSystemInstance.GetNamedDataClassDictionary");
		return dataClasses;
	}

	/// <summary>Gets the entities defined for the <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance" /> object.</summary>
	public NamedEntityDictionary GetEntities()
	{
		PortalLog.EnterFunctionTag(925986936u, ULSCat.msoulscat_SPS_BusinessData, "LobSystemInstance.GetNamedEntityDictionary");
		NamedEntityDictionary entities = GetLobSystem().GetEntities();
		PortalLog.LeaveFunctionTag(925986937u, ULSCat.msoulscat_SPS_BusinessData, "LobSystemInstance.GetNamedEntityDictionary");
		return entities;
	}

	/// <summary>Opens a connection to the business application with the connection parameters specified in the Business Data Catalog.</summary>
	public void OpenConnection()
	{
		lock (threadConnectionDictionary)
		{
			if (threadConnectionDictionary.ContainsKey(Thread.CurrentThread))
			{
				throw new CannotConnectException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_LobSystemInstance_cs0));
			}
			if (PortalLog.ShouldLog(PortalLogLevel.Information, ULSCat.msoulscat_SPS_BusinessData))
			{
				PortalLog.LogStringTag(925986938u, ULSCat.msoulscat_SPS_BusinessData, "Opening connection to SystemInstance: " + base.Name);
			}
			object connection = ConnectionManagerFactory.Value.GetConnectionManager(this).GetConnection();
			threadConnectionDictionary[Thread.CurrentThread] = connection;
		}
	}

	/// <summary>Closes the connection to the business application.</summary>
	public void CloseConnection()
	{
		lock (threadConnectionDictionary)
		{
			if (!threadConnectionDictionary.ContainsKey(Thread.CurrentThread))
			{
				throw new CannotConnectException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_LobSystemInstance_cs1));
			}
			if (PortalLog.ShouldLog(PortalLogLevel.Information, ULSCat.msoulscat_SPS_BusinessData))
			{
				PortalLog.LogStringTag(925987121u, ULSCat.msoulscat_SPS_BusinessData, "Closing connection to SystemInstance: " + base.Name);
			}
			object connection = threadConnectionDictionary[Thread.CurrentThread];
			ConnectionManagerFactory.Value.GetConnectionManager(this).CloseConnection(connection);
			threadConnectionDictionary.Remove(Thread.CurrentThread);
		}
	}

	public void FlushConnections()
	{
		ConnectionManagerFactory.Value.GetConnectionManager(this).FlushConnections();
	}

	/// <summary>Initializes an <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance" /> object.</summary>
	protected new void Initialize()
	{
		lobSystemId = 0u;
	}
}
