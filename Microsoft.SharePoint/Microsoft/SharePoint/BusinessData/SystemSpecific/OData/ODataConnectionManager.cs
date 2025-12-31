using System;
using System.Globalization;
using System.Reflection;
using System.Security.Authentication;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific.OData;

internal class ODataConnectionManager : AbstractConnectionManager
{
	private ILobSystemInstance lobSystemInstance;

	private LoadController loadController;

	private ISecureStoreDetails secureStoreDetails;

	public override void Initialize(ILobSystemInstance forLobSystemInstance)
	{
		ULS.SendTraceTag(84131u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataConnectionManager : Initializing Connection Manager");
		if (forLobSystemInstance == null)
		{
			throw new ArgumentNullException("forLobSystemInstance");
		}
		lobSystemInstance = forLobSystemInstance;
		secureStoreDetails = new SecureStoreDetails();
		base.Initialize(forLobSystemInstance);
		loadController = LoadController.GetLoadController(forLobSystemInstance) as LoadController;
	}

	public override object GetConnection()
	{
		using (new SPMonitoredScope(true, "ODataConnectionManager.GetConnection - Getting ODataConnection from ODataConnectionManager", TraceSeverity.Verbose, new SPExecutionTimeCounter(1000u)))
		{
			ULS.SendTraceTag(84160u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataConnectionManager : Opening New OData Connection");
			loadController.IncrementConnectionCounter();
			ODataConnection result = null;
			try
			{
				result = ODataConnectionFactory.CreateODataServiceConnection(lobSystemInstance, loadController, secureStoreDetails);
			}
			catch (FormatException ex)
			{
				loadController.DecrementConnectionCounter();
				ULS.SendTraceTag(264346u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Exception getting the Credentials for the user : {0}", ex.ToString());
				RaiseAuthenticationException(ex);
			}
			catch (System.Security.Authentication.AuthenticationException ex2)
			{
				loadController.DecrementConnectionCounter();
				ULS.SendTraceTag(264347u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Exception getting the Credentials for the user : {0}", ex2.ToString());
				RaiseAuthenticationException(ex2);
			}
			catch (SecureStoreCredentialsNotFoundException ex3)
			{
				loadController.DecrementConnectionCounter();
				ULS.SendTraceTag(264348u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Exception getting the Credentials for the user : {0}", ex3.ToString());
				RaiseAuthenticationException(ex3);
			}
			catch (TargetInvocationException ex4)
			{
				loadController.DecrementConnectionCounter();
				ULS.SendTraceTag(84161u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Error while instantiating ODataConnection instance");
				Exception ex5 = ex4;
				int num = 1;
				while (ex5 != null)
				{
					ULS.SendTraceTag(84162u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Inner Exception {0}: {1}", num, ex5.ToString());
					ex5 = ex5.InnerException;
					num++;
				}
				throw ex4.InnerException;
			}
			catch (SecureStoreTargetApplicationNotFoundException ex6)
			{
				loadController.DecrementConnectionCounter();
				ULS.SendTraceTag(2101506u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Missing Secure Store Credentials : {0}", ex6.ToString());
				throw new CannotConnectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Missing_SecureStoreTargetApplication"), new object[1] { ex6.TargetApplicationId }), ex6);
			}
			catch (Exception)
			{
				loadController.DecrementConnectionCounter();
				throw;
			}
			IncrementPool();
			return result;
		}
	}

	public override void CloseConnection(object connection)
	{
		ULS.SendTraceTag(84163u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Closing OData Service connection");
		if (!(connection is ODataConnection oDataConnection))
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataConnectionManager_cs0"), "connection");
		}
		oDataConnection.Dispose();
		loadController.DecrementConnectionCounter();
		DecrementPool();
	}

	protected override ISecureStoreProvider RetrieveSecureStoreInformation(out string targetAppId)
	{
		targetAppId = secureStoreDetails.TargetApplicationId;
		ISecureStoreProvider secureStoreProvider = secureStoreDetails.SecureStoreProvider;
		secureStoreDetails.Reset();
		return secureStoreProvider;
	}
}
