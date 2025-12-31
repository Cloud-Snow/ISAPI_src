using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.ServiceModel;
using System.Threading;
using Microsoft.Ceres.Common.Utils.Registry;
using Microsoft.Ceres.HostController.WcfClient;
using Microsoft.Ceres.HostController.WcfTypes;
using Microsoft.Office.Server.Search.Administration.Topology;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("91DFFED6-F204-459A-923C-EBA0C214A8EA")]
[LaunchOnBehalfOfPrivilege]
public sealed class SearchRuntimeService : SPWindowsService
{
	internal const string HostControllerNetTcpWcfUrl = "net.tcp://{0}/ceres/hostcontroller/nettcp";

	private const string HostControllerServiceName = "SPSearchHostController";

	[Persisted]
	private string primaryHostURL;

	[Persisted]
	private long primaryRepositoryVersion;

	public override string TypeName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchRuntimeService_TypeName_Text);

	public override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchRuntimeService_Description_Text);

	public override bool Required => true;

	public string PrimaryHostURL
	{
		get
		{
			if (Uri.TryCreate(primaryHostURL, UriKind.Absolute, out var result))
			{
				SPServer sPServer = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetSPServer(Guid.Parse(result.Host));
				if (sPServer != null)
				{
					UriBuilder uriBuilder = new UriBuilder(result.Scheme, sPServer.Address);
					uriBuilder.Path = result.AbsolutePath;
					return uriBuilder.ToString();
				}
				return null;
			}
			return null;
		}
		set
		{
			Uri uri = new Uri(value);
			SPServer sPServer = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetSPServer(uri.Host);
			if (sPServer != null)
			{
				primaryHostURL = uri.ToString().Replace(uri.Host, sPServer.Id.ToString());
				return;
			}
			throw new InvalidOperationException("Unable to find host:" + uri.Host);
		}
	}

	public long PrimaryRepositoryVersion
	{
		get
		{
			return primaryRepositoryVersion;
		}
		internal set
		{
			primaryRepositoryVersion = value;
		}
	}

	static SearchRuntimeService()
	{
		RegistryUtils.ProductName = "Office Server\\16.0\\Search\\Ceres";
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SearchRuntimeService()
	{
	}

	public SearchRuntimeService(string name, SPFarm farm)
		: base(name, farm)
	{
		base.ProcessIdentity.ManagedAccount = null;
		base.ProcessIdentity.CurrentIdentityType = IdentityType.NetworkService;
		Microsoft.Office.Server.Search.Administration.SearchSystemConfiguration.ConfigurePortSharingService();
		SearchRuntimeServiceInstance.CreateFirewallRules();
	}

	public override void Unprovision()
	{
		base.Unprovision();
		if (base.Status != SPObjectStatus.Disabled)
		{
			base.Status = SPObjectStatus.Disabled;
		}
		Update();
	}

	public override void Delete()
	{
		Unprovision();
		base.Delete();
	}

	internal static SearchRuntimeService GetService(SPFarm farm)
	{
		if (farm == null)
		{
			throw new ArgumentNullException("farm");
		}
		return farm.Services.GetValue<SearchRuntimeService>("SPSearchHostController");
	}

	internal static bool CompareHostControllerUrls(string url1, string url2)
	{
		return string.Equals(url1, url2, StringComparison.OrdinalIgnoreCase);
	}

	internal WcfHostControllerClient GetHostController(SearchServiceApplication searchApp)
	{
		Uri uri = new Uri(PrimaryHostURL);
		DuplexChannelFactory<IHostController> channelFactory = WcfClientConfiguration.CreateDefaultChannelFactory(uri, secure: true);
		SharePointServiceConfigurator channelConfigurator = new SharePointServiceConfigurator();
		EndpointAddress endpointAddress = ((!(base.ProcessIdentity != null) || base.ProcessIdentity.Username == null) ? new EndpointAddress(uri) : new EndpointAddress(uri, EndpointIdentity.CreateUpnIdentity(base.ProcessIdentity.Username)));
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		while (true)
		{
			WcfHostControllerClient wcfHostControllerClient = null;
			bool flag = true;
			try
			{
				wcfHostControllerClient = new WcfHostControllerClient(channelFactory, channelConfigurator, endpointAddress, TimeSpan.FromMinutes(1.0));
				IHostController hostController = wcfHostControllerClient.HostController;
				hostController.GetHostInformation();
				flag = false;
				return wcfHostControllerClient;
			}
			catch (CommunicationException)
			{
				if (stopwatch.ElapsedMilliseconds > 60000)
				{
					throw;
				}
				Thread.Sleep(5000);
			}
			finally
			{
				if (wcfHostControllerClient != null && flag)
				{
					wcfHostControllerClient.Dispose();
				}
			}
		}
	}
}
