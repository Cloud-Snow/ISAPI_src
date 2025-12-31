using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class Server : TopologyObjectBase
{
	private static readonly DateTime EmptyDateTime = DateTime.MaxValue;

	internal SPServer SPServer => (SPServer)PersistedObject;

	/// <summary>Obsolete.</summary>
	public string Name
	{
		get
		{
			return SPServer.Name;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			try
			{
				new Uri("http://" + value);
			}
			catch (UriFormatException)
			{
				throw new ArgumentException("Format is not valid", "value");
			}
			SPServer.Name = value;
			IsDirty = true;
		}
	}

	/// <summary>Obsolete.</summary>
	public string Address
	{
		get
		{
			return SPServer.Address;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			try
			{
				new Uri("http://" + value);
			}
			catch (UriFormatException)
			{
				throw new ArgumentException("Format is not valid", "value");
			}
			SPServer.Address = value;
			IsDirty = true;
		}
	}

	/// <summary>Obsolete.</summary>
	public DateTime Expiration
	{
		get
		{
			return DateTime.MaxValue;
		}
		set
		{
			throw new NotSupportedException();
		}
	}

	/// <summary>Obsolete.</summary>
	public static Server Current
	{
		get
		{
			Server result = null;
			TopologyManager topologyManager = TopologyManager.Open();
			if (topologyManager != null)
			{
				result = topologyManager.Servers.Current;
			}
			return result;
		}
	}

	/// <summary>Note   This Boolean property has been deprecated in Microsoft Office SharePoint Server 2007 because job server is not a valid role in Office SharePoint Server 2007. </summary>
	public bool IsJobServer => false;

	/// <summary>Obsolete.</summary>
	public DatabaseServiceCollection DatabaseServices => new DatabaseServiceCollection(base.TopologyManager, this);

	/// <summary>Obsolete.</summary>
	public WebServiceCollection WebServices => new WebServiceCollection(base.TopologyManager, this);

	/// <summary>Obsolete.</summary>
	public TeamWebServiceCollection TeamWebServices => new TeamWebServiceCollection(base.TopologyManager, this);

	/// <summary>Obsolete.</summary>
	public UserProfileServiceCollection UserProfileServices => new UserProfileServiceCollection(base.TopologyManager, this);

	/// <summary>Obsolete.</summary>
	public SearchServiceCollection SearchServices => new SearchServiceCollection(base.TopologyManager, this);

	/// <summary>Obsolete.</summary>
	public IndexServiceCollection IndexServices => new IndexServiceCollection(base.TopologyManager, this);

	/// <summary>Obsolete.</summary>
	public DocumentServiceCollection DocumentServices => new DocumentServiceCollection(base.TopologyManager, this);

	/// <summary>Obsolete.</summary>
	public SmtpServiceCollection SmtpServices => new SmtpServiceCollection(base.TopologyManager, this);

	/// <summary>Obsolete.</summary>
	public static DateTime LocalExpiration => DateTime.MaxValue;

	/// <summary>Obsolete.</summary>
	/// <param name="address"></param>
	public Server(string address)
		: this(address, address, EmptyDateTime)
	{
	}

	/// <summary>Obsolete.</summary>
	/// <param name="name"></param>
	/// <param name="address"></param>
	public Server(string name, string address)
		: this(name, address, EmptyDateTime)
	{
	}

	/// <summary>Obsolete.</summary>
	/// <param name="name"></param>
	/// <param name="address"></param>
	/// <param name="licenseExpirationDate"></param>
	public Server(string name, string address, DateTime licenseExpirationDate)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentNullException("name");
		}
		if (string.IsNullOrEmpty(address))
		{
			throw new ArgumentNullException("address");
		}
		try
		{
			new Uri("http://" + name);
		}
		catch (UriFormatException innerException)
		{
			throw new ArgumentException("Invalid server name.", "name", innerException);
		}
		try
		{
			new Uri("http://" + address);
		}
		catch (UriFormatException innerException2)
		{
			throw new ArgumentException("Invalid server address.", "address", innerException2);
		}
		Initialize(new SPServer(address)
		{
			Name = name
		});
		Expiration = licenseExpirationDate;
	}

	/// <summary>Obsolete.</summary>
	/// <param name="tm"></param>
	/// <param name="server"></param>
	protected internal Server(TopologyManager tm, SPServer server)
		: base(tm)
	{
		if (null == server)
		{
			throw new ArgumentNullException("server");
		}
		Initialize(server);
	}

	/// <summary>Obsolete.</summary>
	/// <param name="serviceClass"></param>
	public bool IsServiceActive(Guid serviceClass)
	{
		bool result = false;
		TopologyManager topologyManager = base.TopologyManager;
		if (topologyManager != null && Status == TopologyStatus.Online)
		{
			foreach (Service item in Services(serviceClass))
			{
				if (item.Status == TopologyStatus.Online)
				{
					result = true;
					break;
				}
			}
		}
		return result;
	}

	/// <summary>Obsolete.</summary>
	/// <param name="serviceClass"></param>
	public ServiceCollection Services(Guid serviceClass)
	{
		return new ServiceCollection(base.TopologyManager, serviceClass, this);
	}

	internal static bool IsExpired()
	{
		return Licensing.HasExpired;
	}
}
