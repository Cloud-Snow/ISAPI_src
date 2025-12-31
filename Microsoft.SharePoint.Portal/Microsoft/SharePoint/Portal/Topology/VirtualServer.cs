using System;
using System.DirectoryServices;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Security;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class VirtualServer : TopologyObjectBase
{
	private const string IISADRoot = "IIS://localhost/W3SVC/";

	internal SPWebApplication WebApplication => (SPWebApplication)PersistedObject;

	/// <summary>Obsolete.</summary>
	public string Name
	{
		get
		{
			return WebApplication.Name;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			WebApplication.Name = value;
			base.IsDirty = true;
		}
	}

	/// <summary>Obsolete.</summary>
	public SmtpService SmtpService
	{
		get
		{
			if (base.TopologyManager == null)
			{
				throw new InvalidOperationException();
			}
			if (null == WebApplication.OutboundMailServiceInstance)
			{
				return null;
			}
			return new SmtpService(base.TopologyManager, WebApplication.OutboundMailServiceInstance);
		}
		set
		{
			if (value != null)
			{
				WebApplication.OutboundMailServiceInstance = (SPOutboundMailServiceInstance)value.ServiceInstance;
			}
			else
			{
				WebApplication.OutboundMailServiceInstance = null;
			}
			IsDirty = true;
		}
	}

	/// <summary>Obsolete.</summary>
	public Encoding MailEncoding
	{
		get
		{
			Encoding uTF = Encoding.UTF8;
			try
			{
				return Encoding.GetEncoding(WebApplication.OutboundMailCodePage);
			}
			catch (Exception)
			{
				PortalLog.LogStringTag(929593393u, ULSCat.msoulscat_SPS_AdministrationV2, "Invalid e-mail encoding codepage for virtual server {1}. Using utf-8.", base.ID);
				return Encoding.UTF8;
			}
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			WebApplication.OutboundMailCodePage = value.CodePage;
			IsDirty = true;
		}
	}

	/// <summary>Obsolete.</summary>
	public string FromAddress
	{
		get
		{
			return WebApplication.OutboundMailSenderAddress;
		}
		set
		{
			WebApplication.OutboundMailSenderAddress = value;
			base.IsDirty = true;
		}
	}

	/// <summary>Obsolete.</summary>
	public string ReplyToAddress
	{
		get
		{
			return WebApplication.OutboundMailReplyToAddress;
		}
		set
		{
			WebApplication.OutboundMailReplyToAddress = value;
			base.IsDirty = true;
		}
	}

	/// <summary>Obsolete.</summary>
	public DatabaseCollection Databases => new DatabaseCollection(base.TopologyManager, this);

	/// <summary>Obsolete.</summary>
	public PortalSiteCollection PortalSites => new PortalSiteCollection(base.TopologyManager, this);

	/// <summary>Obsolete.</summary>
	/// <param name="name"></param>
	public VirtualServer(string name)
	{
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		throw new NotSupportedException();
	}

	/// <summary>Obsolete.</summary>
	/// <param name="topologyManager"></param>
	/// <param name="webApplication"></param>
	protected internal VirtualServer(TopologyManager topologyManager, SPWebApplication webApplication)
		: base(topologyManager)
	{
		if (null == webApplication)
		{
			throw new ArgumentNullException("webApplication");
		}
		Initialize(webApplication);
	}

	/// <summary>Obsolete.</summary>
	/// <param name="instanceId"></param>
	public static Uri GetVirtualServerUrl(string instanceId)
	{
		if (instanceId == null)
		{
			throw new ArgumentNullException("instanceId");
		}
		string text = Uri.UriSchemeHttp;
		string text2 = null;
		Uri result = null;
		try
		{
			using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
			{
				using DirectoryEntry directoryEntry = new DirectoryEntry("IIS://localhost/W3SVC/" + instanceId);
				PropertyValueCollection propertyValueCollection = directoryEntry.Properties["ServerBindings"];
				if (propertyValueCollection != null && 0 < propertyValueCollection.Count)
				{
					text2 = (string)propertyValueCollection[0];
				}
				if (string.IsNullOrEmpty(text2))
				{
					propertyValueCollection = directoryEntry.Properties["SecureBindings"];
					if (propertyValueCollection != null && 0 < propertyValueCollection.Count)
					{
						text2 = (string)propertyValueCollection[0];
						text = Uri.UriSchemeHttps;
					}
				}
			}
		}
		catch
		{
			throw;
		}
		if (string.IsNullOrEmpty(text2))
		{
			string[] array = text2.Split(':');
			if (3 == array.Length)
			{
				string text3 = array[2];
				if (string.IsNullOrEmpty(text3))
				{
					text3 = array[0];
					if (string.IsNullOrEmpty(text3))
					{
						text3 = Environment.MachineName;
					}
				}
				result = new Uri(text + Uri.SchemeDelimiter + text3 + ":" + array[1]);
			}
		}
		return result;
	}

	/// <summary>Obsolete.</summary>
	public SPVirtualServer GetSPVirtualServer()
	{
		SPVirtualServer result = null;
		if (null != WebApplication)
		{
			result = new SPVirtualServer(WebApplication, SPUrlZone.Default);
		}
		return result;
	}

	internal static ApplicationPool GetApplicationPool(int instanceId)
	{
		ApplicationPool result = null;
		using (DirectoryEntry directoryEntry = new DirectoryEntry("IIS://localhost/W3SVC/" + instanceId + "/Root"))
		{
			PropertyValueCollection propertyValueCollection = directoryEntry.Properties["AppPoolId"];
			if (propertyValueCollection != null && 0 < propertyValueCollection.Count)
			{
				string name = propertyValueCollection[0] as string;
				result = new ApplicationPool(name);
			}
		}
		return result;
	}
}
