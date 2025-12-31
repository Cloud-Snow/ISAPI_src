using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a single instance of a service that runs on a server.</summary>
[Guid("983C4B09-FBC0-4f4b-92BC-42FABF556ED5")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPServiceInstance : SPPersistedUpgradableObject
{
	[Persisted]
	private SPService m_Service;

	[Persisted]
	private bool m_timerJobError;

	private SPActionLink m_ManageLink;

	private SPActionLink m_ProvisionLink;

	/// <summary>Gets the display name that describes the service instance in the Administration user interface.</summary>
	/// <returns>A string that contains the name of the service instance.</returns>
	public override string TypeName => Service.TypeName;

	/// <summary>Gets the server on which the service instance is installed. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPServer" /> object that represents the server.</returns>
	public SPServer Server => (SPServer)base.Parent;

	/// <summary>Gets the service that owns this service instance.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPService" /> object that represents the service.</returns>
	public SPService Service => m_Service;

	/// <summary>Gets the name of this instance.</summary>
	/// <returns>A string that contains the name of the instance. </returns>
	public string Instance
	{
		get
		{
			return base.Name;
		}
		set
		{
			base.Name = value;
		}
	}

	/// <summary>Gets a list of the roles to which the service instance belongs, for classification on the Services on Server page in SharePoint Central Administration.</summary>
	/// <returns>A System.Collections.Generic.ICollection&lt;string&gt; that contains the list of roles, which, by default, includes SingleServer and WebFrontEnd.</returns>
	[Obsolete("Roles have been deprecated.")]
	public virtual ICollection<string> Roles => null;

	/// <summary>Gets a Boolean value that indicates whether the service instance is displayed in the user interface.</summary>
	/// <returns>true if the service instance is displayed in the user interface; otherwise, false.</returns>
	public virtual bool Hidden
	{
		get
		{
			if (!(Service != null))
			{
				return false;
			}
			return Service.Hidden;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the service is a system service.</summary>
	/// <returns>true if the service is a system service; otherwise, false.</returns>
	public virtual bool SystemService
	{
		get
		{
			if (!(Service != null))
			{
				return false;
			}
			return Service.SystemService;
		}
	}

	/// <summary>Gets the description of the service that is used in the Administration user interface.</summary>
	/// <returns>A string that contains a description of the service.</returns>
	public virtual string Description => string.Empty;

	internal bool TimerJobError
	{
		get
		{
			return m_timerJobError;
		}
		set
		{
			m_timerJobError = value;
		}
	}

	/// <summary>Gets a link object that represents the action that manages the service on the Services on Server page in SharePoint Central Administration.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPActionLink" /> object that represents the action.</returns>
	public virtual SPActionLink ManageLink
	{
		get
		{
			if (m_ManageLink == null)
			{
				m_ManageLink = new SPActionLink(SPActionLinkType.None);
			}
			return m_ManageLink;
		}
	}

	/// <summary>Gets a link object that represents the action that starts the service on the Services on Server page in SharePoint Central Administration.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPActionLink" /> object that represents the action.</returns>
	public virtual SPActionLink ProvisionLink
	{
		get
		{
			if (m_ProvisionLink == null)
			{
				m_ProvisionLink = new SPActionLink(SPActionLinkType.ObjectModel);
			}
			return m_ProvisionLink;
		}
	}

	/// <summary>Gets a link object that represents the action that stops the service on the Services on Server page in SharePoint Central Administration.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPActionLink" /> object that represents the action.</returns>
	public virtual SPActionLink UnprovisionLink
	{
		get
		{
			string promptMessage = SPResource.GetString("UnprovisioningServiceInstancePrompt", TypeName, Server.DisplayName);
			return new SPActionLink(SPActionLinkType.ObjectModel, null, promptMessage);
		}
	}

	public virtual SPActionLink ReprovisionLink
	{
		get
		{
			string promptMessage = SPResource.GetString("ReprovisionServiceInstancePrompt", TypeName, Server.DisplayName);
			return new SPActionLink(SPActionLinkType.ObjectModel, null, promptMessage);
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the object status is set to Online when the <see cref="M:Microsoft.SharePoint.Administration.SPServiceInstance.Provision" /> method is called.</summary>
	/// <returns>true if the status is set to Online; otherwise, false.</returns>
	protected virtual bool ProvisionUpdateStatus => true;

	/// <summary>Reserved for internal use.</summary>
	public SPServiceInstance()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPServiceInstance" /> class. </summary>
	/// <param name="name">The name of the service.</param>
	/// <param name="server">An <see cref="T:Microsoft.SharePoint.Administration.SPServer" /> object that represents the server on which the instance is installed.</param>
	/// <param name="service">An <see cref="T:Microsoft.SharePoint.Administration.SPService" /> object that represents the parent service for the instance. </param>
	protected SPServiceInstance(string name, SPServer server, SPService service)
		: base(name, server)
	{
		if (service == null)
		{
			throw new ArgumentNullException("service");
		}
		base.Status = SPObjectStatus.Disabled;
		m_Service = service;
	}

	/// <summary>Starts the service instance on the server.</summary>
	public override void Provision()
	{
		if (Server.Id != SPServer.Local.Id)
		{
			throw new SPException(string.Format(CultureInfo.InvariantCulture, SPResource.GetString("ServiceInstanceProvisionMismatch"), new object[3]
			{
				TypeName,
				SPServer.Local.DisplayName,
				Server.DisplayName
			}));
		}
		base.Provision();
		RunWithConcurrencyRetries(delegate
		{
			if (ProvisionUpdateStatus)
			{
				base.Status = SPObjectStatus.Online;
			}
			TimerJobError = false;
			Update();
		});
	}

	/// <summary>Stops the service instance on the server.</summary>
	public override void Unprovision()
	{
		base.Unprovision();
		base.Status = SPObjectStatus.Disabled;
		TimerJobError = false;
		Update();
	}

	public virtual bool ShouldProvision(SPServerRole serverRole)
	{
		if (serverRole == SPServerRole.Invalid)
		{
			ULS.SendTraceTag(8247523u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "SPServiceInstnace.ShouldProvision is receiving SPServerRole.Invalid as parameter");
		}
		return false;
	}
}
