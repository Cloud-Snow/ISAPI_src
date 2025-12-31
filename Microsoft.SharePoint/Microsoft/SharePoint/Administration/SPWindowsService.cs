using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a Windows service that is installed on one or more servers in the server farm.</summary>
[Guid("914E6AD5-6504-4691-AFEE-ABDB42520258")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPWindowsService : SPService
{
	private SPProcessIdentity m_CreationTimeProcessIdentity;

	/// <summary>Gets the process identity that represents the Internet Information Services (IIS) application pool and Windows service account for the Windows service.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPProcessIdentity" /> object that represents the process identity.</returns>
	public SPProcessIdentity ProcessIdentity
	{
		get
		{
			if (m_CreationTimeProcessIdentity != null)
			{
				return m_CreationTimeProcessIdentity;
			}
			return GetChild<SPProcessIdentity>();
		}
	}

	/// <summary>Reserved for internal use only. </summary>
	public SPWindowsService()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPWindowsService" /> class. </summary>
	/// <param name="name">A string that contains the name of the new service. </param>
	/// <param name="farm">An <see cref="T:Microsoft.SharePoint.Administration.SPFarm" /> object that represents the server farm in which to create the service. </param>
	protected SPWindowsService(string name, SPFarm farm)
		: base(name, farm)
	{
		m_CreationTimeProcessIdentity = new SPProcessIdentity(string.Empty, this);
	}

	/// <summary>Causes the service to update its state and propagate the changes throughout the farm.</summary>
	public override void Update()
	{
		bool wasCreated = base.WasCreated;
		base.Update();
		if (!wasCreated)
		{
			if (base.Id != m_CreationTimeProcessIdentity.ParentId)
			{
				m_CreationTimeProcessIdentity = null;
			}
			else
			{
				m_CreationTimeProcessIdentity.Update();
			}
			m_CreationTimeProcessIdentity = null;
		}
	}

	protected internal virtual void OnPasswordChange(SPManagedAccount.EventType eventType)
	{
	}

	internal virtual void ProvisionCredentials()
	{
	}

	/// <summary>Updates the credentials for the Windows service when its username or password changes.</summary>
	/// <param name="formerUsername">A string that contains the former user name for the service.</param>
	public virtual void UpdateCredentials(string formerUsername)
	{
	}
}
