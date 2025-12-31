using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class AdministrationCredentials : CredentialsBase
{
	internal override string UserName
	{
		get
		{
			string result = null;
			SPGlobalAdmin sPGlobalAdmin = null;
			ApplicationPool applicationPool = null;
			try
			{
				sPGlobalAdmin = new SPGlobalAdmin();
				applicationPool = new ApplicationPool(sPGlobalAdmin.AdminPortApplicationPoolId);
				if (applicationPool.Exists)
				{
					result = applicationPool.UserName;
				}
			}
			finally
			{
				applicationPool?.Dispose();
				sPGlobalAdmin?.Close();
			}
			return result;
		}
	}

	internal override void Validate(string username, string password)
	{
		throw new NotSupportedException();
	}

	internal override void Update(string username, string password)
	{
		throw new NotSupportedException();
	}

	/// <summary>Obsolete.</summary>
	public AdministrationCredentials()
	{
	}
}
