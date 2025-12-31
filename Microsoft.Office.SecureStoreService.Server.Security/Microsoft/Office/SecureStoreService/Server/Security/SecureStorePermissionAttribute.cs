using System;
using System.Security;
using System.Security.Permissions;

namespace Microsoft.Office.SecureStoreService.Server.Security;

[AttributeUsage(AttributeTargets.All, AllowMultiple = true)]
public sealed class SecureStorePermissionAttribute : CodeAccessSecurityAttribute
{
	private SecureStoreAccess _state;

	public new bool Unrestricted
	{
		get
		{
			return Access == SecureStoreAccess.RestrictedCredentials;
		}
		set
		{
			_state = (value ? SecureStoreAccess.RestrictedCredentials : SecureStoreAccess.None);
		}
	}

	public SecureStoreAccess Access
	{
		get
		{
			return _state;
		}
		set
		{
			_state = value;
		}
	}

	public SecureStorePermissionAttribute(SecurityAction action)
		: base(action)
	{
	}

	public override IPermission CreatePermission()
	{
		if (Unrestricted)
		{
			return new SecureStorePermission(PermissionState.Unrestricted);
		}
		SecureStorePermission secureStorePermission = new SecureStorePermission(PermissionState.None);
		secureStorePermission.Access = Access;
		return secureStorePermission;
	}
}
