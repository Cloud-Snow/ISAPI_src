using System;
using System.Globalization;
using System.Security;
using System.Security.Permissions;

namespace Microsoft.Office.SecureStoreService.Server.Security;

[Serializable]
public sealed class SecureStorePermission : CodeAccessPermission, IUnrestrictedPermission
{
	public const string Version = "1";

	private SecureStoreAccess _state;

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

	public SecureStorePermission(PermissionState state)
	{
		if (PermissionState.Unrestricted == state)
		{
			_state = SecureStoreAccess.RestrictedCredentials;
		}
		else
		{
			_state = SecureStoreAccess.None;
		}
	}

	public bool IsUnrestricted()
	{
		return _state == SecureStoreAccess.RestrictedCredentials;
	}

	public override IPermission Copy()
	{
		SecureStorePermission secureStorePermission = new SecureStorePermission(PermissionState.None);
		secureStorePermission.Access = Access;
		return secureStorePermission;
	}

	public override IPermission Intersect(IPermission target)
	{
		if (target == null)
		{
			return null;
		}
		if (target is SecureStorePermission secureStorePermission)
		{
			SecureStorePermission secureStorePermission2 = new SecureStorePermission(PermissionState.None);
			secureStorePermission2.Access = ((Access > secureStorePermission.Access) ? secureStorePermission.Access : Access);
			return secureStorePermission2;
		}
		throw new ArgumentNullException("target");
	}

	public override IPermission Union(IPermission target)
	{
		if (target == null)
		{
			return Copy();
		}
		if (target is SecureStorePermission secureStorePermission)
		{
			SecureStorePermission secureStorePermission2 = new SecureStorePermission(PermissionState.None);
			secureStorePermission2.Access = ((Access < secureStorePermission.Access) ? secureStorePermission.Access : Access);
			return secureStorePermission2;
		}
		throw new ArgumentNullException("target");
	}

	public override bool IsSubsetOf(IPermission target)
	{
		if (target == null)
		{
			return false;
		}
		if (target is SecureStorePermission secureStorePermission)
		{
			return Access <= secureStorePermission.Access;
		}
		throw new ArgumentNullException("target");
	}

	public override SecurityElement ToXml()
	{
		SecurityElement securityElement = new SecurityElement("IPermission");
		Type type = GetType();
		securityElement.AddAttribute("class", type.AssemblyQualifiedName);
		securityElement.AddAttribute("version", "1");
		if (IsUnrestricted())
		{
			securityElement.AddAttribute("Unrestricted", "True");
		}
		else
		{
			securityElement.AddAttribute("Access", Convert.ToString(Access, CultureInfo.InvariantCulture));
		}
		return securityElement;
	}

	public override void FromXml(SecurityElement securityElement)
	{
		if (securityElement == null)
		{
			throw new ArgumentNullException("securityElement");
		}
		bool flag = false;
		string text = securityElement.Attribute("Unrestricted");
		if (text != null)
		{
			flag = Convert.ToBoolean(text, CultureInfo.InvariantCulture);
			if (flag)
			{
				Access = SecureStoreAccess.RestrictedCredentials;
			}
		}
		if (flag)
		{
			return;
		}
		text = securityElement.Attribute("Access");
		if (text != null)
		{
			switch (Convert.ToString(text, CultureInfo.InvariantCulture))
			{
			case "None":
				Access = SecureStoreAccess.None;
				break;
			case "Minimal":
				Access = SecureStoreAccess.Minimal;
				break;
			case "Credentials":
				Access = SecureStoreAccess.Credentials;
				break;
			case "RestrictedCredentials":
				Access = SecureStoreAccess.RestrictedCredentials;
				break;
			default:
				Access = SecureStoreAccess.None;
				break;
			}
		}
	}
}
