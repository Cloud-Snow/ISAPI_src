using System;
using System.Security;
using System.Security.Permissions;

namespace Microsoft.SharePoint.Security;

/// <summary>Allows security actions for SharePointPermission to be applied to code using declarative security. This class cannot be inherited. </summary>
[AttributeUsage(AttributeTargets.All, AllowMultiple = true)]
[Serializable]
public sealed class SharePointPermissionAttribute : CodeAccessSecurityAttribute
{
	private bool _objectModel;

	private bool _unsafeSaveOnGet;

	private bool _impersonate;

	/// <summary>Gets or sets a value indicating whether full (unrestricted) permission is declared to the resource protected by the attribute. </summary>
	/// <returns>true if full permission to the protected resource is declared; otherwise, false.</returns>
	public new bool Unrestricted
	{
		get
		{
			if (_objectModel && _unsafeSaveOnGet)
			{
				return _impersonate;
			}
			return false;
		}
		set
		{
			_objectModel = value;
			_unsafeSaveOnGet = value;
			_impersonate = value;
		}
	}

	/// <summary>Gets or sets a value indicating whether use of the Microsoft SharePoint Products and Technologies object model is allowed.</summary>
	/// <returns>true if object model use is allowed; otherwise, false.</returns>
	public bool ObjectModel
	{
		get
		{
			return _objectModel;
		}
		set
		{
			_objectModel = value;
		}
	}

	/// <summary>Gets or sets a value indicating whether saving to the Microsoft SharePoint Products and Technologies database is allowed during an HTTP-GET request.</summary>
	/// <returns>true if saving to the SharePoint database on an HTTP-GET request is allowed; otherwise, false.</returns>
	public bool UnsafeSaveOnGet
	{
		get
		{
			return _unsafeSaveOnGet;
		}
		set
		{
			_unsafeSaveOnGet = value;
		}
	}

	public bool Impersonate
	{
		get
		{
			return _impersonate;
		}
		set
		{
			_impersonate = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Security.SharePointPermissionAttribute" /> class with the specified SecurityAction.</summary>
	/// <param name="action">One of the SecurityAction values.</param>
	public SharePointPermissionAttribute(SecurityAction action)
		: base(action)
	{
	}

	/// <summary>Creates and returns a new SharePointPermission object.</summary>
	/// <returns>System.Security.IPermission A SharePointPermission that corresponds to this attribute.</returns>
	public override IPermission CreatePermission()
	{
		if (Unrestricted)
		{
			return new SharePointPermission(PermissionState.Unrestricted);
		}
		SharePointPermission sharePointPermission = new SharePointPermission(PermissionState.None);
		sharePointPermission.ObjectModel = _objectModel;
		sharePointPermission.UnsafeSaveOnGet = _unsafeSaveOnGet;
		sharePointPermission.Impersonate = _impersonate;
		return sharePointPermission;
	}
}
