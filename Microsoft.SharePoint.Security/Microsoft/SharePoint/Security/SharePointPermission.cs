using System;
using System.Globalization;
using System.Security;
using System.Security.Permissions;

namespace Microsoft.SharePoint.Security;

/// <summary>Represents a custom permission that controls the ability to access Microsoft SharePoint Products and Technologies. This class cannot be inherited. </summary>
[Serializable]
public sealed class SharePointPermission : CodeAccessPermission, IUnrestrictedPermission
{
	private bool _objectModel;

	private bool _unsafeSaveOnGet;

	private bool _impersonate;

	/// <summary>Gets or sets a value indicating whether use of the SharePoint object model is allowed. </summary>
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
	/// <returns>true if saving to the database on an HTTP-GET request is allowed; otherwise, false.</returns>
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

	/// <summary>Determines whether the current instance of the permission has unrestricted access to the resources protected by the permission. </summary>
	/// <returns>true if the current permission is unrestricted; otherwise, false.</returns>
	public bool IsUnrestricted()
	{
		if (_objectModel && _unsafeSaveOnGet)
		{
			return _impersonate;
		}
		return false;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Security.SharePointPermission" /> class.</summary>
	/// <param name="state">One of the System.Security.Permissions.PermissionState values.</param>
	public SharePointPermission(PermissionState state)
	{
		if (PermissionState.Unrestricted == state)
		{
			_objectModel = true;
			_unsafeSaveOnGet = true;
			_impersonate = true;
		}
	}

	/// <summary>Creates and returns an identical copy of the current permission object. </summary>
	/// <returns>System.Security.IPermission A copy of the current permission object.</returns>
	public override IPermission Copy()
	{
		SharePointPermission sharePointPermission = new SharePointPermission(PermissionState.None);
		sharePointPermission._objectModel = _objectModel;
		sharePointPermission._unsafeSaveOnGet = _unsafeSaveOnGet;
		sharePointPermission._impersonate = _impersonate;
		return sharePointPermission;
	}

	/// <summary>Returns the logical intersection of two SharePointPermission instances.</summary>
	/// <returns>System.Security.IPermission A new SharePointPermission that represents the intersection of the current instance and the target parameter. If the intersection is empty, the method returns a null reference (Nothing in Visual Basic).</returns>
	/// <param name="target">The SharePointPermission instance to intersect with the current instance.</param>
	public override IPermission Intersect(IPermission target)
	{
		if (target == null)
		{
			return null;
		}
		try
		{
			SharePointPermission sharePointPermission = (SharePointPermission)target;
			SharePointPermission sharePointPermission2 = new SharePointPermission(PermissionState.None);
			sharePointPermission2._objectModel = _objectModel && sharePointPermission._objectModel;
			sharePointPermission2._unsafeSaveOnGet = _unsafeSaveOnGet && sharePointPermission._unsafeSaveOnGet;
			sharePointPermission2._impersonate = _impersonate && sharePointPermission._impersonate;
			if (sharePointPermission2._objectModel || sharePointPermission2._unsafeSaveOnGet || sharePointPermission2._impersonate)
			{
				return sharePointPermission2;
			}
			return null;
		}
		catch (InvalidCastException)
		{
			throw new ArgumentException();
		}
	}

	/// <summary>Creates a permission that is the union of the current permission and the specified permission. </summary>
	/// <returns>System.Security.IPermission A new permission that represents the union of the current permission and the specified permission.</returns>
	/// <param name="target"></param>
	public override IPermission Union(IPermission target)
	{
		if (target == null)
		{
			return Copy();
		}
		try
		{
			SharePointPermission sharePointPermission = (SharePointPermission)target;
			SharePointPermission sharePointPermission2 = new SharePointPermission(PermissionState.None);
			sharePointPermission2._objectModel = _objectModel || sharePointPermission._objectModel;
			sharePointPermission2._unsafeSaveOnGet = _unsafeSaveOnGet || sharePointPermission._unsafeSaveOnGet;
			sharePointPermission2._impersonate = _impersonate || sharePointPermission._impersonate;
			if (sharePointPermission2._objectModel || sharePointPermission2._unsafeSaveOnGet || sharePointPermission2._impersonate)
			{
				return sharePointPermission2;
			}
			return null;
		}
		catch (InvalidCastException)
		{
			throw new ArgumentException();
		}
	}

	/// <summary>Determines whether the current permission is a subset of the specified permission. </summary>
	/// <returns>true if the current permission is a subset of the specified permission; otherwise, false.</returns>
	/// <param name="target">A permission that is to be tested for the subset relationship. This permission must be the same type as the current permission.</param>
	public override bool IsSubsetOf(IPermission target)
	{
		if (target == null)
		{
			if (!_objectModel && !_unsafeSaveOnGet)
			{
				return !_impersonate;
			}
			return false;
		}
		try
		{
			SharePointPermission sharePointPermission = (SharePointPermission)target;
			if (_objectModel && !sharePointPermission._objectModel)
			{
				return false;
			}
			if (_unsafeSaveOnGet && !sharePointPermission._unsafeSaveOnGet)
			{
				return false;
			}
			if (_impersonate && !sharePointPermission._impersonate)
			{
				return false;
			}
			return true;
		}
		catch (InvalidCastException)
		{
			throw new ArgumentException();
		}
	}

	/// <summary>Creates an XML encoding of the permission object and its current state. </summary>
	/// <returns>System.Security.SecurityElement An XML encoding of the permission object, including any state information.</returns>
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
			if (_objectModel)
			{
				securityElement.AddAttribute("ObjectModel", "True");
			}
			if (_unsafeSaveOnGet)
			{
				securityElement.AddAttribute("UnsafeSaveOnGet", "True");
			}
			if (_impersonate)
			{
				securityElement.AddAttribute("Impersonate", "True");
			}
		}
		return securityElement;
	}

	/// <summary>Reconstructs a SharePointPermission object from an XML encoding.</summary>
	/// <param name="securityElement">The XML encoding from which to reconstruct the SharePointPermission.</param>
	public override void FromXml(SecurityElement securityElement)
	{
		bool flag = false;
		_objectModel = false;
		_unsafeSaveOnGet = false;
		_impersonate = false;
		ValidateElement(securityElement);
		string text = securityElement.Attribute("Unrestricted");
		if (text != null)
		{
			flag = Convert.ToBoolean(text);
			if (flag)
			{
				_objectModel = true;
				_unsafeSaveOnGet = true;
				_impersonate = true;
			}
		}
		if (!flag)
		{
			text = securityElement.Attribute("ObjectModel");
			if (text != null)
			{
				_objectModel = Convert.ToBoolean(text);
			}
			text = securityElement.Attribute("UnsafeSaveOnGet");
			if (text != null)
			{
				_unsafeSaveOnGet = Convert.ToBoolean(text);
			}
			text = securityElement.Attribute("Impersonate");
			if (text != null)
			{
				_impersonate = Convert.ToBoolean(text);
			}
		}
	}

	internal static void ValidateElement(SecurityElement securityElement)
	{
		string tag = securityElement.Tag;
		if (string.Compare(tag, "IPermission", ignoreCase: false, CultureInfo.InvariantCulture) != 0 && string.Compare(tag, "Permission", ignoreCase: false, CultureInfo.InvariantCulture) != 0)
		{
			throw new ArgumentException();
		}
		string text = securityElement.Attribute("version");
		if (text == null || string.Compare(text, "1", ignoreCase: false, CultureInfo.InvariantCulture) != 0)
		{
			throw new ArgumentException();
		}
	}
}
