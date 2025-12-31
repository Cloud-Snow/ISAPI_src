using System;
using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing.Internal;

namespace Microsoft.SharePoint.Publishing.Administration;

[Guid("584CC7F1-6D15-4296-9494-B37EFBE9938E")]
[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
internal sealed class ContentDeploymentPathCredential : SPPersistedObject
{
	[Persisted]
	private Guid pathId;

	[Persisted]
	private string userId;

	[Persisted]
	private SPEncryptedString encryptedPassword;

	private SecureString password;

	private bool passwordSet;

	internal string UserId
	{
		get
		{
			return userId;
		}
		set
		{
			userId = value;
		}
	}

	internal SecureString Password
	{
		get
		{
			if (!passwordSet)
			{
				if (!(encryptedPassword == null))
				{
					return GetSecureStringValue(encryptedPassword);
				}
				return null;
			}
			return password;
		}
		set
		{
			password = value;
			passwordSet = true;
		}
	}

	public ContentDeploymentPathCredential()
	{
	}

	private ContentDeploymentPathCredential(string name, SPPersistedObject parent, Guid pathId)
		: base(name, parent)
	{
		this.pathId = pathId;
	}

	internal static ContentDeploymentPathCredential CreateNew(Guid pathId)
	{
		string name = string.Format(CultureInfo.InvariantCulture, "CD Path Credential for Path with Id: {0},", new object[1] { pathId });
		return new ContentDeploymentPathCredential(name, Store.GetAdminWssService(), pathId);
	}

	internal static ContentDeploymentPathCredential GetInstance(Guid credentialId)
	{
		ContentDeploymentPathCredentialCollection contentDeploymentPathCredentialCollection = new ContentDeploymentPathCredentialCollection();
		return contentDeploymentPathCredentialCollection.GetValue<ContentDeploymentPathCredential>(credentialId);
	}

	public override void Update()
	{
		if (passwordSet)
		{
			if (encryptedPassword == null)
			{
				encryptedPassword = new SPEncryptedString(null, this);
			}
			if (encryptedPassword != null)
			{
				SetSecureStringValue(encryptedPassword, password);
			}
		}
		base.Update();
	}

	private static SecureString GetSecureStringValue(SPEncryptedString encryptedString)
	{
		SecureString secureString = null;
		ContentDeploymentJobUtils.RetryWithProcessAccount(delegate
		{
			secureString = encryptedString.SecureStringValue;
		}, (Exception ex) => ex is SecurityException);
		return secureString;
	}

	private static void SetSecureStringValue(SPEncryptedString encryptedString, SecureString value)
	{
		ContentDeploymentJobUtils.RetryWithProcessAccount(delegate
		{
			encryptedString.UpdateSecureStringValue(value);
		}, (Exception ex) => ex is SecurityException);
	}
}
