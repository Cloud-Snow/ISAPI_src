using System.Collections;
using System.Globalization;
using System.Security.Cryptography.X509Certificates;

namespace Microsoft.Office.Server.Metabase;

internal sealed class WebSite : MetabaseObject
{
	public const string RootApplicationName = "root";

	public long SiteID
	{
		get
		{
			string name = base.Name;
			if (name == null || name.Length == 0)
			{
				return 0L;
			}
			return long.Parse(name, CultureInfo.InvariantCulture.NumberFormat);
		}
	}

	public VirtualDirectory RootApplication => VirtualDirectories["root"];

	public VirtualDirectoryCollection VirtualDirectories => new VirtualDirectoryCollection(MetabasePath);

	public string ServerComment
	{
		get
		{
			return base.Properties["ServerComment"].Value as string;
		}
		set
		{
			base.Properties["ServerComment"].Value = value;
		}
	}

	public IList ServerBindings => base.Properties["ServerBindings"];

	public IList SecureBindings => base.Properties["SecureBindings"];

	public IList AuthenticationProviders => base.Properties["NTAuthenticationProviders"];

	public AuthenticationMethods AuthenticationMethods
	{
		get
		{
			if (base.Properties["AuthFlags"].Value == null)
			{
				return AuthenticationMethods.Undefined;
			}
			return (AuthenticationMethods)base.Properties["AuthFlags"].Value;
		}
		set
		{
			base.Properties["AuthFlags"].Value = value;
		}
	}

	public bool AutoStart
	{
		get
		{
			return (bool)base.Properties["ServerAutoStart"].Value;
		}
		set
		{
			base.Properties["ServerAutoStart"].Value = value;
		}
	}

	public byte[] SslCertificateHash
	{
		get
		{
			GetPropertyValue("SSLCertHash", out var value);
			return value;
		}
		set
		{
			SetPropertyValue("SSLCertHash", value);
		}
	}

	public string SslStoreName
	{
		get
		{
			return base.Properties["SSLStoreName"].Value as string;
		}
		set
		{
			base.Properties["SSLStoreName"].Value = value;
		}
	}

	public X509Store SslStore
	{
		get
		{
			string sslStoreName = SslStoreName;
			if (sslStoreName == null || sslStoreName.Length == 0)
			{
				return null;
			}
			return new X509Store(sslStoreName, StoreLocation.LocalMachine);
		}
	}

	public X509Certificate2 SslCertificate
	{
		get
		{
			byte[] sslCertificateHash = SslCertificateHash;
			if (sslCertificateHash == null || sslCertificateHash.Length == 0)
			{
				return null;
			}
			X509Store sslStore = SslStore;
			if (sslStore == null)
			{
				return null;
			}
			X509Certificate2 result = null;
			sslStore.Open(OpenFlags.ReadWrite);
			try
			{
				X509Certificate2Enumerator enumerator = sslStore.Certificates.GetEnumerator();
				while (enumerator.MoveNext())
				{
					X509Certificate2 current = enumerator.Current;
					if (ArrayEquals(current.GetCertHash(), sslCertificateHash))
					{
						result = current;
						break;
					}
				}
			}
			finally
			{
				sslStore.Close();
			}
			return result;
		}
	}

	public void DeleteRootApplication()
	{
		VirtualDirectories.Remove("root");
	}

	private static bool ArrayEquals(byte[] array1, byte[] array2)
	{
		if (array1 == null && array2 == null)
		{
			return true;
		}
		if (array1 == null || array2 == null)
		{
			return false;
		}
		if (array1.Length != array2.Length)
		{
			return false;
		}
		for (int i = 0; i < array1.Length; i = checked(i + 1))
		{
			if (array1[i] != array2[i])
			{
				return false;
			}
		}
		return true;
	}
}
