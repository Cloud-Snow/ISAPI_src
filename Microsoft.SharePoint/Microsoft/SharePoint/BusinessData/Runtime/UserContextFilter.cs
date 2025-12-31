using System;
using System.Globalization;
using System.Security;
using System.Security.Permissions;
using System.Security.Principal;
using System.ServiceModel;
using System.Text;
using System.Threading;
using System.Web;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.IdentityModel.Claims;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.SharedService;
using Microsoft.SharePoint.Utilities.Win32;
using Microsoft.Win32;

namespace Microsoft.SharePoint.BusinessData.Runtime;

internal class UserContextFilter : SystemFilter
{
	private enum ContextType
	{
		QualifiedUserName,
		MachineId
	}

	private readonly byte[] MachineGuidMask = new byte[16]
	{
		60, 247, 169, 207, 224, 136, 67, 26, 171, 18,
		154, 135, 15, 193, 115, 222
	};

	private static SecurityPermission securityPermission = new SecurityPermission(SecurityPermissionFlag.ControlPrincipal);

	private static RegistryPermission registryPermission = new RegistryPermission(RegistryPermissionAccess.Read, "HKEY_LOCAL_MACHINE\\SOFTWARE\\Microsoft\\Cryptography");

	private ITypeDescriptor userContextTypeDescriptor;

	private ContextType contextType;

	private static string storedMAC;

	public UserContextFilter(IFilterDescriptor fd)
		: base(fd)
	{
		if (base.FilterValuesTDCount != 1)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_UserContextFilter_cs0"), new object[2]
			{
				base.FilterDescriptor.Id,
				base.FilterValuesTDCount
			}), base.FilterDescriptor, "TypeDescriptors", ExceptionHelper.Instance);
		}
		INamedPropertyDictionary properties = base.FilterDescriptor.GetProperties();
		if (properties.TryGetValue("UserContextType", out var value))
		{
			string value2 = value as string;
			if (!string.IsNullOrEmpty(value2))
			{
				try
				{
					contextType = (ContextType)Enum.Parse(typeof(ContextType), value2);
				}
				catch (ArgumentException)
				{
					throw new InvalidMetadataPropertyException("UserContextType", base.FilterDescriptor.Name, typeof(IFilterDescriptor), ExceptionHelper.Instance);
				}
			}
		}
		userContextTypeDescriptor = base.FilterDescriptor.GetTypeDescriptors()[0];
		Type dotNetType = userContextTypeDescriptor.GetParameter().TypeReflector.GetDotNetType(userContextTypeDescriptor);
		if (!dotNetType.Equals(typeof(string)))
		{
			throw new InvalidMetadataObjectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_UserContextFilter_cs1"), base.FilterDescriptor, "FilterType", ExceptionHelper.Instance);
		}
	}

	internal override void SetValue()
	{
		string text = null;
		if (contextType == ContextType.MachineId)
		{
			if (storedMAC == null)
			{
				RegistryKey registryKey = null;
				object obj = null;
				registryPermission.Assert();
				try
				{
					registryKey = Registry.LocalMachine.OpenSubKey("SOFTWARE\\Microsoft\\Cryptography");
					if (registryKey != null)
					{
						obj = registryKey.GetValue("MachineGuid");
					}
				}
				catch (SecurityException)
				{
					throw new InvalidOperationException();
				}
				finally
				{
					registryKey?.Close();
					CodeAccessPermission.RevertAssert();
				}
				if (obj == null && IntPtr.Size == 4)
				{
					obj = ReadRegKey(RegistryBaseKeys.HKEY_LOCAL_MACHINE, "SOFTWARE\\Microsoft\\Cryptography", "MachineGUID");
				}
				if (obj != null)
				{
					string text2 = obj as string;
					if (!string.IsNullOrEmpty(text2))
					{
						byte[] array = new Guid(text2).ToByteArray();
						for (int i = 0; i < 16; i++)
						{
							array[i] ^= MachineGuidMask[i];
						}
						storedMAC = new Guid(array).ToString();
					}
				}
				if (storedMAC == null)
				{
					throw new InvalidOperationException();
				}
			}
			text = storedMAC;
		}
		else
		{
			IIdentity identity = Thread.CurrentPrincipal.Identity;
			if (identity != null && identity.IsAuthenticated)
			{
				if (identity is WindowsIdentity windowsIdentity)
				{
					text = windowsIdentity.Name;
				}
				else if (identity is ClaimsIdentity)
				{
					string userIdentifierEncodedClaim = SPClaimProviderManager.Local.GetUserIdentifierEncodedClaim(identity);
					AccessControlEntryStruct ace = new AccessControlEntryStruct(userIdentifierEncodedClaim, null, null, 0uL);
					text = BdcAccessControlList.TranslateAceToFriendlyString(ace);
				}
			}
			if (text == null)
			{
				if (HttpContext.Current == null && ServiceSecurityContext.Current == null && identity is GenericIdentity)
				{
					securityPermission.Assert();
					try
					{
						text = WindowsIdentity.GetCurrent().Name;
					}
					finally
					{
						CodeAccessPermission.RevertAssert();
					}
				}
				else
				{
					text = "NT Authority\\Anonymous Logon";
				}
			}
		}
		base[userContextTypeDescriptor] = text;
	}

	[SecurityPermission(SecurityAction.Assert, UnmanagedCode = true)]
	private static string ReadRegKey(UIntPtr rootKey, string keyPath, string valueName)
	{
		try
		{
			if (AdvApi.NativeMethods.RegOpenKeyEx(rootKey, keyPath, 0, (RegistryAccessRights)131353, out var phkResult) == Win32Error.ERROR_SUCCESS)
			{
				string result = null;
				try
				{
					int lpcbData = 1024;
					RegistryValueType lpType = RegistryValueType.REG_SZ;
					StringBuilder stringBuilder = new StringBuilder(lpcbData);
					if (AdvApi.NativeMethods.RegQueryValueEx(phkResult, valueName, IntPtr.Zero, ref lpType, stringBuilder, ref lpcbData) == Win32Error.ERROR_SUCCESS)
					{
						result = stringBuilder.ToString();
					}
				}
				finally
				{
					AdvApi.NativeMethods.RegCloseKey(phkResult);
				}
				return result;
			}
		}
		catch
		{
		}
		return null;
	}
}
