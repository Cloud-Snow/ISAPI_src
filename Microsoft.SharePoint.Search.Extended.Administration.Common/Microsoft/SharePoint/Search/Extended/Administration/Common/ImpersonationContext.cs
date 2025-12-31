using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Security.Principal;
using System.Threading;

namespace Microsoft.SharePoint.Search.Extended.Administration.Common;

internal class ImpersonationContext : IDisposable
{
	[Flags]
	private enum TokenAccessRights
	{
		TOKEN_ASSIGN_PRIMARY = 1,
		TOKEN_DUPLICATE = 2,
		TOKEN_IMPERSONATE = 4,
		TOKEN_QUERY = 8,
		TOKEN_QUERY_SOURCE = 0x10,
		TOKEN_ADJUST_PRIVILEGES = 0x20,
		TOKEN_ADJUST_GROUPS = 0x40,
		TOKEN_ADJUST_DEFAULT = 0x80,
		TOKEN_ADJUST_SESSIONID = 0x100
	}

	private static class NativeMethods
	{
		[DllImport("advapi32.dll", CharSet = CharSet.Unicode, EntryPoint = "RevertToSelf", SetLastError = true)]
		internal static extern bool Win32RevertToSelf();

		[DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
		internal static extern int LogonUser(string fsd, string domain, string password, int fds, int sdf, ref IntPtr token);

		[DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
		internal static extern bool CloseHandle(IntPtr hObject);

		[DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
		internal static extern int DuplicateToken(IntPtr ExistingTokenHandle, TokenAccessRights SECURITY_IMPERSONATION_LEVEL, ref IntPtr DuplicateTokenHandle);
	}

	private const string AdvApi = "advapi32.dll";

	private const string Kernel = "kernel32.dll";

	private readonly WindowsIdentity originalID;

	private static Win32Exception NativeException => new Win32Exception(Marshal.GetLastWin32Error());

	private ImpersonationContext(WindowsIdentity originalID)
	{
		this.originalID = originalID;
	}

	public static ImpersonationContext ConditionalRevertToSelf()
	{
		if (AdminConfiguration.RevertToSelf)
		{
			return SaveThreadTokenAndRevertToSelf();
		}
		return new ImpersonationContext(null);
	}

	private static ImpersonationContext SaveThreadTokenAndRevertToSelf()
	{
		WindowsIdentity current = WindowsIdentity.GetCurrent();
		if (current == null)
		{
			return new ImpersonationContext(null);
		}
		if (!NativeMethods.Win32RevertToSelf())
		{
			throw NativeException;
		}
		return new ImpersonationContext(current);
	}

	private static void DisplayIdentityInformation(string message)
	{
		WindowsIdentity current = WindowsIdentity.GetCurrent();
		Console.WriteLine(message);
		Console.WriteLine("-------------------------------------------------------------");
		Console.WriteLine("\t\tThread Identity              : " + current.Name);
		Console.WriteLine("\t\tThread Impersonation level   : " + current.ImpersonationLevel);
		Console.WriteLine("\t\thToken                       : " + current.Token);
		Console.WriteLine("\t\tCalled by                    : " + Thread.CurrentPrincipal.Identity.Name);
		Console.WriteLine("\t\tIsAuthenticated              : " + Thread.CurrentPrincipal.Identity.IsAuthenticated);
	}

	public void Dispose()
	{
		if (originalID != null)
		{
			originalID.Impersonate();
		}
	}
}
