using System;
using System.IO;
using System.IO.MemoryMappedFiles;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.Win32;

namespace Microsoft.SharePoint.Administration;

public static class SPCircuitBreakerClient
{
	private const byte HealthFlag = 240;

	private const byte RotationFlag = 15;

	private const string CircuitBreakerIpcDefault = "Global\\CBMMIO";

	private static readonly bool IsSpo = SPGlobal.IsSPO;

	private static Lazy<string> m_mmIoValue = new Lazy<string>(delegate
	{
		string text = Registry.GetValue("HKEY_LOCAL_MACHINE\\SOFTWARE\\Microsoft\\SharePointGrid\\NlbMonitoring", "CBMMIO", "Global\\CBMMIO") as string;
		return (!string.IsNullOrWhiteSpace(text)) ? text : "Global\\CBMMIO";
	});

	private static string CircuitBreakerIpc => m_mmIoValue.Value;

	public static SPRotationStatus GetRotationStatus()
	{
		SPRotationStatus result = new SPRotationStatus(isHealthy: true, isInRotation: true);
		if (IsSpo)
		{
			MemoryMappedFile memoryMappedFile = null;
			MemoryMappedViewAccessor memoryMappedViewAccessor = null;
			try
			{
				memoryMappedFile = MemoryMappedFile.OpenExisting(CircuitBreakerIpc, MemoryMappedFileRights.Read, HandleInheritability.None);
				memoryMappedViewAccessor = memoryMappedFile.CreateViewAccessor(0L, 1L, MemoryMappedFileAccess.Read);
				byte b = memoryMappedViewAccessor.ReadByte(0L);
				result = new SPRotationStatus((b & 0xF0) == 240, (b & 0xF) == 15);
				return result;
			}
			catch (FileNotFoundException)
			{
				ULS.SendTraceTag(7942814u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Verbose, "Unable to open shared memory segment to determine rotation status. Shared segment not found. Assuming in-rotation.");
			}
			catch (UnauthorizedAccessException)
			{
				ULS.SendTraceTag(7942815u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "Unable to open shared memory segment to determine rotation status. Shared segment was found, but access was prevented via ACL. Assuming in-rotation.");
			}
			catch (Exception ex3)
			{
				ULS.SendExceptionExTag(7942816u, ULSCat.msoulscat_WSS_AspRuntime, ex3, "SPRotationStatus.cs", "An unknow error occurred attempting to read rotation status from the shared memory segment.");
				throw;
			}
			finally
			{
				memoryMappedViewAccessor?.Dispose();
				memoryMappedFile?.Dispose();
			}
		}
		return result;
	}
}
