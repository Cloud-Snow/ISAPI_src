using System;
using System.Diagnostics;
using System.Reflection;
using System.Text;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Microfeed;

internal static class MfDiagnostics
{
	internal static string CaptureCallStack()
	{
		StringBuilder stringBuilder = new StringBuilder();
		try
		{
			StackTrace stackTrace = new StackTrace(1, fNeedFileInfo: true);
			StackFrame[] frames = stackTrace.GetFrames();
			StackFrame[] array = frames;
			foreach (StackFrame stackFrame in array)
			{
				MethodBase method = stackFrame.GetMethod();
				stringBuilder.AppendFormat("{0}!{1} - {2}", method.Module, method.DeclaringType, method.Name);
				ParameterInfo[] parameters = method.GetParameters();
				stringBuilder.Append('(');
				ParameterInfo[] array2 = parameters;
				foreach (ParameterInfo parameterInfo in array2)
				{
					stringBuilder.AppendFormat("{0}: {1}", parameterInfo.Name, parameterInfo.ToString());
				}
				stringBuilder.Append(')');
				stringBuilder.AppendLine();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2363419u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicrofeedUtility.CaptureCallStack Error Capturing Callstack - Exception {0}", ex.ToString());
		}
		return stringBuilder.ToString();
	}
}
