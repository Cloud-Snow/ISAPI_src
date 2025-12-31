using System;
using System.IO;
using System.Web;
using System.Web.Services;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.SharePoint.SoapServer;

public class GenericService : WebService
{
	private static int MaxStreamLogSize = ((!ULS.ShouldTrace(UlsCat, ULSTraceLevel.Verbose)) ? 2048 : (MaxStreamLogSize = 60000));

	internal static ULSCat UlsCat => ULSCat.msoulscat_SPS_UserProfiles;

	public GenericService()
	{
		LogSoapMethod();
	}

	private static void LogSoapMethod()
	{
		try
		{
			ULSCat ulsCat = UlsCat;
			ULSTraceLevel level = ULSTraceLevel.Medium;
			if (!ULS.ShouldTrace(ulsCat, level))
			{
				return;
			}
			HttpContext current = HttpContext.Current;
			if (current == null)
			{
				return;
			}
			HttpRequest request = current.Request;
			if (request == null)
			{
				return;
			}
			string text = request.Headers["SoapAction"];
			if (!string.IsNullOrEmpty(text))
			{
				ULS.SendTraceTag(1719035699u, ulsCat, level, "SoapAction: {0}", text);
			}
			using TextReader textReader = new StreamReader(request.InputStream);
			long position = request.InputStream.Position;
			request.InputStream.Position = 0L;
			int num = checked((int)Math.Min(MaxStreamLogSize, request.InputStream.Length));
			char[] array = new char[num];
			textReader.Read(array, 0, num);
			request.InputStream.Position = position;
			ULS.SendTraceTag(1719035700u, ulsCat, level, new string(array));
		}
		catch (Exception)
		{
		}
	}

	protected override void Dispose(bool disposing)
	{
		base.Dispose(disposing);
		if (!disposing)
		{
			return;
		}
		HttpContext current = HttpContext.Current;
		if (current != null)
		{
			IDisposable disposable = (SPSite)current.Items["HttpHandlerSPSite"];
			if (disposable != null)
			{
				disposable.Dispose();
				current.Items["HttpHandlerSPSite"] = null;
			}
			IDisposable disposable2 = (SPWeb)current.Items["HttpHandlerSPWeb"];
			if (disposable2 != null)
			{
				disposable2.Dispose();
				current.Items["HttpHandlerSPSite"] = null;
			}
		}
	}
}
