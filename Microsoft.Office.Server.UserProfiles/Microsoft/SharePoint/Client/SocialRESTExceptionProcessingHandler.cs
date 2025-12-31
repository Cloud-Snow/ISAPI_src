using System;
using System.Net;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Social;

namespace Microsoft.SharePoint.Client;

[ClientServiceProcessingHandler]
public class SocialRESTExceptionProcessingHandler : ClientServiceProcessingHandler
{
	protected override void Initialize(ClientServiceHost serviceHost)
	{
		if (serviceHost == null)
		{
			throw new ArgumentNullException("serviceHost");
		}
		base.Initialize(serviceHost);
		serviceHost.RequestExecuting += serviceHost_RequestExecuting;
		serviceHost.RequestExecuted += serviceHost_RequestExecuted;
	}

	private void serviceHost_RequestExecuted(object sender, ClientServiceEventArgs e)
	{
		ULS.SendTraceTag(2200329u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "serviceHost_RequestExecuted");
	}

	private void serviceHost_RequestExecuting(object sender, ClientServiceEventArgs e)
	{
		ULS.SendTraceTag(2200330u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "serviceHost_RequestExecuting");
		int num = 0;
		foreach (object requestedObject in e.RequestedObjects)
		{
			ULS.SendTraceTag(2200331u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "RequestingObject[{0}]: Type={1}, Object={2}", checked(num++), requestedObject.GetType(), requestedObject);
		}
	}

	protected override bool TryGetErrorInformation(Exception ex, out ErrorInformation errorInformation)
	{
		ClientServiceException ex2 = null;
		if (ex is SPSocialException ex3)
		{
			errorInformation = DoMicroFeedExceptionProcessing(ex3);
			if (errorInformation != null)
			{
				return true;
			}
		}
		else if (ex is ClientServiceException ex4)
		{
			errorInformation = DoClientServiceExceptionProcessing(ex4);
			if (errorInformation != null)
			{
				return true;
			}
		}
		errorInformation = DoServerExceptionProcessing(ex);
		if (errorInformation != null)
		{
			return true;
		}
		return base.TryGetErrorInformation(ex, out errorInformation);
	}

	private static ErrorInformation DoMicroFeedExceptionProcessing(SPSocialException ex)
	{
		ErrorInformation errorInformation = new ErrorInformation();
		switch (ex.Status)
		{
		case SPSocialStatusCode.InvalidRequest:
			errorInformation.HttpStatusCode = HttpStatusCode.BadRequest;
			break;
		case SPSocialStatusCode.AccessDenied:
			errorInformation.HttpStatusCode = HttpStatusCode.Forbidden;
			break;
		case SPSocialStatusCode.ItemNotFound:
			errorInformation.HttpStatusCode = HttpStatusCode.NotFound;
			break;
		case SPSocialStatusCode.InvalidOperation:
		case SPSocialStatusCode.ItemNotModified:
		case SPSocialStatusCode.LimitReached:
			errorInformation.HttpStatusCode = HttpStatusCode.Conflict;
			break;
		default:
			errorInformation.HttpStatusCode = HttpStatusCode.InternalServerError;
			break;
		}
		HttpStatusCode? httpStatusCode = errorInformation.HttpStatusCode;
		if (httpStatusCode.GetValueOrDefault() != 0 || !httpStatusCode.HasValue)
		{
			errorInformation.ErrorTypeName = ex.GetType().FullName;
			errorInformation.ErrorCode = ex.ErrorCode;
			errorInformation.ErrorValue = ex.Status.ToString();
			errorInformation.Message = ex.Message;
			ULS.SendTraceTag(2200332u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "SocialRESTExceptionProcessingHandler.DoMicroFeedExceptionProcessing - Social MicroFeed Exception:[{0}]", ex.ToString());
			return errorInformation;
		}
		return null;
	}

	private static ErrorInformation DoClientServiceExceptionProcessing(ClientServiceException ex)
	{
		ULS.SendTraceTag(2200333u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "SocialRESTExceptionProcessingHandler.DoClientServiceExceptionProcessing - Client Exception:[{0}]", ex.ToString());
		return null;
	}

	private static ErrorInformation DoServerExceptionProcessing(Exception ex)
	{
		ULS.SendTraceTag(2200334u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "SocialRESTExceptionProcessingHandler.DoServerExceptionProcessing - SharePoint Server Exception [{0}]", ex.ToString());
		return null;
	}
}
