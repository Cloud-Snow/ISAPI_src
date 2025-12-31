using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Reflection;
using System.Threading.Tasks;
using System.Web.Http;
using System.Web.Script.Serialization;
using Microsoft.Exchange.WebServices.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;
using Microsoft.Office.Server.Search.DelveApi.DataModel;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;
using Microsoft.Office.Server.Search.DelveApi.REST;
using Microsoft.Office.Server.Search.DelveApi.Utils;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.Exchange;

internal sealed class ExchangeDataProvider : Microsoft.Office.Server.Search.DelveApi.DataAccess.Exchange.IExchangeDataProvider
{
	private const string EwsApiEndpoint = "EWS/Exchange.asmx";

	private const uint MaxAttachmentFileSizeBytes = 125829120u;

	private const string deviceIdFolderClass = "IPF.Configuration.PACE.DelveDeviceIdClass";

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext;

	private string ewsAccessToken;

	private Uri exchangeServerUrl;

	public ExchangeDataProvider(Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext)
	{
		this.apiContext = apiContext;
		Initialize();
	}

	public Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.DelveAttachment GetAttachmentById(string attachmentId)
	{
		//IL_0006: Unknown result type (might be due to invalid IL or missing references)
		//IL_000c: Expected O, but got Unknown
		//IL_0029: Unknown result type (might be due to invalid IL or missing references)
		//IL_0033: Expected O, but got Unknown
		//IL_0114: Unknown result type (might be due to invalid IL or missing references)
		//IL_011e: Expected O, but got Unknown
		//IL_0139: Unknown result type (might be due to invalid IL or missing references)
		//IL_01fc: Unknown result type (might be due to invalid IL or missing references)
		//IL_0206: Invalid comparison between Unknown and I4
		//IL_0220: Unknown result type (might be due to invalid IL or missing references)
		//IL_022a: Invalid comparison between Unknown and I4
		Stopwatch stopwatch = Stopwatch.StartNew();
		try
		{
			ExchangeService val = new ExchangeService();
			val.Url = new Uri(exchangeServerUrl, "EWS/Exchange.asmx");
			((ExchangeServiceBase)val).Credentials = (ExchangeCredentials)new OAuthCredentials(ewsAccessToken);
			ConstructorInfo constructor = typeof(Item).GetConstructor(BindingFlags.Instance | BindingFlags.NonPublic, null, new Type[1] { typeof(ExchangeService) }, null);
			object obj = constructor.Invoke(new object[1] { val });
			Type typeFromHandle = typeof(FileAttachment);
			ConstructorInfo constructor2 = typeFromHandle.GetConstructor(BindingFlags.Instance | BindingFlags.NonPublic, null, new Type[1] { typeof(Item) }, null);
			object obj2 = constructor2.Invoke(new object[1] { obj });
			Attachment val2 = (Attachment)((obj2 is Attachment) ? obj2 : null);
			if (val2 != null)
			{
				PropertyInfo property = typeFromHandle.GetProperty("Id", BindingFlags.Instance | BindingFlags.Public);
				property.SetValue(val2, attachmentId);
			}
			ServiceResponseCollection<GetAttachmentResponse> attachments = val.GetAttachments((Attachment[])(object)new Attachment[1] { val2 }, (BodyType?)null, (IEnumerable<PropertyDefinitionBase>)new PropertySet((BasePropertySet)1, (PropertyDefinitionBase[])(object)new PropertyDefinitionBase[1] { (PropertyDefinitionBase)ItemSchema.MimeContent }));
			if (attachments.Count == 1)
			{
				GetAttachmentResponse val3 = attachments[0];
				if ((int)((ServiceResponse)val3).ErrorCode == 0)
				{
					Type typeFromHandle2 = typeof(GetAttachmentResponse);
					PropertyInfo property2 = typeFromHandle2.GetProperty("Attachment", BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic);
					object value = property2.GetValue(val3);
					FileAttachment val4 = (FileAttachment)((value is FileAttachment) ? value : null);
					if (val4 != null && val4.Content != null)
					{
						int num = val4.Content.Length;
						if (num == 0)
						{
							throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DownloadingAttachmentNoContent, "The downloaded attachment has no content.", HttpStatusCode.UnsupportedMediaType);
						}
						if ((long)num > 125829120L)
						{
							throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.EwsDownloadingAttachmentFileTooLarge, "The requested file is too large.");
						}
						ULS.SendTraceTag(8209222u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Found the attachment and returning content.");
						return new Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.DelveAttachment(val4.Content, ((Attachment)val4).ContentType, num);
					}
				}
				if ((int)((ServiceResponse)val3).ErrorCode == 249)
				{
					throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.EwsDownloadingAttachmentItemNotFound, "Attachment not found.");
				}
				if ((int)((ServiceResponse)val3).ErrorCode == 161)
				{
					throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.EwsDownloadingAttachmentMalformedId, "Message or attachment ID format is invalid.");
				}
			}
			if (attachments.Count > 1)
			{
				throw new AmbiguousMatchException("Recieved more than one attachment responses while expecting only one.");
			}
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.EwsDownloadingAttachmentError, "Attachment could not be found.");
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7698246u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Error while downloading attachment: {0}, InnerException: {1}", ex, ex.InnerException);
			if (ex is Microsoft.Office.Server.Search.DelveApi.MiddleTierException)
			{
				throw;
			}
			CheckEwsInnerException(ex);
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InternalApiError, "Could not download the attachment. Unexpected error occured.");
		}
		finally
		{
			ULS.SendTraceTag(7698247u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Verbose, "Fetching attachment finished in {0} ms", stopwatch.ElapsedMilliseconds);
		}
	}

	public async Task<HttpResponseMessage> GetPersonProfileImage(string userEmailAddress)
	{
		Stopwatch stopwatch = Stopwatch.StartNew();
		string requestUrl = string.Format(CultureInfo.InvariantCulture, "{0}ews/exchange.asmx/s/GetUserPhoto?email={1}&size=HR240x240", new object[2] { exchangeServerUrl, userEmailAddress });
		try
		{
			int num = default(int);
			_ = num;
			_ = 0;
			try
			{
				using HttpRequestMessage requestMessage = new HttpRequestMessage(HttpMethod.Get, requestUrl);
				requestMessage.Headers.Add("Accept", "image/*");
				Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient client = CreateExchangeHttpClient();
				return await client.SendAsyncAndWrapResponse(requestMessage).ConfigureAwait(continueOnCapturedContext: false);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(8714394u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Failed to fetch user's profile image: {0}", ex);
				if (ex is Microsoft.Office.Server.Search.DelveApi.MiddleTierException || ex is HttpResponseException)
				{
					throw;
				}
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InternalApiError, "Failed to fetch user's profile image.");
			}
		}
		finally
		{
			ULS.SendTraceTag(8714395u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Verbose, "GetPersonProfileImage finished in {0} ms", stopwatch.ElapsedMilliseconds);
		}
	}

	public bool RegisterDevice(DeviceRegistrationData deviceData)
	{
		//IL_0006: Unknown result type (might be due to invalid IL or missing references)
		//IL_000d: Expected O, but got Unknown
		//IL_002c: Unknown result type (might be due to invalid IL or missing references)
		//IL_0036: Expected O, but got Unknown
		//IL_00c0: Unknown result type (might be due to invalid IL or missing references)
		//IL_00c7: Expected O, but got Unknown
		//IL_0144: Unknown result type (might be due to invalid IL or missing references)
		//IL_014a: Invalid comparison between Unknown and I4
		//IL_010e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0118: Expected O, but got Unknown
		Stopwatch stopwatch = Stopwatch.StartNew();
		try
		{
			ExchangeService val = new ExchangeService();
			val.Url = new Uri(exchangeServerUrl, "EWS/Exchange.asmx");
			((ExchangeServiceBase)val).Credentials = (ExchangeCredentials)new OAuthCredentials(ewsAccessToken);
			ExchangeService val2 = val;
			FolderId val3 = FindDeviceIdFolderId(val2, (WellKnownFolderName)10);
			if (val3 == null)
			{
				ULS.SendTraceTag(8938116u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Verbose, "DeviceId folder not found. Creating it in {0}.", (object)(WellKnownFolderName)10);
				CreateDeviceIdFolder(val2, (WellKnownFolderName)10);
				val3 = FindDeviceIdFolderId(val2, (WellKnownFolderName)10);
				if (val3 == null)
				{
					throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InternalApiError, "Could not create the folder.");
				}
			}
			ULS.SendTraceTag(8938117u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Verbose, "Creating message in folder {0}.", val3);
			EmailMessage val4 = new EmailMessage(val2);
			((Item)val4).Subject = "DelveDeviceId";
			((Item)val4).Body = MessageBody.op_Implicit(new JavaScriptSerializer().Serialize(deviceData));
			((Item)val4).ItemClass = "IPM.Configuration.PACE.PushNotificationSubscription";
			EmailMessage val5 = val4;
			RetentionPolicyTag retentionPolicyTag = GetRetentionPolicyTag(val2);
			if (retentionPolicyTag != null)
			{
				((Item)val5).PolicyTag = new PolicyTag(true, retentionPolicyTag.RetentionId);
			}
			ServiceResponseCollection<ServiceResponse> val6 = val2.CreateItems((IEnumerable<Item>)new Collection<EmailMessage> { val5 }, val3, (MessageDisposition?)(MessageDisposition)0, (SendInvitationsMode?)null);
			return (int)val6.OverallResult == 0;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8714396u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Error while creating message: {0}, InnerException: {1}", ex, ex.InnerException);
			if (ex is Microsoft.Office.Server.Search.DelveApi.MiddleTierException)
			{
				throw;
			}
			CheckEwsInnerException(ex);
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InternalApiError, "Could not create the message item. Unexpected error occured. Error: {0}", ex);
		}
		finally
		{
			ULS.SendTraceTag(8714397u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "RegisterDevice finished in {0} ms", stopwatch.ElapsedMilliseconds);
		}
	}

	public async Task<HttpResponseMessage> GetPreviewAsync(string attachmentId)
	{
		Stopwatch stopwatch = Stopwatch.StartNew();
		string requestUrl = string.Format(CultureInfo.InvariantCulture, "{0}/owa/service.svc/s/GetAttachmentPreview?id={1}", new object[2]
		{
			exchangeServerUrl,
			WebUtility.UrlEncode(attachmentId)
		});
		try
		{
			int num = default(int);
			_ = num;
			_ = 0;
			try
			{
				using HttpRequestMessage requestMessage = new HttpRequestMessage(HttpMethod.Get, requestUrl);
				requestMessage.Headers.Add("Accept", "image/*");
				Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient client = CreateExchangeHttpClient();
				return await client.SendAsyncAndWrapResponse(requestMessage).ConfigureAwait(continueOnCapturedContext: false);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(8714398u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Could not fetch document preview: {0}", ex);
				if (ex is Microsoft.Office.Server.Search.DelveApi.MiddleTierException || ex is HttpResponseException)
				{
					throw;
				}
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InternalApiError, "Failed to fetch document preview.");
			}
		}
		finally
		{
			ULS.SendTraceTag(8714399u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Verbose, "GetPreviewAsync finished in {0} ms", stopwatch.ElapsedMilliseconds);
		}
	}

	private static FolderId FindDeviceIdFolderId(ExchangeService service, WellKnownFolderName folderPlace)
	{
		//IL_0001: Unknown result type (might be due to invalid IL or missing references)
		//IL_0008: Expected O, but got Unknown
		//IL_000b: Unknown result type (might be due to invalid IL or missing references)
		//IL_0012: Expected O, but got Unknown
		//IL_003a: Unknown result type (might be due to invalid IL or missing references)
		//IL_0040: Expected O, but got Unknown
		//IL_0041: Unknown result type (might be due to invalid IL or missing references)
		FolderView val = new FolderView(1);
		PropertySet val2 = new PropertySet((BasePropertySet)0);
		val2.Add((PropertyDefinitionBase)(object)FolderSchema.DisplayName);
		((ViewBase)val).PropertySet = val2;
		val.Traversal = (FolderTraversal)0;
		FolderView val3 = val;
		SearchFilter val4 = (SearchFilter)new IsEqualTo((PropertyDefinitionBase)(object)FolderSchema.FolderClass, (object)"IPF.Configuration.PACE.DelveDeviceIdClass");
		FindFoldersResults source = service.FindFolders(folderPlace, val4, val3);
		Folder val5 = ((IEnumerable<Folder>)source).FirstOrDefault();
		if (val5 == null)
		{
			return null;
		}
		return val5.Id;
	}

	private static void CreateDeviceIdFolder(ExchangeService service, WellKnownFolderName folderPlace)
	{
		//IL_0001: Unknown result type (might be due to invalid IL or missing references)
		//IL_0007: Expected O, but got Unknown
		//IL_0041: Unknown result type (might be due to invalid IL or missing references)
		//IL_0047: Expected O, but got Unknown
		//IL_0055: Unknown result type (might be due to invalid IL or missing references)
		//IL_0031: Unknown result type (might be due to invalid IL or missing references)
		//IL_003b: Expected O, but got Unknown
		Folder val = new Folder(service);
		val.DisplayName = "DelveDeviceId";
		val.FolderClass = "IPF.Configuration.PACE.DelveDeviceIdClass";
		Folder val2 = val;
		RetentionPolicyTag retentionPolicyTag = GetRetentionPolicyTag(service);
		if (retentionPolicyTag != null)
		{
			val2.PolicyTag = new PolicyTag(true, retentionPolicyTag.RetentionId);
		}
		ExtendedPropertyDefinition val3 = new ExtendedPropertyDefinition(4340, (MapiPropertyType)4);
		val2.SetExtendedProperty(val3, (object)true);
		val2.Save(folderPlace);
	}

	private static RetentionPolicyTag GetRetentionPolicyTag(ExchangeService service)
	{
		GetUserRetentionPolicyTagsResponse userRetentionPolicyTags = service.GetUserRetentionPolicyTags();
		if (userRetentionPolicyTags.RetentionPolicyTags.Any())
		{
			return (from retentionTag in userRetentionPolicyTags.RetentionPolicyTags
				where ((object)retentionTag.RetentionAction).Equals((object)(RetentionActionType)3) || ((object)retentionTag.RetentionAction).Equals((object)(RetentionActionType)1) || ((object)retentionTag.RetentionAction).Equals((object)(RetentionActionType)4)
				orderby retentionTag.RetentionPeriod
				select retentionTag).FirstOrDefault();
		}
		return null;
	}

	private static void CheckEwsInnerException(Exception ex)
	{
		if (ex.InnerException != null && ex.InnerException is WebException { Status: WebExceptionStatus.ProtocolError, Response: HttpWebResponse { StatusCode: HttpStatusCode.Unauthorized } })
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.EwsAuthorizationError, "Failed to authorize with the Exchange server.");
		}
	}

	private void Initialize()
	{
		exchangeServerUrl = apiContext.ExchangeServerUrl;
		if (null == exchangeServerUrl)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.EwsMissingServerUrl, "Unable to proceed. Missing Exchange server URL.");
		}
		ewsAccessToken = apiContext.EwsAccessToken;
		if (string.IsNullOrEmpty(ewsAccessToken))
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.EwsAuthorizationError, "Unable to authorize with the Exchange server. Missing token.");
		}
		if (!Microsoft.Office.Server.Search.DelveApi.Utils.Oauth.ValidateAccessToken(ewsAccessToken))
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.OAuthExpiredAccessToken, "Exchange: Access token has expired.");
		}
	}

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient CreateExchangeHttpClient()
	{
		Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient httpClient = new Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.BaseHttpClient(apiContext, new LoggingHttpClientHandler());
		httpClient.SetAuthorizationToken(ewsAccessToken);
		return httpClient;
	}
}
