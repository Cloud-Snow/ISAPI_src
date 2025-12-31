using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.ServiceModel;
using System.Web;
using Cobalt;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;

namespace Microsoft.SharePoint.Utilities;

internal class StsCoauthRequestProcessor : RequestProcessor
{
	private static class RequestHandler
	{
		private delegate void RequestHandlerDelegate(Request request, SPFile spFile);

		private delegate void SchemaRequestHandlerDelegate(Request request, SPFile spFile, out Guid schemaLockId);

		private class FileLockThrottler : AsyncSingleton<FileLockThrottler>
		{
			[Serializable]
			private class FileLockEvent
			{
				public int ConsecutiveExcessivelyFrequentRequests;

				public DateTime LastLock;
			}

			public const int LockRefreshWindowInSeconds = 30;

			public const int ThresholdForConsecutiveLockRefreshRequestsInWindow = 3;

			public const int ThrottlingTimeoutInMinutes = 5;

			private readonly CobaltVelocityCaches.FileLockThrottlerCache m_cache;

			public static FileLockThrottler Current => AsyncSingleton<FileLockThrottler>.Singleton;

			public FileLockThrottler()
			{
				m_cache = new CobaltVelocityCaches.FileLockThrottlerCache(5.0);
			}

			public bool ShouldIThrottleClient(string clientAndDocId)
			{
				return ConsecutiveClientLockRequests(clientAndDocId) > 3;
			}

			public void RecordClientLockRequest(string clientAndDocId, DateTime lockTime)
			{
				FileLockEvent lastEvent = GetLastEvent(clientAndDocId);
				FileLockEvent fileLockEvent2;
				if (lastEvent == null)
				{
					FileLockEvent fileLockEvent = new FileLockEvent();
					fileLockEvent.LastLock = lockTime;
					fileLockEvent2 = fileLockEvent;
				}
				else
				{
					int consecutiveExcessivelyFrequentRequests = (((lockTime - lastEvent.LastLock).TotalSeconds < 30.0) ? (lastEvent.ConsecutiveExcessivelyFrequentRequests + 1) : 0);
					FileLockEvent fileLockEvent3 = new FileLockEvent();
					fileLockEvent3.LastLock = lockTime;
					fileLockEvent3.ConsecutiveExcessivelyFrequentRequests = consecutiveExcessivelyFrequentRequests;
					fileLockEvent2 = fileLockEvent3;
				}
				try
				{
					m_cache.Put(clientAndDocId, fileLockEvent2);
					ULS.SendTraceTag(6940677u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Updated file lock throttling info to velocity: Time={0}, Attempts={1}", fileLockEvent2.LastLock, fileLockEvent2.ConsecutiveExcessivelyFrequentRequests);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(6940678u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Failed to record file lock throttling info to velocity: {0}", ex);
				}
			}

			public void DeleteThrottlingInfo(string clientAndDocId)
			{
				try
				{
					m_cache.Remove(clientAndDocId);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(6940679u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Failed to delete file lock throttling info from velocity: {0}", ex);
				}
			}

			public static string ClientAndDocIdString(Guid clientId, string docId)
			{
				return clientId.ToString("B") + docId;
			}

			private FileLockEvent GetLastEvent(string clientAndDocId)
			{
				try
				{
					object obj = m_cache.GetObject(clientAndDocId);
					return (obj != null) ? ((FileLockEvent)obj) : null;
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(6940680u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Failed to retrieve file lock throttling info from velocity: {0}", ex);
					return null;
				}
			}

			private int ConsecutiveClientLockRequests(string clientAndDocId)
			{
				return GetLastEvent(clientAndDocId)?.ConsecutiveExcessivelyFrequentRequests ?? 0;
			}
		}

		private static Dictionary<Type, RequestHandlerDelegate> s_handlers;

		private static Dictionary<Type, RequestHandlerDelegate> s_exclusiveHandlers;

		private static Dictionary<Type, SchemaRequestHandlerDelegate> s_schemaHandlers;

		private static Dictionary<Type, RequestHandlerDelegate> Handlers
		{
			get
			{
				if (s_handlers == null)
				{
					Dictionary<Type, RequestHandlerDelegate> dictionary = new Dictionary<Type, RequestHandlerDelegate>();
					dictionary.Add(typeof(WhoAmIRequest), HandleWhoAmI);
					dictionary.Add(typeof(ServerTimeRequest), HandleServerTime);
					dictionary.Add(typeof(LockStatusRequest), HandleLockStatus);
					dictionary.Add(typeof(GetExclusiveLockRequest), HandleExclusiveLock);
					dictionary.Add(typeof(RefreshExclusiveLockRequest), HandleExclusiveLock);
					dictionary.Add(typeof(ReleaseExclusiveLockRequest), HandleExclusiveLock);
					dictionary.Add(typeof(CheckExclusiveLockAvailabilityRequest), HandleExclusiveLock);
					dictionary.Add(typeof(ConvertExclusiveLockToSchemaLockRequest), HandleExclusiveLock);
					dictionary.Add(typeof(ConvertExclusiveLockWithCoauthTransitionRequest), HandleExclusiveLock);
					dictionary.Add(typeof(GetSchemaLockRequest), HandleSchemaLock);
					dictionary.Add(typeof(ReleaseSchemaLockRequest), HandleSchemaLock);
					dictionary.Add(typeof(RefreshSchemaLockRequest), HandleSchemaLock);
					dictionary.Add(typeof(ConvertSchemaLockToExclusiveLockRequest), HandleSchemaLock);
					dictionary.Add(typeof(CheckSchemaLockAvailabilityRequest), HandleSchemaLock);
					dictionary.Add(typeof(JoinCoauthoringRequest), HandleSchemaLock);
					dictionary.Add(typeof(ExitCoauthoringRequest), HandleSchemaLock);
					dictionary.Add(typeof(RefreshCoauthoringSessionRequest), HandleSchemaLock);
					dictionary.Add(typeof(ConvertCoauthLockToExclusiveLockRequest), HandleSchemaLock);
					dictionary.Add(typeof(CheckCoauthLockAvailabilityRequest), HandleSchemaLock);
					dictionary.Add(typeof(MarkCoauthTransitionCompleteRequest), HandleSchemaLock);
					dictionary.Add(typeof(GetCoauthoringStatusRequest), HandleSchemaLock);
					s_handlers = dictionary;
				}
				return s_handlers;
			}
		}

		private static Dictionary<Type, RequestHandlerDelegate> ExclusiveHandlers
		{
			get
			{
				if (s_exclusiveHandlers == null)
				{
					Dictionary<Type, RequestHandlerDelegate> dictionary = new Dictionary<Type, RequestHandlerDelegate>();
					dictionary.Add(typeof(GetExclusiveLockRequest), HandleGetExclusiveLock);
					dictionary.Add(typeof(RefreshExclusiveLockRequest), HandleRefreshExclusiveLock);
					dictionary.Add(typeof(ReleaseExclusiveLockRequest), HandleReleaseExclusiveLock);
					dictionary.Add(typeof(CheckExclusiveLockAvailabilityRequest), HandleCheckExclusiveLock);
					dictionary.Add(typeof(ConvertExclusiveLockToSchemaLockRequest), HandleConvertExclusiveLockToSchemaLock);
					dictionary.Add(typeof(ConvertExclusiveLockWithCoauthTransitionRequest), HandleConvertExclusiveLockWithCoauthTransitionRequest);
					s_exclusiveHandlers = dictionary;
				}
				return s_exclusiveHandlers;
			}
		}

		private static Dictionary<Type, SchemaRequestHandlerDelegate> SchemaHandlers
		{
			get
			{
				if (s_schemaHandlers == null)
				{
					Dictionary<Type, SchemaRequestHandlerDelegate> dictionary = new Dictionary<Type, SchemaRequestHandlerDelegate>();
					dictionary.Add(typeof(GetSchemaLockRequest), HandleGetSchemaLockRequest);
					dictionary.Add(typeof(ReleaseSchemaLockRequest), HandleReleaseSchemaLockRequest);
					dictionary.Add(typeof(RefreshSchemaLockRequest), HandleRefreshSchemaLockRequest);
					dictionary.Add(typeof(ConvertSchemaLockToExclusiveLockRequest), HandleConvertSchemaLockToExclusiveLockRequest);
					dictionary.Add(typeof(CheckSchemaLockAvailabilityRequest), HandleCheckSchemaLockAvailabilityRequest);
					dictionary.Add(typeof(JoinCoauthoringRequest), HandleJoinCoauthoringRequest);
					dictionary.Add(typeof(ExitCoauthoringRequest), HandleExitCoauthoringRequest);
					dictionary.Add(typeof(RefreshCoauthoringSessionRequest), HandleRefreshCoauthoringSessionRequest);
					dictionary.Add(typeof(ConvertCoauthLockToExclusiveLockRequest), HandleConvertCoauthLockToExclusiveLockRequest);
					dictionary.Add(typeof(CheckCoauthLockAvailabilityRequest), HandleCheckCoauthLockAvailabilityRequest);
					dictionary.Add(typeof(MarkCoauthTransitionCompleteRequest), HandleMarkCoauthTransitionCompleteRequest);
					dictionary.Add(typeof(GetCoauthoringStatusRequest), HandleGetCoauthoringStatusRequest);
					s_schemaHandlers = dictionary;
				}
				return s_schemaHandlers;
			}
		}

		public static void HandleRequest(Request request, SPFile spFile)
		{
			if (!Handlers.TryGetValue(request.GetType(), out var value))
			{
				throw new ErrorException(ErrorValue.RequestNotSupported);
			}
			value(request, spFile);
		}

		private static void HandleWhoAmI(Request request, SPFile spFile)
		{
			using (new SPMonitoredScope("Cobalt: WhoAmIRequest", 15000u, new SPSqlQueryCounter()))
			{
				WhoAmIRequest whoAmIRequest = (WhoAmIRequest)request;
				whoAmIRequest.Output = new WhoAmIRequest.OutputType();
				SPUser currentUser = spFile.Web.CurrentUser;
				whoAmIRequest.Output.UserName = currentUser.Name;
				whoAmIRequest.Output.UserLogin = currentUser.LoginName;
				whoAmIRequest.Output.UserEmailAddress = currentUser.Email;
				whoAmIRequest.Output.UserIsAnonymous = currentUser.IsShareByEmailGuestUser || currentUser.IsShareByLinkGuestUser;
				try
				{
					whoAmIRequest.Output.UserSipAddress = currentUser.SipAddress;
				}
				catch (SystemException ex)
				{
					ULS.SendTraceTag(6940681u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "SystemException ignored getting SIP address in WhoAmI: {0}", ex.Message.ToString());
				}
				catch (ApplicationException ex2)
				{
					ULS.SendTraceTag(6940682u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "ApplicationException ignored getting SIP address in WhoAmI: {0}", ex2.Message.ToString());
				}
				whoAmIRequest.SetCompletedSuccessfully();
			}
		}

		private static void HandleServerTime(Request request, SPFile spFile)
		{
			using (new SPMonitoredScope("Cobalt: ServerTimeRequest", 15000u, new SPSqlQueryCounter()))
			{
				ServerTimeRequest serverTimeRequest = (ServerTimeRequest)request;
				serverTimeRequest.Output = new ServerTimeRequest.OutputType();
				serverTimeRequest.Output.ServerTime = SPUtility.GetServerNow(spFile.Web);
				serverTimeRequest.SetCompletedSuccessfully();
			}
		}

		private static void HandleLockStatus(Request request, SPFile spFile)
		{
			using (new SPMonitoredScope("Cobalt: LockStatusRequest", 15000u, new SPSqlQueryCounter()))
			{
				LockStatusRequest lockStatusRequest = (LockStatusRequest)request;
				lockStatusRequest.Output = new LockStatusRequest.OutputType();
				switch (spFile.LockType)
				{
				case SPFile.SPLockType.Exclusive:
					lockStatusRequest.Output.LockType = LockType.ExclusiveLock;
					break;
				case SPFile.SPLockType.Shared:
					lockStatusRequest.Output.LockType = LockType.SchemaLock;
					break;
				default:
					lockStatusRequest.Output.LockType = LockType.None;
					break;
				}
				if (Guid.TryParse(spFile.LockId, out var result))
				{
					lockStatusRequest.Output.LockId = result;
				}
				if (spFile.LockType != SPFile.SPLockType.None)
				{
					lockStatusRequest.Output.LockedBy = spFile.LockedByUserIdentity;
				}
				lockStatusRequest.SetCompletedSuccessfully();
			}
		}

		private static void HandleExclusiveLock(Request request, SPFile spFile)
		{
			Guid empty = Guid.Empty;
			try
			{
				if (!ExclusiveHandlers.TryGetValue(request.GetType(), out var value))
				{
					throw new ErrorException(ErrorValue.RequestNotSupported);
				}
				value(request, spFile);
			}
			catch (SPFileLockException ex)
			{
				if (ex.Type == SPFileLockExceptionType.ExclusiveLockExists || ex.Type == SPFileLockExceptionType.SharedLockExists || (ex.Type == SPFileLockExceptionType.BadLockArguments && ex.LockId != null && !AreGuidsEqual(empty, ex.LockId)))
				{
					request.SetCompletedWithError(new Error(ErrorValue.FileAlreadyLockedOnServer, GetLockedByUserIdentity(spFile)));
				}
				else if (ex.Type == SPFileLockExceptionType.NoLockExists)
				{
					request.SetCompletedWithError(new Error(ErrorValue.FileNotLockedOnServer, ex.Message));
				}
				else
				{
					request.SetCompletedWithError(new Error(ErrorValue.LockRequestFail, ex.Message));
				}
			}
			catch (SPFileCheckOutException ex2)
			{
				if (ex2.Type == SPFileCheckOutExceptionType.NoCheckOutExists)
				{
					request.SetCompletedWithError(new Error(ErrorValue.DocumentCheckoutRequired, ex2.Message));
				}
				else if (spFile.CheckOutType != SPFile.SPCheckOutType.None)
				{
					if ((request is ConvertExclusiveLockToSchemaLockRequest || request is ConvertExclusiveLockWithCoauthTransitionRequest) && spFile.Web.CurrentUser.LoginName.Equals(spFile.CheckedOutByUser.LoginName, StringComparison.OrdinalIgnoreCase))
					{
						request.SetCompletedWithError(new Error(ErrorValue.ConvertToSchemaFailedFileCheckedOutByCurrentUser));
					}
					else
					{
						request.SetCompletedWithError(new Error(ErrorValue.FileAlreadyCheckedOutOnServer, GetCheckedOutByUserIdentity(spFile)));
					}
				}
			}
		}

		private static void HandleGetExclusiveLock(Request request, SPFile spFile)
		{
			using (new SPMonitoredScope("Cobalt: GetExclusiveLockRequest", 15000u, new SPSqlQueryCounter()))
			{
				GetExclusiveLockRequest getExclusiveLockRequest = (GetExclusiveLockRequest)request;
				bool flag = false;
				try
				{
					spFile.Lock(SPFile.SPLockType.Exclusive, getExclusiveLockRequest.Input.ExclusiveLockId.ToString(), new TimeSpan(0, 0, (int)getExclusiveLockRequest.Input.Timeout));
				}
				catch (SPFileLockException ex)
				{
					if (ex.Type != SPFileLockExceptionType.ExclusiveLockExists || !AreGuidsEqual(getExclusiveLockRequest.Input.ExclusiveLockId, ex.LockId))
					{
						throw;
					}
					flag = true;
				}
				if (flag)
				{
					spFile.RefreshLock(getExclusiveLockRequest.Input.ExclusiveLockId.ToString(), new TimeSpan(0, 0, (int)getExclusiveLockRequest.Input.Timeout));
				}
				getExclusiveLockRequest.SetCompletedSuccessfully();
				try
				{
					SPAnalyticsUsageEntry.LogAnalyticsEvent(1, string.Format(CultureInfo.InvariantCulture, "{0}/{1}", new object[2]
					{
						spFile.Web.Url,
						spFile.Url
					}), spFile.Web.Site);
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(6940683u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "SpAnalyticsUsageEntry.LogAnalyticsEvent threw {0} Callstack: {1}", ex2.ToString(), ex2.StackTrace);
				}
			}
		}

		private static void HandleRefreshExclusiveLock(Request request, SPFile spFile)
		{
			using (new SPMonitoredScope("Cobalt: RefreshExclusiveLockRequest", 15000u, new SPSqlQueryCounter()))
			{
				RefreshExclusiveLockRequest refreshExclusiveLockRequest = (RefreshExclusiveLockRequest)request;
				FileLockThrottler current = FileLockThrottler.Current;
				string clientAndDocId = null;
				if (current != null)
				{
					clientAndDocId = FileLockThrottler.ClientAndDocIdString(refreshExclusiveLockRequest.Input.ExclusiveLockId, spFile.UniqueId.ToString());
					if (current.ShouldIThrottleClient(clientAndDocId))
					{
						ULS.SendTraceTag(6940684u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Throttling client {0} for making too many exclusive lock requests", refreshExclusiveLockRequest.Input.ExclusiveLockId.ToString());
						refreshExclusiveLockRequest.SetCompletedSuccessfully();
						return;
					}
				}
				bool flag = false;
				try
				{
					TimeSpan timeSpan = new TimeSpan(0, 0, (int)refreshExclusiveLockRequest.Input.Timeout);
					DateTime lockExpires = spFile.LockExpires;
					spFile.RefreshLock(refreshExclusiveLockRequest.Input.ExclusiveLockId.ToString(), timeSpan);
					if (current != null && (DateTime.UtcNow + timeSpan - lockExpires).TotalMinutes < 5.0)
					{
						current.RecordClientLockRequest(clientAndDocId, DateTime.UtcNow);
					}
				}
				catch (SPFileLockException ex)
				{
					if (ex.Type != SPFileLockExceptionType.NoLockExists)
					{
						throw;
					}
					flag = true;
				}
				if (flag)
				{
					spFile.Lock(SPFile.SPLockType.Exclusive, refreshExclusiveLockRequest.Input.ExclusiveLockId.ToString(), new TimeSpan(0, 0, (int)refreshExclusiveLockRequest.Input.Timeout));
				}
				refreshExclusiveLockRequest.SetCompletedSuccessfully();
			}
		}

		private static void HandleReleaseExclusiveLock(Request request, SPFile spFile)
		{
			using (new SPMonitoredScope("Cobalt: ReleaseExclusiveLockRequest", 15000u, new SPSqlQueryCounter()))
			{
				ReleaseExclusiveLockRequest releaseExclusiveLockRequest = (ReleaseExclusiveLockRequest)request;
				spFile.ReleaseLock(releaseExclusiveLockRequest.Input.ExclusiveLockId.ToString());
				if (FileLockThrottler.Current != null)
				{
					FileLockThrottler.Current.DeleteThrottlingInfo(FileLockThrottler.ClientAndDocIdString(releaseExclusiveLockRequest.Input.ExclusiveLockId, spFile.UniqueId.ToString()));
				}
				releaseExclusiveLockRequest.SetCompletedSuccessfully();
			}
		}

		private static void HandleCheckExclusiveLock(Request request, SPFile spFile)
		{
			using (new SPMonitoredScope("Cobalt: CheckExclusiveLockAvailabilityRequest", 15000u, new SPSqlQueryCounter()))
			{
				CheckExclusiveLockAvailabilityRequest checkExclusiveLockAvailabilityRequest = (CheckExclusiveLockAvailabilityRequest)request;
				SPFile.SPLockType lockType = spFile.LockType;
				if (lockType != SPFile.SPLockType.None && (lockType != SPFile.SPLockType.Exclusive || !AreGuidsEqual(checkExclusiveLockAvailabilityRequest.Input.ExclusiveLockId, spFile.LockId)))
				{
					checkExclusiveLockAvailabilityRequest.SetCompletedWithError(new Error(ErrorValue.FileAlreadyLockedOnServer, GetLockedByUserIdentity(spFile)));
				}
				else if (spFile.CheckOutType != SPFile.SPCheckOutType.None && !spFile.Web.CurrentUser.LoginName.Equals(spFile.CheckedOutByUser.LoginName))
				{
					checkExclusiveLockAvailabilityRequest.SetCompletedWithError(new Error(ErrorValue.FileAlreadyCheckedOutOnServer, GetCheckedOutByUserIdentity(spFile)));
				}
				else
				{
					checkExclusiveLockAvailabilityRequest.SetCompletedSuccessfully();
				}
			}
		}

		private static void HandleConvertExclusiveLockToSchemaLock(Request request, SPFile spFile)
		{
			using (new SPMonitoredScope("Cobalt: ConvertExclusiveLockToSchemaLockRequest", 15000u, new SPSqlQueryCounter()))
			{
				ConvertExclusiveLockToSchemaLockRequest convertExclusiveLockToSchemaLockRequest = (ConvertExclusiveLockToSchemaLockRequest)request;
				try
				{
					CoauthStatusType coauthStatus = CoauthStatusType.None;
					Guid transitionId = Guid.Empty;
					ConvertToSchemaAndAddClientToCoauthSession(spFile, convertExclusiveLockToSchemaLockRequest.Input.ExclusiveLockId.ToString(), convertExclusiveLockToSchemaLockRequest.Input.SchemaLockId.ToString(), convertExclusiveLockToSchemaLockRequest.Input.ClientId, convertExclusiveLockToSchemaLockRequest.Input.Timeout, doCoauthTransition: false, request.GenericRoundtripOption.Input.ClientProtocolVersionNumber, out transitionId, out coauthStatus);
					convertExclusiveLockToSchemaLockRequest.SetCompletedSuccessfully();
				}
				catch (ErrorException ex)
				{
					convertExclusiveLockToSchemaLockRequest.SetCompletedWithError(ex.Error);
				}
			}
		}

		private static void HandleConvertExclusiveLockWithCoauthTransitionRequest(Request request, SPFile spFile)
		{
			using (new SPMonitoredScope("Cobalt: ConvertExclusiveLockToSchemaLockRequest", 15000u, new SPSqlQueryCounter()))
			{
				ConvertExclusiveLockWithCoauthTransitionRequest convertExclusiveLockWithCoauthTransitionRequest = (ConvertExclusiveLockWithCoauthTransitionRequest)request;
				try
				{
					if (FCoauthTransitionsDisabled(spFile))
					{
						throw new ErrorException(ErrorValue.RequestNotSupported);
					}
					convertExclusiveLockWithCoauthTransitionRequest.Output = new ConvertExclusiveLockWithCoauthTransitionRequest.OutputType();
					ConvertToSchemaAndAddClientToCoauthSession(spFile, convertExclusiveLockWithCoauthTransitionRequest.Input.ExclusiveLockId.ToString(), convertExclusiveLockWithCoauthTransitionRequest.Input.SchemaLockId.ToString(), convertExclusiveLockWithCoauthTransitionRequest.Input.ClientId, convertExclusiveLockWithCoauthTransitionRequest.Input.Timeout, doCoauthTransition: true, request.GenericRoundtripOption.Input.ClientProtocolVersionNumber, out convertExclusiveLockWithCoauthTransitionRequest.Output.TransitionId, out convertExclusiveLockWithCoauthTransitionRequest.Output.CoauthStatus);
					convertExclusiveLockWithCoauthTransitionRequest.Output.TransitionId = spFile.UniqueId;
					convertExclusiveLockWithCoauthTransitionRequest.SetCompletedSuccessfully();
				}
				catch (ErrorException ex)
				{
					convertExclusiveLockWithCoauthTransitionRequest.SetCompletedWithError(ex.Error);
				}
			}
		}

		private static void HandleSchemaLock(Request request, SPFile spFile)
		{
			int num = 0;
			Guid schemaLockId = Guid.Empty;
			while (num < c_nRetryLimitForFailureType)
			{
				num++;
				try
				{
					if (!SchemaHandlers.TryGetValue(request.GetType(), out var value))
					{
						throw new ErrorException(ErrorValue.RequestNotSupported);
					}
					value(request, spFile, out schemaLockId);
					break;
				}
				catch (SPFileLockException ex)
				{
					if ((ex.Type == SPFileLockExceptionType.SharedLockExists && (ex.LockId == null || AreGuidsEqual(schemaLockId, ex.LockId))) || (ex.Type == SPFileLockExceptionType.NoLockExists && ex.LockId != null && AreGuidsEqual(schemaLockId, ex.LockId)))
					{
						if (num < c_nRetryLimitForFailureType)
						{
							ULS.SendTraceTag(6940685u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Cobalt: Sharepoint race condition caused SharedLockExists exception. Retrying request");
							continue;
						}
						request.SetCompletedWithError(new Error(ErrorValue.LockRequestFail, ex.Message));
						break;
					}
					if (ex.Type == SPFileLockExceptionType.ExclusiveLockExists || ((ex.Type == SPFileLockExceptionType.SharedLockExists || (ex.Type == SPFileLockExceptionType.BadLockArguments && ex.LockId != null)) && !AreGuidsEqual(schemaLockId, ex.LockId)))
					{
						request.SetCompletedWithError(new Error(ErrorValue.FileAlreadyLockedOnServer, GetLockedByUserIdentity(spFile)));
					}
					else if (ex.Type == SPFileLockExceptionType.NoLockExists)
					{
						request.SetCompletedWithError(new Error(ErrorValue.FileNotLockedOnServer, ex.Message));
					}
					else
					{
						request.SetCompletedWithError(new Error(ErrorValue.LockRequestFail, ex.Message));
					}
					break;
				}
				catch (SPFileCheckOutException ex2)
				{
					if (ex2.Type == SPFileCheckOutExceptionType.NoCheckOutExists)
					{
						request.SetCompletedWithError(new Error(ErrorValue.DocumentCheckoutRequired));
					}
					else if (spFile.CheckOutType != SPFile.SPCheckOutType.None)
					{
						request.SetCompletedWithError(new Error(ErrorValue.FileAlreadyCheckedOutOnServer, GetCheckedOutByUserIdentity(spFile)));
					}
					else
					{
						request.SetCompletedWithError(new Error(ErrorValue.LockRequestFail, ex2.Message));
					}
					break;
				}
				catch (ErrorException ex3)
				{
					request.SetCompletedWithError(ex3.Error);
					break;
				}
				catch (SPException ex4)
				{
					request.SetCompletedWithError(CobaltUtils.MapHResultToCobaltError(ex4.ErrorCode, ex4.Message));
					break;
				}
				catch (UnauthorizedAccessException ex5)
				{
					request.SetCompletedWithError(new Error(CobaltUtils.AccessDeniedError(spFile.Web.Site, request), ex5.Message));
					break;
				}
			}
		}

		private static void HandleGetSchemaLockRequest(Request request, SPFile spFile, out Guid schemaLockId)
		{
			GetSchemaLockRequest getSchemaLockRequest = (GetSchemaLockRequest)request;
			schemaLockId = getSchemaLockRequest.Input.SchemaLockId;
			getSchemaLockRequest.Output = new GetSchemaLockRequest.OutputType();
			JoinCoauthSession(spFile, getSchemaLockRequest.Input.SchemaLockId.ToString(), getSchemaLockRequest.Input.ExclusiveLockId.ToString(), getSchemaLockRequest.Input.ClientId, getSchemaLockRequest.Input.Timeout, getSchemaLockRequest.Input.AllowFallbackToExclusiveLock, doCoauthTransition: false, request.GenericRoundtripOption.Input.ClientProtocolVersionNumber, out getSchemaLockRequest.Output.Lock, out getSchemaLockRequest.Output.ExclusiveLockReturnReason, out var _);
			getSchemaLockRequest.SetCompletedSuccessfully();
		}

		private static void HandleReleaseSchemaLockRequest(Request request, SPFile spFile, out Guid schemaLockId)
		{
			ReleaseSchemaLockRequest releaseSchemaLockRequest = (ReleaseSchemaLockRequest)request;
			schemaLockId = releaseSchemaLockRequest.Input.SchemaLockId;
			ExitCoauthSession(spFile, releaseSchemaLockRequest.Input.SchemaLockId.ToString(), releaseSchemaLockRequest.Input.ClientId, request.GenericRoundtripOption.Input.ClientProtocolVersionNumber);
			releaseSchemaLockRequest.SetCompletedSuccessfully();
		}

		private static void HandleRefreshSchemaLockRequest(Request request, SPFile spFile, out Guid schemaLockId)
		{
			RefreshSchemaLockRequest refreshSchemaLockRequest = (RefreshSchemaLockRequest)request;
			schemaLockId = refreshSchemaLockRequest.Input.SchemaLockId;
			refreshSchemaLockRequest.Output = new RefreshSchemaLockRequest.OutputType();
			RefreshCoauthSession(spFile, refreshSchemaLockRequest.Input.ClientId, refreshSchemaLockRequest.Input.SchemaLockId.ToString(), refreshSchemaLockRequest.Input.Timeout, doCoauthTransition: false, request.GenericRoundtripOption.Input.ClientProtocolVersionNumber, out var _, out refreshSchemaLockRequest.Output.Lock, out refreshSchemaLockRequest.Output.ExclusiveLockReturnReason);
			refreshSchemaLockRequest.SetCompletedSuccessfully();
		}

		private static void HandleConvertSchemaLockToExclusiveLockRequest(Request request, SPFile spFile, out Guid schemaLockId)
		{
			ConvertSchemaLockToExclusiveLockRequest convertSchemaLockToExclusiveLockRequest = (ConvertSchemaLockToExclusiveLockRequest)request;
			schemaLockId = convertSchemaLockToExclusiveLockRequest.Input.SchemaLockId;
			ConvertToExclusive(spFile, convertSchemaLockToExclusiveLockRequest.Input.SchemaLockId.ToString(), convertSchemaLockToExclusiveLockRequest.Input.ExclusiveLockId.ToString(), convertSchemaLockToExclusiveLockRequest.Input.ClientId, new TimeSpan(0, 0, (int)convertSchemaLockToExclusiveLockRequest.Input.Timeout), convertSchemaLockToExclusiveLockRequest.Input.ReleaseLockOnConversionFailure);
			convertSchemaLockToExclusiveLockRequest.SetCompletedSuccessfully();
		}

		private static void HandleCheckSchemaLockAvailabilityRequest(Request request, SPFile spFile, out Guid schemaLockId)
		{
			CheckSchemaLockAvailabilityRequest checkSchemaLockAvailabilityRequest = (CheckSchemaLockAvailabilityRequest)request;
			schemaLockId = checkSchemaLockAvailabilityRequest.Input.SchemaLockId;
			CheckLockAvailability(spFile, checkSchemaLockAvailabilityRequest.Input.SchemaLockId);
			checkSchemaLockAvailabilityRequest.SetCompletedSuccessfully();
		}

		private static void HandleJoinCoauthoringRequest(Request request, SPFile spFile, out Guid schemaLockId)
		{
			JoinCoauthoringRequest joinCoauthoringRequest = (JoinCoauthoringRequest)request;
			schemaLockId = joinCoauthoringRequest.Input.SchemaLockId;
			joinCoauthoringRequest.Output = new JoinCoauthoringRequest.OutputType();
			JoinCoauthSession(spFile, joinCoauthoringRequest.Input.SchemaLockId.ToString(), joinCoauthoringRequest.Input.ExclusiveLockId.ToString(), joinCoauthoringRequest.Input.ClientId, joinCoauthoringRequest.Input.Timeout, joinCoauthoringRequest.Input.AllowFallbackToExclusive, doCoauthTransition: true, request.GenericRoundtripOption.Input.ClientProtocolVersionNumber, out joinCoauthoringRequest.Output.Lock, out joinCoauthoringRequest.Output.ExclusiveLockReturnReason, out joinCoauthoringRequest.Output.CoauthStatus);
			joinCoauthoringRequest.Output.TransitionId = spFile.UniqueId;
			joinCoauthoringRequest.SetCompletedSuccessfully();
		}

		private static void HandleExitCoauthoringRequest(Request request, SPFile spFile, out Guid schemaLockId)
		{
			ExitCoauthoringRequest exitCoauthoringRequest = (ExitCoauthoringRequest)request;
			schemaLockId = exitCoauthoringRequest.Input.SchemaLockId;
			ExitCoauthSession(spFile, exitCoauthoringRequest.Input.SchemaLockId.ToString(), exitCoauthoringRequest.Input.ClientId, request.GenericRoundtripOption.Input.ClientProtocolVersionNumber);
			exitCoauthoringRequest.SetCompletedSuccessfully();
		}

		private static void HandleRefreshCoauthoringSessionRequest(Request request, SPFile spFile, out Guid schemaLockId)
		{
			RefreshCoauthoringSessionRequest refreshCoauthoringSessionRequest = (RefreshCoauthoringSessionRequest)request;
			schemaLockId = refreshCoauthoringSessionRequest.Input.SchemaLockId;
			refreshCoauthoringSessionRequest.Output = new RefreshCoauthoringSessionRequest.OutputType();
			RefreshCoauthSession(spFile, refreshCoauthoringSessionRequest.Input.ClientId, refreshCoauthoringSessionRequest.Input.SchemaLockId.ToString(), refreshCoauthoringSessionRequest.Input.Timeout, doCoauthTransition: true, request.GenericRoundtripOption.Input.ClientProtocolVersionNumber, out refreshCoauthoringSessionRequest.Output.CoauthStatus, out refreshCoauthoringSessionRequest.Output.Lock, out refreshCoauthoringSessionRequest.Output.ExclusiveLockReturnReason);
			refreshCoauthoringSessionRequest.SetCompletedSuccessfully();
		}

		private static void HandleConvertCoauthLockToExclusiveLockRequest(Request request, SPFile spFile, out Guid schemaLockId)
		{
			ConvertCoauthLockToExclusiveLockRequest convertCoauthLockToExclusiveLockRequest = (ConvertCoauthLockToExclusiveLockRequest)request;
			schemaLockId = convertCoauthLockToExclusiveLockRequest.Input.SchemaLockId;
			ConvertToExclusive(spFile, convertCoauthLockToExclusiveLockRequest.Input.SchemaLockId.ToString(), convertCoauthLockToExclusiveLockRequest.Input.ExclusiveLockId.ToString(), convertCoauthLockToExclusiveLockRequest.Input.ClientId, new TimeSpan(0, 0, (int)convertCoauthLockToExclusiveLockRequest.Input.Timeout), convertCoauthLockToExclusiveLockRequest.Input.ReleaseLockOnConversionToExclusiveFailure);
			convertCoauthLockToExclusiveLockRequest.SetCompletedSuccessfully();
		}

		private static void HandleCheckCoauthLockAvailabilityRequest(Request request, SPFile spFile, out Guid schemaLockId)
		{
			CheckCoauthLockAvailabilityRequest checkCoauthLockAvailabilityRequest = (CheckCoauthLockAvailabilityRequest)request;
			schemaLockId = checkCoauthLockAvailabilityRequest.Input.SchemaLockId;
			CheckLockAvailability(spFile, checkCoauthLockAvailabilityRequest.Input.SchemaLockId);
			checkCoauthLockAvailabilityRequest.SetCompletedSuccessfully();
		}

		private static void HandleMarkCoauthTransitionCompleteRequest(Request request, SPFile spFile, out Guid schemaLockId)
		{
			using (new SPMonitoredScope("Cobalt: MarkTransitionComplete", 15000u, new SPSqlQueryCounter()))
			{
				using DisposalEscrow disposalEscrow = new DisposalEscrow();
				MarkCoauthTransitionCompleteRequest markCoauthTransitionCompleteRequest = (MarkCoauthTransitionCompleteRequest)request;
				schemaLockId = markCoauthTransitionCompleteRequest.Input.SchemaLockId;
				int num = 0;
				CobaltTransientDataBlobPartition<RefcountBlob> cobaltTransientDataBlobPartition = new CobaltTransientDataBlobPartition<RefcountBlob>(spFile, disposalEscrow);
				while (num < c_nRetryBlobLimit)
				{
					try
					{
						num++;
						RefcountBlob cobaltBlob = cobaltTransientDataBlobPartition.GetCobaltBlob(fCreateIfNotExists: false);
						if (cobaltBlob != null && cobaltBlob.IsEndingSession())
						{
							markCoauthTransitionCompleteRequest.SetCompletedWithError(new Error(ErrorValue.LockRequestFail));
							return;
						}
						if (cobaltBlob == null || spFile.LockType != SPFile.SPLockType.Shared || !cobaltBlob.IsClientPresent(markCoauthTransitionCompleteRequest.Input.ClientId))
						{
							markCoauthTransitionCompleteRequest.SetCompletedWithError(new Error(ErrorValue.InvalidCoauthSession));
							return;
						}
						if (CoauthTransitionTable.Current != null)
						{
							CoauthTransitionTable.Current.RemoveDocIdFromTransitionTable(spFile.UniqueId);
						}
						markCoauthTransitionCompleteRequest.SetCompletedSuccessfully();
						return;
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(6940686u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "HandleMarkCoauthTransitionCompleteRequest hit exception: {0}. ERROR HANDLED and IGNORED. Callstack: {1}", ex.ToString(), ex.StackTrace);
						spFile.Dirty();
					}
				}
				markCoauthTransitionCompleteRequest.SetCompletedWithError(new Error(ErrorValue.CoauthRefBlobConcurrencyViolation));
			}
		}

		private static void HandleGetCoauthoringStatusRequest(Request request, SPFile spFile, out Guid schemaLockId)
		{
			using (new SPMonitoredScope("Cobalt: GetCoauthoringStatus", 15000u, new SPSqlQueryCounter()))
			{
				GetCoauthoringStatusRequest getCoauthoringStatusRequest = (GetCoauthoringStatusRequest)request;
				schemaLockId = getCoauthoringStatusRequest.Input.SchemaLockId;
				bool flag = false;
				object property = spFile.GetProperty("vti_coauthStatusPropertyBag");
				flag = property != null;
				getCoauthoringStatusRequest.Output = new GetCoauthoringStatusRequest.OutputType
				{
					CoauthStatus = ((!flag) ? CoauthStatusType.Alone : CoauthStatusType.Coauthoring)
				};
				getCoauthoringStatusRequest.SetCompletedSuccessfully();
			}
		}

		private static void ConvertToSchemaAndAddClientToCoauthSession(SPFile spFile, string exclusiveLockId, string schemaLockId, Guid clientId, uint timeout, bool doCoauthTransition, GenericRoundtripOption.ProtocolVersionNumber protocolVersion, out Guid transitionId, out CoauthStatusType coauthStatus)
		{
			using (new SPMonitoredScope("Cobalt: ExclusiveLockRequest ConvertToSchemaAndAddClientToCoauthSession", 15000u, new SPSqlQueryCounter()))
			{
				using (DisposalEscrow disposalEscrow = new DisposalEscrow())
				{
					transitionId = Guid.Empty;
					coauthStatus = CoauthStatusType.None;
					if (spFile.Web.Site.WebApplication.DisableCoauthoring)
					{
						throw new ErrorException(ErrorValue.LockNotConvertedAsCoauthDisabled);
					}
					spFile.ConvertLock(SPFile.SPLockType.Exclusive, SPFile.SPLockType.Shared, exclusiveLockId, schemaLockId, new TimeSpan(0, 0, (int)timeout));
					int num = 0;
					CobaltTransientDataBlobPartition<RefcountBlob> cobaltTransientDataBlobPartition = new CobaltTransientDataBlobPartition<RefcountBlob>(spFile, disposalEscrow);
					while (num < c_nRetryBlobLimit)
					{
						num++;
						bool flag = !FCoauthTransitionsDisabled(spFile) && doCoauthTransition;
						RefcountBlob cobaltBlob;
						try
						{
							cobaltBlob = cobaltTransientDataBlobPartition.GetCobaltBlob(fCreateIfNotExists: true);
						}
						catch (ErrorException e)
						{
							OnFailedStoreOperation(spFile, e);
							continue;
						}
						int num2 = cobaltBlob.CountClients();
						if (cobaltBlob.IsEndingSession())
						{
							continue;
						}
						cobaltBlob.AddClient(clientId, timeout, out var alreadyExisted);
						List<object> list = new List<object>();
						if (flag)
						{
							transitionId = spFile.UniqueId;
							if (cobaltBlob.CountClients() == 1)
							{
								coauthStatus = CoauthStatusType.Alone;
								foreach (object key in spFile.Properties.Keys)
								{
									if (key is string text && text.StartsWith(CobaltUtils.CachedNewAuthorInSessionPrefix))
									{
										list.Add(text);
									}
								}
							}
							else
							{
								cobaltBlob.SetFDocumentCoauthored(fDocumentCoauthored: true);
								if (cobaltBlob.CountClients() == 2 && num2 == 1 && CoauthTransitionTable.Current != null)
								{
									CoauthTransitionTable.Current.AddDocIdToTransitionTable(transitionId);
								}
								coauthStatus = CoauthStatusType.Coauthoring;
							}
						}
						else
						{
							cobaltBlob.SetFDocumentCoauthored(fDocumentCoauthored: true);
						}
						try
						{
							cobaltTransientDataBlobPartition.WriteCobaltBlob(cobaltBlob);
						}
						catch (ErrorException e2)
						{
							OnFailedStoreOperation(spFile, e2);
							continue;
						}
						if (!IsProtocolClientManagingEditorsTable(protocolVersion))
						{
							TryAddToEditorsTable(spFile, clientId, timeout);
						}
						bool? areWeCoauthoring = null;
						bool? isNewAuthorInSession = null;
						if (cobaltBlob.CountClients() > 1)
						{
							areWeCoauthoring = true;
						}
						if (!alreadyExisted)
						{
							isNewAuthorInSession = true;
						}
						CobaltUtils.UpdateCachedValuesInPropertyBag(areWeCoauthoring, isNewAuthorInSession, list, spFile, schemaLockId);
						return;
					}
				}
				throw new ErrorException(ErrorValue.CoauthRefBlobConcurrencyViolation);
			}
		}

		private static void EnsureSchemaLock(SPFile spFile, string schemaLockId, string exclusiveLockId, Guid clientId, TimeSpan timeout, bool fAllowFallbackToExclusive, bool fCoauthSessionExists, out LockType lockType, out ExclusiveLockReturnReasonType exclusiveLockReturnReasonType)
		{
			using (new SPMonitoredScope("Cobalt: CoauthSubRequest EnsureSchemaLock", 15000u, new SPSqlQueryCounter()))
			{
				lockType = LockType.None;
				exclusiveLockReturnReasonType = ExclusiveLockReturnReasonType.None;
				bool disableCoauthoring = spFile.Web.Site.WebApplication.DisableCoauthoring;
				if (!disableCoauthoring)
				{
					bool flag = false;
					bool flag2 = false;
					bool flag3 = false;
					bool flag4 = false;
					if (fCoauthSessionExists)
					{
						try
						{
							if (DateTime.UtcNow.AddSeconds(timeout.TotalSeconds).CompareTo(spFile.LockExpires) > 0)
							{
								DateTime lockExpires = spFile.LockExpires;
								spFile.RefreshLock(schemaLockId, timeout);
								FileLockThrottler current = FileLockThrottler.Current;
								if (current != null && (DateTime.UtcNow + timeout - lockExpires).TotalMinutes < 5.0)
								{
									current.RecordClientLockRequest(FileLockThrottler.ClientAndDocIdString(clientId, spFile.UniqueId.ToString()), DateTime.UtcNow);
								}
							}
							else
							{
								string lockId = spFile.LockId;
								if (lockId == null)
								{
									flag = true;
								}
								else if (!lockId.Equals(schemaLockId))
								{
									throw new ErrorException(new Error(ErrorValue.FileAlreadyLockedOnServer, GetLockedByUserIdentity(spFile)));
								}
							}
							if (!flag)
							{
								lockType = LockType.SchemaLock;
								return;
							}
						}
						catch (SPFileLockException ex)
						{
							if (ex.Type == SPFileLockExceptionType.NoLockExists)
							{
								flag = true;
							}
							else
							{
								if ((ex.Type != SPFileLockExceptionType.ExclusiveLockExists && (ex.Type != SPFileLockExceptionType.BadLockArguments || ex.LockType != SPFile.SPLockType.Exclusive)) || !(spFile.Web.CurrentUser.LoginName == spFile.LockedByUser.LoginName) || !Guid.TryParse(exclusiveLockId, out var result) || !AreGuidsEqual(result, ex.LockId))
								{
									throw;
								}
								flag4 = true;
							}
						}
						catch (SPFileCheckOutException)
						{
							if (spFile.CheckOutType == SPFile.SPCheckOutType.None)
							{
								throw;
							}
							flag3 = true;
						}
					}
					if (flag || !fCoauthSessionExists)
					{
						try
						{
							spFile.Lock(SPFile.SPLockType.Shared, schemaLockId, timeout);
							lockType = LockType.SchemaLock;
							return;
						}
						catch (SPFileLockException ex3)
						{
							if (ex3.Type == SPFileLockExceptionType.SharedLockExists && Guid.TryParse(schemaLockId, out var result2) && AreGuidsEqual(result2, ex3.LockId))
							{
								flag2 = true;
							}
							else
							{
								if ((ex3.Type != SPFileLockExceptionType.ExclusiveLockExists && (ex3.Type != SPFileLockExceptionType.BadLockArguments || ex3.LockType != SPFile.SPLockType.Exclusive)) || !(spFile.Web.CurrentUser.LoginName == spFile.LockedByUser.LoginName) || !Guid.TryParse(schemaLockId, out result2) || !AreGuidsEqual(result2, ex3.LockId))
								{
									throw;
								}
								flag4 = true;
							}
						}
						catch (SPFileCheckOutException)
						{
							if (spFile.CheckOutType == SPFile.SPCheckOutType.None)
							{
								throw;
							}
							flag3 = true;
						}
					}
					if (flag2)
					{
						if (DateTime.UtcNow.AddSeconds(timeout.TotalSeconds).CompareTo(spFile.LockExpires) > 0)
						{
							spFile.RefreshLock(schemaLockId, timeout);
						}
						lockType = LockType.SchemaLock;
						return;
					}
					if (flag3)
					{
						if (fAllowFallbackToExclusive)
						{
							spFile.Lock(SPFile.SPLockType.Exclusive, exclusiveLockId, timeout);
							lockType = LockType.ExclusiveLock;
							exclusiveLockReturnReasonType = ExclusiveLockReturnReasonType.CheckedOutByCurrentUser;
							return;
						}
						throw new ErrorException(new Error(ErrorValue.FileAlreadyCheckedOutOnServer, GetCheckedOutByUserIdentity(spFile)));
					}
					if (!flag4)
					{
						throw new ErrorException(ErrorValue.LockRequestFail);
					}
					spFile.RefreshLock(exclusiveLockId, timeout);
					if (spFile.Web.CurrentUser.LoginName == spFile.CheckedOutByUser.LoginName)
					{
						exclusiveLockReturnReasonType = ExclusiveLockReturnReasonType.CheckedOutByCurrentUser;
					}
					else
					{
						exclusiveLockReturnReasonType = ExclusiveLockReturnReasonType.CurrentUserHasExclusiveLock;
					}
					lockType = LockType.ExclusiveLock;
				}
				else
				{
					if (!disableCoauthoring || !fAllowFallbackToExclusive)
					{
						throw new ErrorException(ErrorValue.FileNotLockedOnServer);
					}
					spFile.Lock(SPFile.SPLockType.Exclusive, exclusiveLockId, timeout);
					exclusiveLockReturnReasonType = ExclusiveLockReturnReasonType.CoauthoringDisabled;
					lockType = LockType.ExclusiveLock;
				}
			}
		}

		private static void JoinCoauthSession(SPFile spFile, string schemaLockId, string exclusiveLockId, Guid clientId, uint timeout, bool allowFallbackToExclusiveLock, bool doCoauthTransition, GenericRoundtripOption.ProtocolVersionNumber protocolVersion, out LockType lockType, out ExclusiveLockReturnReasonType exclusiveLockReturnReason, out CoauthStatusType coauthStatusType)
		{
			lockType = LockType.None;
			exclusiveLockReturnReason = ExclusiveLockReturnReasonType.None;
			coauthStatusType = CoauthStatusType.None;
			FileLockThrottler current = FileLockThrottler.Current;
			if (current != null)
			{
				string clientAndDocId = FileLockThrottler.ClientAndDocIdString(clientId, spFile.UniqueId.ToString());
				if (current.ShouldIThrottleClient(clientAndDocId))
				{
					ULS.SendTraceTag(6940687u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Throttling client {0} for making too many schema lock requests", clientId);
					return;
				}
			}
			using (DisposalEscrow disposalEscrow = new DisposalEscrow())
			{
				int num = 0;
				bool flag = false;
				int coauthoringMaxAuthors = spFile.Web.Site.WebApplication.WebService.CoauthoringMaxAuthors;
				CobaltTransientDataBlobPartition<RefcountBlob> cobaltTransientDataBlobPartition = new CobaltTransientDataBlobPartition<RefcountBlob>(spFile, disposalEscrow);
				while (num < c_nRetryBlobLimit)
				{
					num++;
					RefcountBlob cobaltBlob;
					try
					{
						cobaltBlob = cobaltTransientDataBlobPartition.GetCobaltBlob(fCreateIfNotExists: true);
					}
					catch (ErrorException e)
					{
						OnFailedStoreOperation(spFile, e);
						continue;
					}
					if (cobaltBlob.IsEndingSession())
					{
						continue;
					}
					int num2 = cobaltBlob.CountClients();
					bool fCoauthSessionExists = num2 > 0;
					if (!flag)
					{
						EnsureSchemaLock(spFile, schemaLockId, exclusiveLockId, clientId, new TimeSpan(0, 0, (int)timeout), allowFallbackToExclusiveLock, fCoauthSessionExists, out lockType, out exclusiveLockReturnReason);
						if (lockType == LockType.ExclusiveLock)
						{
							return;
						}
						flag = true;
					}
					if (num2 == coauthoringMaxAuthors && !cobaltBlob.IsClientPresent(clientId))
					{
						throw new ErrorException(ErrorValue.NumberOfCoauthorsReachedMax);
					}
					cobaltBlob.AddClient(clientId, timeout, out var alreadyExisted);
					List<object> list = new List<object>();
					if (doCoauthTransition)
					{
						if (cobaltBlob.CountClients() == 1)
						{
							coauthStatusType = CoauthStatusType.Alone;
							foreach (object key in spFile.Properties.Keys)
							{
								if (key is string text && text.StartsWith(CobaltUtils.CachedNewAuthorInSessionPrefix))
								{
									list.Add(text);
								}
							}
						}
						else
						{
							cobaltBlob.SetFDocumentCoauthored(fDocumentCoauthored: true);
							if (cobaltBlob.CountClients() == 2 && num2 == 1 && CoauthTransitionTable.Current != null)
							{
								CoauthTransitionTable.Current.AddDocIdToTransitionTable(spFile.UniqueId);
							}
							coauthStatusType = CoauthStatusType.Coauthoring;
						}
					}
					else
					{
						cobaltBlob.SetFDocumentCoauthored(fDocumentCoauthored: true);
					}
					try
					{
						cobaltTransientDataBlobPartition.WriteCobaltBlob(cobaltBlob);
					}
					catch (ErrorException e2)
					{
						OnFailedStoreOperation(spFile, e2);
						continue;
					}
					if (!IsProtocolClientManagingEditorsTable(protocolVersion))
					{
						TryAddToEditorsTable(spFile, clientId, timeout);
					}
					bool? areWeCoauthoring = null;
					if (cobaltBlob.CountClients() > 1)
					{
						areWeCoauthoring = true;
					}
					bool? isNewAuthorInSession = null;
					if (!alreadyExisted)
					{
						isNewAuthorInSession = true;
					}
					CobaltUtils.UpdateCachedValuesInPropertyBag(areWeCoauthoring, isNewAuthorInSession, list, spFile, schemaLockId);
					try
					{
						SPAnalyticsUsageEntry.LogAnalyticsEvent(1, string.Format(CultureInfo.InvariantCulture, "{0}/{1}", new object[2]
						{
							spFile.Web.Url,
							spFile.Url
						}), spFile.Web.Site);
						return;
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(6940688u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "SpAnalyticsUsageEntry.LogAnalyticsEvent threw {0} Callstack: {1}", ex.ToString(), ex.StackTrace);
						return;
					}
				}
			}
			throw new ErrorException(ErrorValue.CoauthRefBlobConcurrencyViolation);
		}

		private static void ExitCoauthSession(SPFile spFile, string schemaLockId, Guid clientId, GenericRoundtripOption.ProtocolVersionNumber protocolVersion)
		{
			using (new SPMonitoredScope("Cobalt: ExitCoauthSession", 15000u, new SPSqlQueryCounter()))
			{
				using (DisposalEscrow disposalEscrow = new DisposalEscrow())
				{
					int num = 0;
					CobaltTransientDataBlobPartition<RefcountBlob> cobaltTransientDataBlobPartition = new CobaltTransientDataBlobPartition<RefcountBlob>(spFile, disposalEscrow);
					while (num < c_nRetryBlobLimit)
					{
						num++;
						RefcountBlob cobaltBlob;
						try
						{
							cobaltBlob = cobaltTransientDataBlobPartition.GetCobaltBlob(fCreateIfNotExists: false);
						}
						catch (ErrorException e)
						{
							OnFailedStoreOperation(spFile, e);
							continue;
						}
						if (cobaltBlob == null)
						{
							return;
						}
						if (cobaltBlob.IsEndingSession())
						{
							continue;
						}
						if (cobaltBlob.IsClientPresent(clientId))
						{
							cobaltBlob.RemoveClient(clientId);
							if (cobaltBlob.CountClients() > 0)
							{
								try
								{
									cobaltTransientDataBlobPartition.WriteCobaltBlob(cobaltBlob);
								}
								catch (ErrorException e2)
								{
									OnFailedStoreOperation(spFile, e2);
									continue;
								}
								if (!IsProtocolClientManagingEditorsTable(protocolVersion))
								{
									TryRemoveFromEditorsTable(spFile, clientId);
								}
							}
							else
							{
								cobaltBlob.SetEndingSessionFlag();
								try
								{
									cobaltTransientDataBlobPartition.WriteCobaltBlob(cobaltBlob);
								}
								catch (ErrorException e3)
								{
									OnFailedStoreOperation(spFile, e3);
									continue;
								}
								spFile.ReleaseLock(schemaLockId);
								cobaltTransientDataBlobPartition.DeleteNonDefaultCobaltBlobPartitions();
								if (FileLockThrottler.Current != null)
								{
									FileLockThrottler.Current.DeleteThrottlingInfo(FileLockThrottler.ClientAndDocIdString(clientId, spFile.UniqueId.ToString()));
								}
							}
							CobaltUtils.UpdateCachedValuesInPropertyBag(cobaltBlob.CountClients() > 1, false, null, spFile, (cobaltBlob.CountClients() > 0) ? schemaLockId : null);
							return;
						}
						throw new ErrorException(ErrorValue.InvalidCoauthSession);
					}
				}
				throw new ErrorException(ErrorValue.CoauthRefBlobConcurrencyViolation);
			}
		}

		private static void RefreshCoauthSession(SPFile spFile, Guid clientId, string schemaLockId, uint timeout, bool doCoauthTransition, GenericRoundtripOption.ProtocolVersionNumber protocolVersion, out CoauthStatusType coauthStatus, out LockType lockType, out ExclusiveLockReturnReasonType exclusiveLockReturnReason)
		{
			using (new SPMonitoredScope("Cobalt: RefreshCoauthSession", 15000u, new SPSqlQueryCounter()))
			{
				coauthStatus = CoauthStatusType.None;
				lockType = LockType.None;
				exclusiveLockReturnReason = ExclusiveLockReturnReasonType.None;
				FileLockThrottler current = FileLockThrottler.Current;
				if (current != null)
				{
					string clientAndDocId = FileLockThrottler.ClientAndDocIdString(clientId, spFile.UniqueId.ToString());
					if (current.ShouldIThrottleClient(clientAndDocId))
					{
						ULS.SendTraceTag(6940689u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Throttling client {0} for making too many schema lock requests", clientId);
						return;
					}
				}
				EnsureSchemaLock(spFile, schemaLockId, Guid.Empty.ToString(), clientId, new TimeSpan(0, 0, (int)timeout), fAllowFallbackToExclusive: false, fCoauthSessionExists: true, out lockType, out exclusiveLockReturnReason);
				if (lockType == LockType.ExclusiveLock)
				{
					return;
				}
				using (DisposalEscrow disposalEscrow = new DisposalEscrow())
				{
					int num = 0;
					CobaltTransientDataBlobPartition<RefcountBlob> cobaltTransientDataBlobPartition = new CobaltTransientDataBlobPartition<RefcountBlob>(spFile, disposalEscrow);
					while (num < c_nRetryBlobLimit)
					{
						num++;
						RefcountBlob cobaltBlob;
						try
						{
							cobaltBlob = cobaltTransientDataBlobPartition.GetCobaltBlob(fCreateIfNotExists: true);
						}
						catch (ErrorException e)
						{
							OnFailedStoreOperation(spFile, e);
							continue;
						}
						if (cobaltBlob.IsEndingSession())
						{
							continue;
						}
						int num2 = cobaltBlob.CountClients();
						if (!cobaltBlob.IsClientPresent(clientId))
						{
							int coauthoringMaxAuthors = spFile.Web.Site.WebApplication.WebService.CoauthoringMaxAuthors;
							if (num2 == coauthoringMaxAuthors)
							{
								throw new ErrorException(ErrorValue.NumberOfCoauthorsReachedMax);
							}
						}
						cobaltBlob.AddClient(clientId, timeout, out var _);
						if (doCoauthTransition)
						{
							if (cobaltBlob.CountClients() == 1)
							{
								coauthStatus = CoauthStatusType.Alone;
							}
							else
							{
								cobaltBlob.SetFDocumentCoauthored(fDocumentCoauthored: true);
								coauthStatus = CoauthStatusType.Coauthoring;
							}
						}
						try
						{
							cobaltTransientDataBlobPartition.WriteCobaltBlob(cobaltBlob);
						}
						catch (ErrorException e2)
						{
							OnFailedStoreOperation(spFile, e2);
							continue;
						}
						if (!IsProtocolClientManagingEditorsTable(protocolVersion))
						{
							TryAddToEditorsTable(spFile, clientId, timeout);
						}
						if (cobaltBlob.CountClients() > 1)
						{
							CobaltUtils.UpdateCachedValuesInPropertyBag(true, null, null, spFile, schemaLockId);
						}
						return;
					}
				}
				throw new ErrorException(ErrorValue.CoauthRefBlobConcurrencyViolation);
			}
		}

		private static void ConvertToExclusive(SPFile spFile, string schemaLockId, string exclusiveLockId, Guid clientId, TimeSpan timeout, bool releaseLockOnConversionFailure)
		{
			using (new SPMonitoredScope("Cobalt: ConvertToExclusive", 15000u, new SPSqlQueryCounter()))
			{
				using (DisposalEscrow disposalEscrow = new DisposalEscrow())
				{
					int num = 0;
					bool flag = false;
					CobaltTransientDataBlobPartition<RefcountBlob> cobaltTransientDataBlobPartition = new CobaltTransientDataBlobPartition<RefcountBlob>(spFile, disposalEscrow);
					while (num < c_nRetryBlobLimit)
					{
						num++;
						RefcountBlob cobaltBlob;
						try
						{
							cobaltBlob = cobaltTransientDataBlobPartition.GetCobaltBlob(fCreateIfNotExists: false);
						}
						catch (ErrorException e)
						{
							OnFailedStoreOperation(spFile, e);
							continue;
						}
						if (cobaltBlob == null || spFile.LockType != SPFile.SPLockType.Shared || !cobaltBlob.IsClientPresent(clientId))
						{
							throw new ErrorException(ErrorValue.InvalidCoauthSession);
						}
						if (cobaltBlob.IsEndingSession())
						{
							continue;
						}
						if (cobaltBlob.CountClients() != 1)
						{
							flag = true;
							if (!releaseLockOnConversionFailure)
							{
								throw new ErrorException(ErrorValue.MultipleClientsInCoauthSession);
							}
						}
						cobaltBlob.RemoveClient(clientId);
						if (!flag)
						{
							cobaltBlob.SetEndingSessionFlag();
						}
						try
						{
							cobaltTransientDataBlobPartition.WriteCobaltBlob(cobaltBlob);
						}
						catch (ErrorException e2)
						{
							OnFailedStoreOperation(spFile, e2);
							continue;
						}
						if (releaseLockOnConversionFailure && flag)
						{
							throw new ErrorException(ErrorValue.ExitCoauthSessionAsConvertToExclusiveFailed);
						}
						spFile.ConvertLock(SPFile.SPLockType.Shared, SPFile.SPLockType.Exclusive, schemaLockId, exclusiveLockId, timeout);
						cobaltTransientDataBlobPartition.DeleteNonDefaultCobaltBlobPartitions();
						CobaltUtils.UpdateCachedValuesInPropertyBag(false, false, null, spFile, exclusiveLockId);
						return;
					}
				}
				throw new ErrorException(ErrorValue.CoauthRefBlobConcurrencyViolation);
			}
		}

		private static void OnFailedStoreOperation(SPFile spFile, ErrorException e)
		{
			if (e.Error.ErrorValue == ErrorValue.CoherencyFailure || e.Error.ErrorValue == ErrorValue.StoreBusyRetryLater)
			{
				spFile.Dirty();
				return;
			}
			throw e;
		}

		private static void CheckLockAvailability(SPFile spFile, Guid schemaLockId)
		{
			using (new SPMonitoredScope("Cobalt: CheckLockAvailability", 15000u, new SPSqlQueryCounter()))
			{
				SPFile.SPLockType lockType = spFile.LockType;
				if (lockType != SPFile.SPLockType.None && (lockType != SPFile.SPLockType.Shared || !AreGuidsEqual(schemaLockId, spFile.LockId)))
				{
					throw new ErrorException(new Error(ErrorValue.FileAlreadyLockedOnServer, GetLockedByUserIdentity(spFile)));
				}
				if (spFile.CheckOutType != SPFile.SPCheckOutType.None && spFile.Web.CurrentUser.LoginName != spFile.CheckedOutByUser.LoginName)
				{
					throw new ErrorException(ErrorValue.FileAlreadyCheckedOutOnServer);
				}
			}
		}

		private static bool TryAddToEditorsTable(SPFile spFile, Guid clientId, uint timeout)
		{
			using DisposalEscrow disposalEscrow = new DisposalEscrow();
			try
			{
				int num = 0;
				CobaltTransientDataBlobPartition<EditorsTableBlob> cobaltTransientDataBlobPartition = new CobaltTransientDataBlobPartition<EditorsTableBlob>(spFile, disposalEscrow);
				ULS.SendTraceTag(6940690u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Trying to add client {0} to editors table.", clientId);
				while (num < c_nRetryBlobLimit)
				{
					num++;
					EditorsTableBlob cobaltBlob;
					try
					{
						cobaltBlob = cobaltTransientDataBlobPartition.GetCobaltBlob(fCreateIfNotExists: true);
					}
					catch (ErrorException e)
					{
						OnFailedStoreOperation(spFile, e);
						continue;
					}
					if (cobaltBlob == null)
					{
						return false;
					}
					cobaltBlob.AddClient(clientId, spFile, hasEditPermission: true, timeout);
					try
					{
						cobaltTransientDataBlobPartition.WriteCobaltBlob(cobaltBlob);
					}
					catch (ErrorException e2)
					{
						OnFailedStoreOperation(spFile, e2);
						continue;
					}
					return true;
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6940691u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Failed to add editor: {0}", ex);
			}
			return false;
		}

		private static bool TryRemoveFromEditorsTable(SPFile spFile, Guid clientId)
		{
			using DisposalEscrow disposalEscrow = new DisposalEscrow();
			try
			{
				int num = 0;
				CobaltTransientDataBlobPartition<EditorsTableBlob> cobaltTransientDataBlobPartition = new CobaltTransientDataBlobPartition<EditorsTableBlob>(spFile, disposalEscrow);
				ULS.SendTraceTag(6940692u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Trying to remove client {0} from editors table.", clientId);
				while (num < c_nRetryBlobLimit)
				{
					num++;
					EditorsTableBlob cobaltBlob;
					try
					{
						cobaltBlob = cobaltTransientDataBlobPartition.GetCobaltBlob(fCreateIfNotExists: false);
					}
					catch (ErrorException e)
					{
						OnFailedStoreOperation(spFile, e);
						continue;
					}
					if (cobaltBlob == null)
					{
						return false;
					}
					cobaltBlob.RemoveClient(clientId, spFile);
					try
					{
						cobaltTransientDataBlobPartition.WriteCobaltBlob(cobaltBlob);
					}
					catch (ErrorException e2)
					{
						OnFailedStoreOperation(spFile, e2);
						continue;
					}
					return true;
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6940693u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Failed to add editor: {0}", ex);
			}
			return false;
		}

		private static string GetLockedByUserIdentity(SPFile spfile)
		{
			if (spfile.Web.Site.WebApplication.UseClaimsAuthentication)
			{
				return spfile.LockedByUser.Name.ToString();
			}
			return spfile.LockedByUser.LoginName.ToString();
		}

		private static string GetCheckedOutByUserIdentity(SPFile spfile)
		{
			if (spfile.Web.Site.WebApplication.UseClaimsAuthentication)
			{
				return spfile.CheckedOutByUser.Name.ToString();
			}
			return spfile.CheckedOutByUser.LoginName.ToString();
		}

		private static bool FCoauthTransitionsDisabled(SPFile spfile)
		{
			SPWebApplication webApplication = spfile.Web.Site.WebApplication;
			bool result = false;
			if (spfile.Web.Site.WebApplication.Properties.ContainsKey(s_DisableCoauthTransitions))
			{
				try
				{
					result = Convert.ToBoolean(webApplication.Properties[s_DisableCoauthTransitions], CultureInfo.InvariantCulture);
				}
				catch (InvalidCastException)
				{
				}
				catch (FormatException)
				{
				}
				catch (ArgumentException)
				{
				}
			}
			return result;
		}

		private static bool AreGuidsEqual(Guid guid1, string guid2)
		{
			if (Guid.TryParse(guid2, out var result))
			{
				return guid1.Equals(result);
			}
			return false;
		}

		private static bool IsProtocolClientManagingEditorsTable(GenericRoundtripOption.ProtocolVersionNumber protocolVersion)
		{
			if (protocolVersion.MajorVersion >= 2)
			{
				return protocolVersion.MinorVersion < 2;
			}
			return true;
		}
	}

	private SPFile m_spFile;

	internal static int c_nRetryBlobLimit = 8;

	internal static ushort c_nRetryLimitForFailureType = 5;

	internal static string s_DisableCoauthTransitions = "DisableCoauthTransitions";

	public SPFile SpFile
	{
		get
		{
			return m_spFile;
		}
		set
		{
			m_spFile = value;
		}
	}

	public override bool HandlesRequest(Request request)
	{
		return request.RequestCategory == RequestCategory.Coauth;
	}

	protected override void OnExecuteRequest(Request request)
	{
		if (request.Completed)
		{
			return;
		}
		if (m_spFile == null)
		{
			request.SetCompletedWithError(new Error(ErrorValue.RequestFailedForUnknownReason));
			return;
		}
		try
		{
			RequestHandler.HandleRequest(request, SpFile);
		}
		catch (FileNotFoundException)
		{
			request.SetCompletedWithError(new Error(ErrorValue.FileNotFound));
		}
		catch (CommunicationException ex2)
		{
			if (ex2.InnerException == null || (ex2.InnerException.GetType() == typeof(HttpException) && ((HttpException)ex2.InnerException).ErrorCode != -2147024809))
			{
				ULS.SendExceptionTag(6940676u, ULSCat.msoulscat_WSS_Cobalt, ex2);
			}
			request.SetCompletedWithError(new Error(ErrorValue.InvalidArgument, ex2.Message));
		}
		catch (UnauthorizedAccessException ex3)
		{
			request.SetCompletedWithError(new Error(CobaltUtils.AccessDeniedError(m_spFile.Web.Site, request), ex3.Message));
		}
		catch (Exception e)
		{
			CobaltCoreHostServices.Instance.CompleteRequestWithError(request, e);
		}
	}
}
