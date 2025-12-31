using System;
using System.Globalization;
using System.IO;
using System.Linq;
using Cobalt;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;

namespace Microsoft.SharePoint.Utilities;

internal class StsEditorsTableRequestProcessor : RequestProcessor
{
	private readonly DisposalEscrow _disposal;

	private readonly string m_roundtripId = Guid.NewGuid().ToString();

	private Roundtrip _roundtrip;

	private RequestIdTracker _requestTracker;

	private SPFile m_spFile;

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

	public RequestIdTracker RequestTracker
	{
		get
		{
			return _requestTracker;
		}
		set
		{
			_requestTracker = value;
		}
	}

	public Roundtrip Roundtrip
	{
		get
		{
			return _roundtrip;
		}
		set
		{
			_roundtrip = value;
		}
	}

	public StsEditorsTableRequestProcessor(DisposalEscrow disposal)
	{
		_disposal = disposal;
	}

	public override bool HandlesRequest(Request request)
	{
		return request.RequestCategory == RequestCategory.EditorsTable;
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
		int numEditorsInTable = -1;
		try
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				bool flag = false;
				if ((m_spFile.EffectiveRawPermissions & SPBasePermissions.EditListItems) != SPBasePermissions.EditListItems)
				{
					flag = true;
					SPSite sPSite = new SPSite(m_spFile.Web.Site.ID);
					_disposal.Add(sPSite);
					SPWeb sPWeb = sPSite.OpenWeb(m_spFile.Web.ID);
					if (sPWeb != null)
					{
						_disposal.Add(sPWeb);
						m_spFile = sPWeb.GetFile(m_spFile.Url);
					}
				}
				if (request is JoinEditingSessionRequest joinEditingSessionRequest)
				{
					if (flag && joinEditingSessionRequest.Input.AsEditor)
					{
						throw new ErrorException(CobaltUtils.AccessDeniedError(m_spFile.Web.Site, request));
					}
					HandleJoinEditingSession(joinEditingSessionRequest, out numEditorsInTable);
				}
				else if (request is RefreshEditingSessionRequest refreshEditingSessionRequest)
				{
					if (flag && refreshEditingSessionRequest.Input.AsEditor)
					{
						throw new ErrorException(CobaltUtils.AccessDeniedError(m_spFile.Web.Site, request));
					}
					HandleRefreshEditingSession(refreshEditingSessionRequest, out numEditorsInTable);
				}
				else if (request is LeaveEditingSessionRequest leaveEditing)
				{
					HandleLeaveEditingSession(leaveEditing, out numEditorsInTable);
				}
				else if (request is UpdateEditorMetadataRequest updateMetadata)
				{
					HandleUpdateEditorMetadata(updateMetadata, out numEditorsInTable);
				}
				else if (request is RemoveEditorMetadataRequest removeMetadata)
				{
					HandleRemoveEditorMetadata(removeMetadata, out numEditorsInTable);
				}
				else if (request is EnumerateEditorsRequest enumerateEditorsRequest)
				{
					HandleEnumerateEditorsTable(enumerateEditorsRequest, out numEditorsInTable);
				}
				else
				{
					request.SetCompletedWithError(new Error(ErrorValue.RequestNotSupported));
				}
			});
		}
		catch (FileNotFoundException)
		{
			request.SetCompletedWithError(new Error(ErrorValue.FileNotFound));
		}
		catch (UnauthorizedAccessException ex2)
		{
			request.SetCompletedWithError(new Error(CobaltUtils.AccessDeniedError(m_spFile.Web.Site, request), ex2.Message));
		}
		catch (ErrorException ex3)
		{
			request.SetCompletedWithError(ex3.Error);
		}
		catch (Exception e)
		{
			CobaltCoreHostServices.Instance.CompleteRequestWithError(request, e);
		}
		WriteEditorsTableConciseEntry(request, numEditorsInTable);
	}

	private void WriteEditorsTableConciseEntry(Request request, int numEditorsInTable)
	{
		try
		{
			string text = "";
			string text2 = (m_spFile.Exists ? (m_spFile.Web.Url + "/" + m_spFile.Url) : "FILE_NOT_FOUND");
			string text3 = "Unknown";
			if (m_spFile.Web != null && m_spFile.Web.CurrentUser != null && m_spFile.Web.CurrentUser.LoginName != null)
			{
				text3 = m_spFile.Web.CurrentUser.LoginName;
			}
			string text4;
			string text5;
			if (request is JoinEditingSessionRequest joinEditingSessionRequest)
			{
				text4 = "JoinSession";
				text5 = joinEditingSessionRequest.Input.ClientId.ToString();
				text += string.Format(CultureInfo.InvariantCulture, "[AsEditor={0}] [Timeout={1}]", new object[2]
				{
					joinEditingSessionRequest.Input.AsEditor,
					joinEditingSessionRequest.Input.Timeout
				});
			}
			else if (request is LeaveEditingSessionRequest leaveEditingSessionRequest)
			{
				text4 = "LeaveSession";
				text5 = leaveEditingSessionRequest.Input.ClientId.ToString();
			}
			else if (request is RefreshEditingSessionRequest refreshEditingSessionRequest)
			{
				text4 = "RefreshSession";
				text5 = refreshEditingSessionRequest.Input.ClientId.ToString();
				text += string.Format(CultureInfo.InvariantCulture, "[AsEditor={0}] [Timeout={1}]", new object[2]
				{
					refreshEditingSessionRequest.Input.AsEditor,
					refreshEditingSessionRequest.Input.Timeout
				});
			}
			else if (request is UpdateEditorMetadataRequest updateEditorMetadataRequest)
			{
				text4 = "UpdateMetadata";
				text5 = updateEditorMetadataRequest.Input.ClientId.ToString();
				text += string.Format(CultureInfo.InvariantCulture, "[Key={0}] [Value={1}]", new object[2]
				{
					updateEditorMetadataRequest.Input.Key,
					updateEditorMetadataRequest.Input.Value
				});
			}
			else if (request is RemoveEditorMetadataRequest removeEditorMetadataRequest)
			{
				text4 = "RemoveMetadata";
				text5 = removeEditorMetadataRequest.Input.ClientId.ToString();
				text += string.Format(CultureInfo.InvariantCulture, "[Key={0}]", new object[1] { removeEditorMetadataRequest.Input.Key });
			}
			else if (request is EnumerateEditorsRequest)
			{
				text4 = "Enumerate";
				text5 = "Unknown";
			}
			else
			{
				text4 = (text5 = "Unknown");
			}
			string output = string.Format(CultureInfo.InvariantCulture, "EditorsTableConcise [Action={0} Result={1}] [Url={2}] [ClientId={3}] [UserAgent={4} BuildNumber={5}] [Username={6}] [TotalEditors={7}] {8}", text4, request.CompletedSuccessfully ? "Success" : request.Error.ToString(), text2, text5, request.RoundtripOptions.Option<CoreRoundtripOption>().Input.UserAgent.Description, request.RoundtripOptions.Option<CoreRoundtripOption>().Input.UserAgent.ClientBuildNumber, text3, numEditorsInTable, text);
			ULS.SendTraceTag(6940694u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, output);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6940695u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Writing editor's table concise log threw error: {0}. ERROR HANDLED and IGNORED. Stack: {1}", ex.Message.ToString(), ex.StackTrace);
		}
	}

	private void HandleJoinEditingSession(JoinEditingSessionRequest joinEditing, out int numEditorsInTable)
	{
		using (new SPMonitoredScope("Cobalt: JoinEditingSession", 15000u, new SPSqlQueryCounter()))
		{
			using DisposalEscrow disposalEscrow = new DisposalEscrow();
			int num = 0;
			CobaltTransientDataBlobPartition<EditorsTableBlob> cobaltTransientDataBlobPartition = new CobaltTransientDataBlobPartition<EditorsTableBlob>(m_spFile, disposalEscrow);
			numEditorsInTable = -1;
			while (num < StsCoauthRequestProcessor.c_nRetryBlobLimit)
			{
				num++;
				EditorsTableBlob cobaltBlob;
				try
				{
					cobaltBlob = cobaltTransientDataBlobPartition.GetCobaltBlob(fCreateIfNotExists: true);
					cobaltBlob.RoundtripId = joinEditing.GenericRoundtripOption.Input.CorrelationId ?? m_roundtripId;
					numEditorsInTable = cobaltBlob.CountClients();
				}
				catch (ErrorException e)
				{
					OnFailedStoreOperation(m_spFile, e);
					continue;
				}
				if (!cobaltBlob.IsEndingSession())
				{
					bool asEditor = joinEditing.Input.AsEditor;
					cobaltBlob.AddClient(joinEditing.Input.ClientId, m_spFile, asEditor, joinEditing.Input.Timeout);
					try
					{
						cobaltTransientDataBlobPartition.WriteCobaltBlob(cobaltBlob);
					}
					catch (ErrorException e2)
					{
						OnFailedStoreOperation(m_spFile, e2);
						continue;
					}
					joinEditing.SetCompletedSuccessfully();
					numEditorsInTable = cobaltBlob.CountClients();
					return;
				}
			}
			joinEditing.SetCompletedWithError(new Error(ErrorValue.CoauthRefBlobConcurrencyViolation));
		}
	}

	private void HandleRefreshEditingSession(RefreshEditingSessionRequest refreshEditing, out int numEditorsInTable)
	{
		using (new SPMonitoredScope("Cobalt: JoinEditingSession", 15000u, new SPSqlQueryCounter()))
		{
			using DisposalEscrow disposalEscrow = new DisposalEscrow();
			int num = 0;
			CobaltTransientDataBlobPartition<EditorsTableBlob> cobaltTransientDataBlobPartition = new CobaltTransientDataBlobPartition<EditorsTableBlob>(m_spFile, disposalEscrow);
			numEditorsInTable = -1;
			while (num < StsCoauthRequestProcessor.c_nRetryBlobLimit)
			{
				num++;
				EditorsTableBlob cobaltBlob;
				try
				{
					cobaltBlob = cobaltTransientDataBlobPartition.GetCobaltBlob(fCreateIfNotExists: true);
					cobaltBlob.RoundtripId = refreshEditing.GenericRoundtripOption.Input.CorrelationId ?? m_roundtripId;
					numEditorsInTable = cobaltBlob.CountClients();
				}
				catch (ErrorException e)
				{
					OnFailedStoreOperation(m_spFile, e);
					continue;
				}
				if (!cobaltBlob.IsEndingSession())
				{
					bool asEditor = refreshEditing.Input.AsEditor;
					cobaltBlob.AddClient(refreshEditing.Input.ClientId, m_spFile, asEditor, refreshEditing.Input.Timeout);
					try
					{
						cobaltTransientDataBlobPartition.WriteCobaltBlob(cobaltBlob);
					}
					catch (ErrorException e2)
					{
						OnFailedStoreOperation(m_spFile, e2);
						continue;
					}
					refreshEditing.SetCompletedSuccessfully();
					numEditorsInTable = cobaltBlob.CountClients();
					return;
				}
			}
			refreshEditing.SetCompletedWithError(new Error(ErrorValue.CoauthRefBlobConcurrencyViolation));
		}
	}

	private void HandleLeaveEditingSession(LeaveEditingSessionRequest leaveEditing, out int numEditorsInTable)
	{
		using (new SPMonitoredScope("Cobalt: LeaveEditingSession", 15000u, new SPSqlQueryCounter()))
		{
			using DisposalEscrow disposalEscrow = new DisposalEscrow();
			int num = 0;
			CobaltTransientDataBlobPartition<EditorsTableBlob> cobaltTransientDataBlobPartition = new CobaltTransientDataBlobPartition<EditorsTableBlob>(m_spFile, disposalEscrow);
			numEditorsInTable = -1;
			while (num < StsCoauthRequestProcessor.c_nRetryBlobLimit)
			{
				num++;
				EditorsTableBlob cobaltBlob;
				try
				{
					cobaltBlob = cobaltTransientDataBlobPartition.GetCobaltBlob(fCreateIfNotExists: true);
					cobaltBlob.RoundtripId = leaveEditing.GenericRoundtripOption.Input.CorrelationId ?? m_roundtripId;
					numEditorsInTable = cobaltBlob.CountClients();
				}
				catch (ErrorException e)
				{
					OnFailedStoreOperation(m_spFile, e);
					continue;
				}
				if (!cobaltBlob.IsEndingSession())
				{
					cobaltBlob.RemoveClient(leaveEditing.Input.ClientId, m_spFile);
					try
					{
						cobaltTransientDataBlobPartition.WriteCobaltBlob(cobaltBlob);
					}
					catch (ErrorException e2)
					{
						OnFailedStoreOperation(m_spFile, e2);
						continue;
					}
					leaveEditing.SetCompletedSuccessfully();
					numEditorsInTable = cobaltBlob.CountClients();
					return;
				}
			}
			leaveEditing.SetCompletedWithError(new Error(ErrorValue.CoauthRefBlobConcurrencyViolation));
		}
	}

	private void HandleUpdateEditorMetadata(UpdateEditorMetadataRequest updateMetadata, out int numEditorsInTable)
	{
		using (new SPMonitoredScope("Cobalt: LeaveEditingSession", 15000u, new SPSqlQueryCounter()))
		{
			using DisposalEscrow disposalEscrow = new DisposalEscrow();
			int num = 0;
			CobaltTransientDataBlobPartition<EditorsTableBlob> cobaltTransientDataBlobPartition = new CobaltTransientDataBlobPartition<EditorsTableBlob>(m_spFile, disposalEscrow);
			numEditorsInTable = -1;
			while (num < StsCoauthRequestProcessor.c_nRetryBlobLimit)
			{
				num++;
				EditorsTableBlob cobaltBlob;
				try
				{
					cobaltBlob = cobaltTransientDataBlobPartition.GetCobaltBlob(fCreateIfNotExists: true);
					cobaltBlob.RoundtripId = updateMetadata.GenericRoundtripOption.Input.CorrelationId ?? m_roundtripId;
					numEditorsInTable = cobaltBlob.CountClients();
				}
				catch (ErrorException e)
				{
					OnFailedStoreOperation(m_spFile, e);
					continue;
				}
				if (!cobaltBlob.IsEndingSession())
				{
					cobaltBlob.AddProperty(updateMetadata.Input.ClientId, m_spFile, updateMetadata.Input.Key, updateMetadata.Input.Value);
					try
					{
						cobaltTransientDataBlobPartition.WriteCobaltBlob(cobaltBlob);
					}
					catch (ErrorException e2)
					{
						OnFailedStoreOperation(m_spFile, e2);
						continue;
					}
					updateMetadata.SetCompletedSuccessfully();
					numEditorsInTable = cobaltBlob.CountClients();
					return;
				}
			}
			updateMetadata.SetCompletedWithError(new Error(ErrorValue.CoauthRefBlobConcurrencyViolation));
		}
	}

	private void HandleRemoveEditorMetadata(RemoveEditorMetadataRequest removeMetadata, out int numEditorsInTable)
	{
		using (new SPMonitoredScope("Cobalt: LeaveEditingSession", 15000u, new SPSqlQueryCounter()))
		{
			using DisposalEscrow disposalEscrow = new DisposalEscrow();
			int num = 0;
			CobaltTransientDataBlobPartition<EditorsTableBlob> cobaltTransientDataBlobPartition = new CobaltTransientDataBlobPartition<EditorsTableBlob>(m_spFile, disposalEscrow);
			numEditorsInTable = -1;
			while (num < StsCoauthRequestProcessor.c_nRetryBlobLimit)
			{
				num++;
				EditorsTableBlob cobaltBlob;
				try
				{
					cobaltBlob = cobaltTransientDataBlobPartition.GetCobaltBlob(fCreateIfNotExists: true);
					cobaltBlob.RoundtripId = removeMetadata.GenericRoundtripOption.Input.CorrelationId ?? m_roundtripId;
					numEditorsInTable = cobaltBlob.CountClients();
				}
				catch (ErrorException e)
				{
					OnFailedStoreOperation(m_spFile, e);
					continue;
				}
				if (!cobaltBlob.IsEndingSession())
				{
					cobaltBlob.ClearProperty(removeMetadata.Input.ClientId, m_spFile, removeMetadata.Input.Key);
					try
					{
						cobaltTransientDataBlobPartition.WriteCobaltBlob(cobaltBlob);
					}
					catch (ErrorException e2)
					{
						OnFailedStoreOperation(m_spFile, e2);
						continue;
					}
					removeMetadata.SetCompletedSuccessfully();
					numEditorsInTable = cobaltBlob.CountClients();
					return;
				}
			}
			removeMetadata.SetCompletedWithError(new Error(ErrorValue.CoauthRefBlobConcurrencyViolation));
		}
	}

	private void HandleEnumerateEditorsTable(EnumerateEditorsRequest enumerateEditorsRequest, out int numEditorsInTable)
	{
		using (new SPMonitoredScope("Cobalt: EnumerateEditorsTable", 15000u, new SPSqlQueryCounter()))
		{
			using DisposalEscrow disposalEscrow = new DisposalEscrow();
			int num = 0;
			CobaltTransientDataBlobPartition<EditorsTableBlob> cobaltTransientDataBlobPartition = new CobaltTransientDataBlobPartition<EditorsTableBlob>(m_spFile, disposalEscrow);
			numEditorsInTable = -1;
			while (num < StsCoauthRequestProcessor.c_nRetryBlobLimit)
			{
				num++;
				EditorsTableBlob cobaltBlob;
				try
				{
					cobaltBlob = cobaltTransientDataBlobPartition.GetCobaltBlob(fCreateIfNotExists: true);
					cobaltBlob.RoundtripId = enumerateEditorsRequest.GenericRoundtripOption.Input.CorrelationId ?? m_roundtripId;
					numEditorsInTable = cobaltBlob.CountClients();
				}
				catch (ErrorException e)
				{
					OnFailedStoreOperation(m_spFile, e);
					continue;
				}
				enumerateEditorsRequest.Output = new EnumerateEditorsRequest.OutputType
				{
					Editors = cobaltBlob.EditorsTableAsDictionary.Values.Where((EditorsTableEntry x) => !x.HasTimedOut()).ToList()
				};
				enumerateEditorsRequest.SetCompletedSuccessfully();
				numEditorsInTable = cobaltBlob.CountClients();
				return;
			}
			enumerateEditorsRequest.SetCompletedWithError(new Error(ErrorValue.CoauthRefBlobConcurrencyViolation));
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
}
