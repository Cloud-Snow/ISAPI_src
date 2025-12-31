using System;
using System.IO;
using Cobalt;

namespace Microsoft.SharePoint.Utilities;

internal class StsFileOperationRequestProcessor : RequestProcessor
{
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

	public override bool HandlesRequest(Request request)
	{
		return request.RequestCategory == RequestCategory.FileOperation;
	}

	protected override void OnExecuteRequest(Request request)
	{
		if (m_spFile == null)
		{
			request.SetCompletedWithError(new Error(ErrorValue.RequestFailedForUnknownReason));
			return;
		}
		try
		{
			if (request is RenameRequest request2)
			{
				HandleRename(request2, m_spFile);
			}
			else
			{
				request.SetCompletedWithError(new Error(ErrorValue.RequestNotSupported));
			}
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
	}

	private static void HandleRename(RenameRequest request, SPFile spFile)
	{
		request.Output = new RenameRequest.OutputType();
		Guid result = Guid.Empty;
		if (request.Input.ExclusiveLockId.HasValue && !Guid.TryParse(request.Input.ExclusiveLockId.Value.ToString(), out result))
		{
			request.SetCompletedWithError(new Error(ErrorValue.InvalidArgument));
			return;
		}
		if (spFile.LockType == SPFile.SPLockType.Exclusive)
		{
			if (Guid.Parse(spFile.LockId) != result)
			{
				request.SetCompletedWithError(new Error(ErrorValue.FileAlreadyLockedOnServer));
				return;
			}
		}
		else if (result != Guid.Empty)
		{
			request.SetCompletedWithError(new Error(ErrorValue.FileUnauthorizedAccess));
			return;
		}
		if (!IsValidName(request.Input.NewFileName))
		{
			request.SetCompletedWithError(new Error(ErrorValue.InvalidArgument));
			return;
		}
		string newUrl = spFile.ParentFolder.Url + "/" + request.Input.NewFileName;
		spFile.MoveTo(newUrl);
		request.SetCompletedSuccessfully();
	}

	private static bool IsValidName(string name)
	{
		return name.IndexOfAny(Path.GetInvalidFileNameChars()) == -1;
	}
}
