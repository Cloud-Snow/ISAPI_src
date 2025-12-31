using System;
using System.Collections.Generic;
using System.IO;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

[ClientCallableType(Name = "MoveCopyUtil", ServerTypeId = "{C668C5CA-BBDD-435F-8008-502F3180CF20}")]
internal static class SPMoveCopyUtil
{
	private static TimeSpan LockTimeOut = TimeSpan.FromMinutes(5.0);

	private static void CheckUrls(string srcUrl, string destUrl)
	{
		if (string.IsNullOrEmpty(srcUrl))
		{
			ULS.SendTraceTag(6133460u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPMoveCopyUtil - srcUrl is null or empty");
			throw new ArgumentNullException("srcUrl", SPResource.GetString("SPMoveCopyUtilBlankSource"));
		}
		if (string.IsNullOrEmpty(destUrl))
		{
			ULS.SendTraceTag(6133461u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPMoveCopyUtil - destUrl is null or empty");
			throw new ArgumentNullException("destUrl", SPResource.GetString("SPMoveCopyUtilBlankDestination"));
		}
		if (string.Equals(srcUrl, destUrl, StringComparison.OrdinalIgnoreCase))
		{
			ULS.SendTraceTag(6133462u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPMoveCopyUtil - srcUrl {0} is the same as destUrl {1}", srcUrl, destUrl);
			throw new SPException(SPResource.GetString("SPMoveCopyUtilDestinationAlreadyExists"), -2130575257);
		}
	}

	private static void InitSourceAndDestinationFiles(string srcUrl, string destUrl, out SPSite srcSite, out SPSite destSite, out SPWeb srcWeb, out SPWeb destWeb, out SPFile srcFile, out SPFile destFile)
	{
		if (OpenSourceAndDestinationSites(out srcSite, srcUrl, out destSite, destUrl))
		{
			srcWeb = new SPWeb(srcSite, srcUrl);
			destWeb = null;
			srcFile = srcWeb.GetFile(srcUrl);
			destFile = srcWeb.GetFile(destUrl);
		}
		else
		{
			srcWeb = new SPWeb(srcSite, srcUrl);
			destWeb = new SPWeb(destSite, destUrl);
			srcFile = srcWeb.GetFile(srcUrl);
			destFile = destWeb.GetFile(destUrl);
		}
		if (!srcFile.Exists)
		{
			ULS.SendTraceTag(6133463u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPMoveCopyUtil - srcUrl does not represent an existing file");
			throw new FileNotFoundException(SPResource.GetString("SPMoveCopyUtilSourceDoesNotExist"));
		}
		if (destFile.Exists)
		{
			ULS.SendTraceTag(6133464u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPMoveCopyUtil - destUrl represents a file that already exists");
			throw new SPException(SPResource.GetString("SPMoveCopyUtilDestinationAlreadyExists"), -2130575257);
		}
	}

	private static void InitSourceAndDestinationFolders(string srcUrl, string destUrl, out SPSite srcSite, out SPSite destSite, out SPWeb srcWeb, out SPWeb destWeb, out SPFolder srcFolder, out SPFolder destFolder)
	{
		if (OpenSourceAndDestinationSites(out srcSite, srcUrl, out destSite, destUrl))
		{
			srcWeb = new SPWeb(srcSite, srcUrl);
			destWeb = null;
			srcFolder = srcWeb.GetFolder(srcUrl);
			destFolder = srcWeb.GetFolder(destUrl);
		}
		else
		{
			srcWeb = new SPWeb(srcSite, srcUrl);
			destWeb = new SPWeb(destSite, destUrl);
			srcFolder = srcWeb.GetFolder(srcUrl);
			destFolder = destWeb.GetFolder(destUrl);
		}
		if (!srcFolder.Exists)
		{
			ULS.SendTraceTag(6133465u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPMoveCopyUtil - srcUrl does not represent an existing folder");
			throw new FileNotFoundException(SPResource.GetString("SPMoveCopyUtilSourceDoesNotExist"));
		}
		if (destFolder.Exists)
		{
			ULS.SendTraceTag(6133466u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPMoveCopyUtil - destUrl represents a folder that already exists");
			throw new SPException(SPResource.GetString("SPMoveCopyUtilDestinationAlreadyExists"), -2130575257);
		}
	}

	internal static void CheckFoldersForLocks(SPFolder srcFolder, Dictionary<Guid, string> fileIDToLockID)
	{
		foreach (SPFile file in srcFolder.Files)
		{
			if (file.LockType != SPFile.SPLockType.None)
			{
				ULS.SendTraceTag(6133468u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPMoveCopyUtil - srcFile is Locked");
				throw SPFileLockException.MakeGenericException(file, (file.LockType != SPFile.SPLockType.Exclusive) ? SPFileLockExceptionType.SharedLockExists : SPFileLockExceptionType.ExclusiveLockExists);
			}
			string text = Guid.NewGuid().ToString();
			file.Lock(SPFile.SPLockType.Exclusive, text, LockTimeOut);
			fileIDToLockID.Add(file.UniqueId, text);
		}
		foreach (SPFolder subFolder in srcFolder.SubFolders)
		{
			CheckFoldersForLocks(subFolder, fileIDToLockID);
		}
	}

	internal static void UnlockFoldersAndFiles(SPWeb web, Dictionary<Guid, string> fileIDToLockID)
	{
		foreach (KeyValuePair<Guid, string> item in fileIDToLockID)
		{
			SPFile sPFile = new SPFile(web, item.Key);
			try
			{
				sPFile.ReleaseLock(item.Value);
			}
			catch (Exception)
			{
				ULS.SendTraceTag(6133469u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPMoveCopyUtil - Attempted to unlock an already unlocked file");
			}
		}
	}

	internal static void CopyFolderHelper(SPFolder srcFolder, SPWeb destWeb, string destFolderUrl)
	{
		SPFolder folder = destWeb.GetFolder(destFolderUrl);
		folder.ParentFolder.SubFolders.Add(destFolderUrl);
		foreach (SPFile file in srcFolder.Files)
		{
			SPCopy.CopyIntoItem(file.Item, SPUrlUtility.CombineUrl(destFolderUrl, file.Name));
		}
		foreach (SPFolder subFolder in srcFolder.SubFolders)
		{
			CopyFolderHelper(subFolder, destWeb, SPUrlUtility.CombineUrl(destFolderUrl, subFolder.Name));
		}
	}

	internal static bool OpenSourceAndDestinationSites(out SPSite srcSite, string srcUrl, out SPSite destSite, string destUrl)
	{
		try
		{
			srcSite = new SPSite(srcUrl);
		}
		catch (ArgumentOutOfRangeException)
		{
			ULS.SendTraceTag(6133470u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPMoveCopyUtil - srcUrl does not represent a Site");
			throw;
		}
		catch (FileNotFoundException)
		{
			ULS.SendTraceTag(6133471u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPMoveCopyUtil - srcUrl does not represent a Site");
			throw;
		}
		try
		{
			destSite = new SPSite(destUrl);
		}
		catch (ArgumentOutOfRangeException)
		{
			ULS.SendTraceTag(6133472u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPMoveCopyUtil - destUrl does not represent a Site");
			throw;
		}
		catch (FileNotFoundException)
		{
			ULS.SendTraceTag(6133473u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPMoveCopyUtil - destUrl does not represent a Site");
			throw;
		}
		return srcSite.ID == destSite.ID;
	}

	[ClientCallableExceptionConstraint(FixedId = "1", ErrorType = typeof(ArgumentNullException), Condition = "1) srcUrl must not be null or empty.2) destUrl must not be null or empty.")]
	[ClientCallableExceptionConstraint(FixedId = "2", ErrorType = typeof(InvalidOperationException), Condition = "srcUrl and destUrl must not be the same.")]
	[ClientCallableExceptionConstraint(FixedId = "3", ErrorType = typeof(FileNotFoundException), Condition = "The file at the srcUrl must exist.")]
	[ClientCallableExceptionConstraint(FixedId = "4", ErrorType = typeof(IOException), Condition = "The file at the destUrl must not exist.")]
	[ClientCallableExceptionConstraint(FixedId = "5", ErrorType = typeof(SPFileCheckOutException), Condition = "The srcFile can not be checked out.")]
	[ClientCallableExceptionConstraint(FixedId = "6", ErrorType = typeof(SPFileLockException), Condition = "The srcFile can not be locked.")]
	[ClientCallableExceptionConstraint(FixedId = "7", ErrorType = typeof(ArgumentOutOfRangeException), Condition = "The srcUrl is not contained in a site.")]
	[ClientCallable]
	internal static void MoveFile([ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.AbsoluteUrl)] string srcUrl, [ClientCallableConstraint(FixedId = "3", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "4", Type = ClientCallableConstraintType.AbsoluteUrl)] string destUrl)
	{
		MoveCopyFileInternal(srcUrl, destUrl, isCopy: false);
	}

	[ClientCallableExceptionConstraint(FixedId = "1", ErrorType = typeof(ArgumentNullException), Condition = "1) srcUrl must not be null or empty.2) destUrl must not be null or empty.")]
	[ClientCallableExceptionConstraint(FixedId = "2", ErrorType = typeof(InvalidOperationException), Condition = "srcUrl and destUrl must not be the same.")]
	[ClientCallableExceptionConstraint(FixedId = "3", ErrorType = typeof(FileNotFoundException), Condition = "The file at the srcUrl must exist.")]
	[ClientCallableExceptionConstraint(FixedId = "4", ErrorType = typeof(IOException), Condition = "The file at the destUrl must not exist.")]
	[ClientCallableExceptionConstraint(FixedId = "5", ErrorType = typeof(SPFileCheckOutException), Condition = "The srcFile can not be checked out.")]
	[ClientCallableExceptionConstraint(FixedId = "6", ErrorType = typeof(SPFileLockException), Condition = "The srcFile can not be locked.")]
	[ClientCallableExceptionConstraint(FixedId = "7", ErrorType = typeof(ArgumentOutOfRangeException), Condition = "The srcUrl is not contained in a site.")]
	[ClientCallable]
	internal static void CopyFile([ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.AbsoluteUrl)] string srcUrl, [ClientCallableConstraint(FixedId = "3", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "4", Type = ClientCallableConstraintType.AbsoluteUrl)] string destUrl)
	{
		MoveCopyFileInternal(srcUrl, destUrl, isCopy: true);
	}

	[ClientCallableExceptionConstraint(FixedId = "1", ErrorType = typeof(ArgumentNullException), Condition = "1) srcUrl must not be null or empty.2) destUrl must not be null or empty.")]
	[ClientCallableExceptionConstraint(FixedId = "2", ErrorType = typeof(InvalidOperationException), Condition = "srcUrl and destUrl must not be the same.")]
	[ClientCallableExceptionConstraint(FixedId = "3", ErrorType = typeof(FileNotFoundException), Condition = "The file at the srcUrl must exist.")]
	[ClientCallableExceptionConstraint(FixedId = "4", ErrorType = typeof(IOException), Condition = "The file at the destUrl must not exist.")]
	[ClientCallableExceptionConstraint(FixedId = "5", ErrorType = typeof(SPFileCheckOutException), Condition = "The srcFile can not be checked out.")]
	[ClientCallableExceptionConstraint(FixedId = "6", ErrorType = typeof(SPFileLockException), Condition = "The srcFile can not be locked.")]
	[ClientCallableExceptionConstraint(FixedId = "7", ErrorType = typeof(ArgumentOutOfRangeException), Condition = "The srcUrl is not contained in a site.")]
	[ClientCallable]
	internal static void MoveFolder([ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.AbsoluteUrl)] string srcUrl, [ClientCallableConstraint(FixedId = "3", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "4", Type = ClientCallableConstraintType.AbsoluteUrl)] string destUrl)
	{
		MoveCopyFolderInternal(srcUrl, destUrl, isCopy: false);
	}

	[ClientCallableExceptionConstraint(FixedId = "1", ErrorType = typeof(ArgumentNullException), Condition = "1) srcUrl must not be null or empty.2) destUrl must not be null or empty.")]
	[ClientCallableExceptionConstraint(FixedId = "2", ErrorType = typeof(InvalidOperationException), Condition = "srcUrl and destUrl must not be the same.")]
	[ClientCallableExceptionConstraint(FixedId = "3", ErrorType = typeof(FileNotFoundException), Condition = "The file at the srcUrl must exist.")]
	[ClientCallableExceptionConstraint(FixedId = "4", ErrorType = typeof(IOException), Condition = "The file at the destUrl must not exist.")]
	[ClientCallableExceptionConstraint(FixedId = "5", ErrorType = typeof(SPFileCheckOutException), Condition = "The srcFile can not be checked out.")]
	[ClientCallableExceptionConstraint(FixedId = "6", ErrorType = typeof(SPFileLockException), Condition = "The srcFile can not be locked.")]
	[ClientCallableExceptionConstraint(FixedId = "7", ErrorType = typeof(ArgumentOutOfRangeException), Condition = "The srcUrl is not contained in a site.")]
	[ClientCallable]
	internal static void CopyFolder([ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.AbsoluteUrl)] string srcUrl, [ClientCallableConstraint(FixedId = "3", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "4", Type = ClientCallableConstraintType.AbsoluteUrl)] string destUrl)
	{
		MoveCopyFolderInternal(srcUrl, destUrl, isCopy: true);
	}

	private static void MoveCopyFileInternal(string srcUrl, string destUrl, bool isCopy)
	{
		SPSite srcSite = null;
		SPSite destSite = null;
		SPWeb srcWeb = null;
		SPWeb destWeb = null;
		SPFile srcFile = null;
		SPFile destFile = null;
		bool flag = false;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPMoveCopyUtil.MoveCopyFileInternal", TaggingUtilities.ReserveTag(6133474u), TaggingUtilities.ReserveTag(6133475u), TaggingUtilities.ReserveTag(6133504u));
		try
		{
			CheckUrls(srcUrl, destUrl);
			InitSourceAndDestinationFiles(srcUrl, destUrl, out srcSite, out destSite, out srcWeb, out destWeb, out srcFile, out destFile);
			flag = srcSite.ID == destSite.ID;
			if (!isCopy && srcFile.LockType != SPFile.SPLockType.None)
			{
				ULS.SendTraceTag(6133506u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPMoveCopyUtil - srcFile is Locked");
				throw SPFileLockException.MakeGenericException(srcFile, (srcFile.LockType != SPFile.SPLockType.Exclusive) ? SPFileLockExceptionType.SharedLockExists : SPFileLockExceptionType.ExclusiveLockExists);
			}
			SPFile sPFile = null;
			if (flag)
			{
				if (isCopy)
				{
					srcFile.CopyTo(destUrl);
				}
				else
				{
					srcFile.MoveTo(destUrl);
				}
				sPFile = srcWeb.GetFile(destUrl);
			}
			else
			{
				SPCopy.CopyIntoItem(srcUrl, destUrl);
				if (!isCopy)
				{
					srcFile.Delete();
				}
				sPFile = srcWeb.GetFile(destUrl);
			}
			if (sPFile != null && sPFile.Item != null)
			{
				sPFile.Item.ResetRoleInheritance();
			}
			sPReliabilityMonitor.Success();
		}
		catch (ArgumentNullException ex)
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6133507u), ex);
			throw;
		}
		catch (InvalidOperationException ex2)
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6133508u), ex2);
			throw;
		}
		catch (FileNotFoundException ex3)
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6133509u), ex3);
			throw;
		}
		catch (ArgumentOutOfRangeException ex4)
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6133511u), ex4);
			throw;
		}
		catch (SPFileCheckOutException ex5)
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6133512u), ex5);
			throw;
		}
		catch (SPFileLockException ex6)
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6133513u), ex6);
			throw;
		}
		catch (SPException ex7)
		{
			int errorCode = ex7.ErrorCode;
			if (errorCode == -2130575257)
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6899293u), ex7);
			}
			else
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6133510u), ex7);
			}
			throw;
		}
		catch (Exception ex8)
		{
			ULS.SendTraceTag(6133514u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPMoveCopyUtil - Unexpected Failure");
			sPReliabilityMonitor.UnexpectedFailure(ex8);
			throw;
		}
		finally
		{
			SPCopy.CleanupSiteAndWeb(srcSite, srcWeb);
			SPCopy.CleanupSiteAndWeb(destSite, destWeb);
		}
	}

	internal static void MoveCopyFolderInternal(string srcUrl, string destUrl, bool isCopy)
	{
		SPSite srcSite = null;
		SPSite destSite = null;
		SPWeb srcWeb = null;
		SPWeb destWeb = null;
		SPFolder srcFolder = null;
		SPFolder destFolder = null;
		bool flag = false;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPMoveCopyUtil.MoveCopyFolderInternal", TaggingUtilities.ReserveTag(6133515u), TaggingUtilities.ReserveTag(6133516u), TaggingUtilities.ReserveTag(6133517u));
		try
		{
			CheckUrls(srcUrl, destUrl);
			InitSourceAndDestinationFolders(srcUrl, destUrl, out srcSite, out destSite, out srcWeb, out destWeb, out srcFolder, out destFolder);
			if (srcSite.ID == destSite.ID)
			{
				if (isCopy)
				{
					srcFolder.CopyTo(destUrl);
				}
				else
				{
					Dictionary<Guid, string> fileIDToLockID = new Dictionary<Guid, string>();
					try
					{
						CheckFoldersForLocks(srcFolder, fileIDToLockID);
						srcFolder.MoveTo(destUrl);
					}
					finally
					{
						UnlockFoldersAndFiles(srcWeb, fileIDToLockID);
					}
				}
			}
			else if (isCopy)
			{
				CopyFolderHelper(srcFolder, destWeb, SPUrlUtility.CombineUrl(destWeb.Url, destFolder.Url));
			}
			else
			{
				Dictionary<Guid, string> fileIDToLockID2 = new Dictionary<Guid, string>();
				try
				{
					CheckFoldersForLocks(srcFolder, fileIDToLockID2);
					CopyFolderHelper(srcFolder, destWeb, SPUrlUtility.CombineUrl(destWeb.Url, destFolder.Url));
					srcFolder.Delete();
				}
				catch (Exception)
				{
					UnlockFoldersAndFiles(srcWeb, fileIDToLockID2);
					throw;
				}
			}
			sPReliabilityMonitor.Success();
		}
		catch (ArgumentNullException ex2)
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6133518u), ex2);
			throw;
		}
		catch (InvalidOperationException ex3)
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6133519u), ex3);
			throw;
		}
		catch (FileNotFoundException ex4)
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6133520u), ex4);
			throw;
		}
		catch (IOException ex5)
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6133521u), ex5);
			throw;
		}
		catch (ArgumentOutOfRangeException ex6)
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6133522u), ex6);
			throw;
		}
		catch (SPFileCheckOutException ex7)
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6133523u), ex7);
			throw;
		}
		catch (SPFileLockException ex8)
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6133524u), ex8);
			throw;
		}
		catch (SPException ex9)
		{
			int errorCode = ex9.ErrorCode;
			if (errorCode == -2130575257)
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6899294u), ex9);
			}
			else
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6899295u), ex9);
			}
			throw;
		}
		catch (Exception ex10)
		{
			ULS.SendTraceTag(6133525u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPMoveCopyUtil - Unexpected Failure");
			sPReliabilityMonitor.UnexpectedFailure(ex10);
			throw;
		}
		finally
		{
			SPCopy.CleanupSiteAndWeb(srcSite, srcWeb);
			SPCopy.CleanupSiteAndWeb(destSite, destWeb);
		}
	}
}
