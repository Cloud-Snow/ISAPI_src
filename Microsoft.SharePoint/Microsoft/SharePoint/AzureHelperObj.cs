using System;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Web;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.WindowsAzure.Storage;
using Microsoft.WindowsAzure.Storage.Blob;

namespace Microsoft.SharePoint;

internal sealed class AzureHelperObj
{
	internal static class IngestionTaskWriter
	{
		internal static void LogJobQueuedForIngestion(IngestionTaskKey taskKey, SPSite site, string azureContainerManifestUri, string azureContainerSourceUri)
		{
			try
			{
				IngestionTaskSession ingestionTaskSession = new IngestionTaskSession(taskKey.TenantName, taskKey.IngestionTableAccountName, taskKey.IngestionTableAccountKey, taskKey.JobId);
				IngestionTask ingestionTask = ingestionTaskSession.Read(taskKey.JobId, taskKey.TaskId);
				ingestionTask.PercentageComplete = 0.0;
				ingestionTask.Status = IngestionTaskStatus.Queued;
				ingestionTask.SPSiteUrl = site.Url;
				ingestionTask.SPFileContainer = azureContainerSourceUri;
				ingestionTask.SPManifestContainer = azureContainerManifestUri;
				ingestionTaskSession.Save(ingestionTask);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7745600u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Ingestion queue message failed with message {0}", ex.Message);
			}
		}

		internal static void LogJobStart(IngestionTaskKey taskKey, string siteId, string webId, string dbId)
		{
			try
			{
				IngestionTaskSession ingestionTaskSession = new IngestionTaskSession(taskKey.TenantName, taskKey.IngestionTableAccountName, taskKey.IngestionTableAccountKey, taskKey.JobId);
				IngestionTask ingestionTask = ingestionTaskSession.Read(taskKey.JobId, taskKey.TaskId);
				ingestionTask.Status = IngestionTaskStatus.InProgress;
				ingestionTaskSession.Save(ingestionTask);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7745601u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Ingestion start message failed with message {0}", ex.Message);
			}
		}

		internal static void LogJobProgress(IngestionTaskKey taskKey, long filesCreated, long bytesProcessed, int objectsProcessed, uint totalErrors, uint totalWarnings, string lastObjectId)
		{
			try
			{
				IngestionTaskSession ingestionTaskSession = new IngestionTaskSession(taskKey.TenantName, taskKey.IngestionTableAccountName, taskKey.IngestionTableAccountKey, taskKey.JobId);
				IngestionTask ingestionTask = ingestionTaskSession.Read(taskKey.JobId, taskKey.TaskId);
				ingestionTask.Status = IngestionTaskStatus.InProgress;
				ingestionTask.IngestedItemCount = filesCreated;
				ingestionTask.IngestedItemSize = bytesProcessed;
				ingestionTaskSession.Save(ingestionTask);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7745602u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Ingestion progress message failed with message {0}", ex.Message);
			}
		}

		internal static void LogJobEnd(IngestionTaskKey taskKey, long filesCreated, long bytesProcessed, int objectsProcessed, uint totalErrors, uint totalWarnings, string errorLogFileLocation)
		{
			try
			{
				IngestionTaskSession ingestionTaskSession = new IngestionTaskSession(taskKey.TenantName, taskKey.IngestionTableAccountName, taskKey.IngestionTableAccountKey, taskKey.JobId);
				IngestionTask ingestionTask = ingestionTaskSession.Read(taskKey.JobId, taskKey.TaskId);
				ingestionTask.CompletedTime = DateTime.UtcNow;
				ingestionTask.Status = IngestionTaskStatus.Completed;
				if (totalErrors != 0)
				{
					ingestionTask.Status = IngestionTaskStatus.CompletedWithErrors;
				}
				ingestionTask.IngestedItemCount = filesCreated;
				ingestionTask.IngestedItemSize = bytesProcessed;
				ingestionTask.TotalItemCount = filesCreated;
				ingestionTask.TotalItemSize = bytesProcessed;
				ingestionTask.PercentageComplete = 1.0;
				ingestionTask.ErrorDetailsBlobUri = errorLogFileLocation;
				ingestionTaskSession.Save(ingestionTask);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7745603u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Ingestion end message failed with message {0}", ex.Message);
			}
		}
	}

	private const int SAS_EXPIRY_BUFFER_HOURS = 24;

	private static readonly string[] ISO8601Formats = new string[18]
	{
		"yyyyMMddTHHmmsszzz", "yyyyMMddTHHmmsszz", "yyyyMMddTHHmmssZ", "yyyy-MM-ddTHH:mm:sszzz", "yyyy-MM-ddTHH:mm:sszz", "yyyy-MM-ddTHH:mm:ssZ", "yyyyMMddTHHmmzzz", "yyyyMMddTHHmmzz", "yyyyMMddTHHmmZ", "yyyy-MM-ddTHH:mmzzz",
		"yyyy-MM-ddTHH:mmzz", "yyyy-MM-ddTHH:mmZ", "yyyyMMddTHHzzz", "yyyyMMddTHHzz", "yyyyMMddTHHZ", "yyyy-MM-ddTHHzzz", "yyyy-MM-ddTHHzz", "yyyy-MM-ddTHHZ"
	};

	internal void DownloadToStream(string container, string file, Stream stm, out string contentMD5)
	{
		//IL_0006: Unknown result type (might be due to invalid IL or missing references)
		//IL_000c: Expected O, but got Unknown
		CloudBlobContainer val = new CloudBlobContainer(new Uri(container));
		CloudBlockBlob blockBlobReference = val.GetBlockBlobReference(file);
		blockBlobReference.DownloadToStream(stm, (AccessCondition)null, (BlobRequestOptions)null, (OperationContext)null);
		contentMD5 = blockBlobReference.Properties.ContentMD5;
		stm.Seek(0L, SeekOrigin.Begin);
	}

	internal void DownloadToStreamRequireSnapshot(string container, string file, Stream stm, out DateTimeOffset? dateTimeOffset, out string contentMD5)
	{
		dateTimeOffset = null;
		contentMD5 = "nyi";
		DownloadToStream(container, file, stm, out contentMD5);
	}

	internal void UploadFromStream(string container, Stream stm, string file)
	{
		//IL_0006: Unknown result type (might be due to invalid IL or missing references)
		//IL_000c: Expected O, but got Unknown
		CloudBlobContainer val = new CloudBlobContainer(new Uri(container));
		CloudBlockBlob blockBlobReference = val.GetBlockBlobReference(file);
		blockBlobReference.UploadFromStream(stm, (AccessCondition)null, (BlobRequestOptions)null, (OperationContext)null);
	}

	internal static void VerifyAzureContainer(string containerSas, AzureContainerPermission expectedPermission)
	{
		if (string.IsNullOrEmpty(containerSas))
		{
			throw new ArgumentNullException("containerSas");
		}
		Uri sasUri = new Uri(containerSas);
		VerifySas(sasUri, expectedPermission);
	}

	internal static void VerifyAzureQueue(string queueSas, AzureContainerPermission expectedPermission)
	{
		if (string.IsNullOrEmpty(queueSas))
		{
			throw new ArgumentNullException("queueSas");
		}
		Uri sasUri = new Uri(queueSas);
		VerifySas(sasUri, expectedPermission, requireExactMatchOnPermission: false);
	}

	private static void VerifySas(Uri sasUri, AzureContainerPermission expectedPermission, bool requireExactMatchOnPermission = true)
	{
		if (sasUri.Query.Length <= 1)
		{
			throw new InvalidOperationException(SPResource.GetString("AzureSasNoQueryString", sasUri));
		}
		NameValueCollection queryStringPairs = HttpUtility.ParseQueryString(sasUri.Query.Substring(1));
		AzureContainerPermission sasPermissionFromUri = GetSasPermissionFromUri(queryStringPairs);
		if ((requireExactMatchOnPermission && sasPermissionFromUri != expectedPermission) || (!requireExactMatchOnPermission && !sasPermissionFromUri.HasFlag(expectedPermission)))
		{
			throw new InvalidOperationException(SPResource.GetString("AzureSasInvalidPermission", sasUri));
		}
		if (GetSasExpiryTimeFromUri(queryStringPairs).CompareTo(DateTime.UtcNow.AddHours(24.0)) < 0)
		{
			throw new InvalidOperationException(SPResource.GetString("AzureSasExpired", 24, sasUri));
		}
	}

	private static AzureContainerPermission GetSasPermissionFromUri(NameValueCollection queryStringPairs)
	{
		AzureContainerPermission azureContainerPermission = (AzureContainerPermission)0;
		string text = queryStringPairs["sp"];
		if (string.IsNullOrEmpty(text))
		{
			throw new InvalidOperationException(SPResource.GetString("AzureSasNoSp", "sp"));
		}
		string text2 = text.ToLowerInvariant();
		for (int i = 0; i < text2.Length; i++)
		{
			azureContainerPermission = text2[i] switch
			{
				'l' => azureContainerPermission | AzureContainerPermission.List, 
				'r' => azureContainerPermission | AzureContainerPermission.Read, 
				'w' => azureContainerPermission | AzureContainerPermission.Write, 
				'a' => azureContainerPermission | AzureContainerPermission.Add, 
				'u' => azureContainerPermission | AzureContainerPermission.Update, 
				'p' => azureContainerPermission | AzureContainerPermission.ProcessMessage, 
				_ => throw new InvalidOperationException(SPResource.GetString("AzureSasInvalidPermission", text)), 
			};
		}
		return azureContainerPermission;
	}

	private static DateTime GetSasExpiryTimeFromUri(NameValueCollection queryStringPairs)
	{
		string text = queryStringPairs["se"];
		if (string.IsNullOrEmpty(text))
		{
			throw new InvalidOperationException(SPResource.GetString("AzureSasNoSe", "se"));
		}
		return DateTime.ParseExact(text, ISO8601Formats, CultureInfo.InvariantCulture, DateTimeStyles.None);
	}
}
