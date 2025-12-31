using System;
using System.Collections.Generic;
using System.IO;
using Microsoft.SharePoint.Search.Extended.Administration.Common;

namespace Microsoft.SharePoint.Search.Extended.Administration.ResourceStorage;

internal class ResourceStoreImpl : ResourceStore
{
	internal const int ERROR_CODE_BASE = 1100;

	private readonly IResourceStoreOperations _resourceStoreOperations;

	public ResourceStoreImpl(ResourceStoreConnectionInfo connectionInfo)
		: this(new HttpClient(connectionInfo, connectionInfo.Credentials, HttpClient.ProtocolAbbriviations.http))
	{
	}

	public ResourceStoreImpl(IResourceStoreOperations resourceStoreOperations)
	{
		_resourceStoreOperations = resourceStoreOperations;
	}

	public void Upload(string path, Stream resource)
	{
		Execute(delegate
		{
			_resourceStoreOperations.Upload(validatePath(path, isDir: false), resource);
		}, ErrorCodeRes.ResourceUploadError);
	}

	public Stream Download(string path)
	{
		return Execute(() => _resourceStoreOperations.Download(validatePath(path, isDir: false)), ErrorCodeRes.ResourceDownloadError);
	}

	public void Delete(string path)
	{
		Execute(delegate
		{
			_resourceStoreOperations.Delete(validatePath(path, isDir: false));
		}, ErrorCodeRes.ResourceDeleteError);
	}

	public DateTime GetTimeStamp(string path)
	{
		return Execute(() => _resourceStoreOperations.GetTimeStamp(validatePath(path, isDir: false)), ErrorCodeRes.ResourceGetTimestampError);
	}

	public bool Exists(string path)
	{
		return Execute(() => _resourceStoreOperations.Exists(validatePath(path, isDir: false)), ErrorCodeRes.ResourceCheckExistenceError);
	}

	public IList<ResourceInfo> ListResources(string path)
	{
		return Execute(() => _resourceStoreOperations.ListResources(validatePath(path, isDir: true)), ErrorCodeRes.ResourceListError);
	}

	private string validatePath(string path, bool isDir)
	{
		path = path.Replace('\\', '/');
		if (path.ToUpper().StartsWith("RS://"))
		{
			path = path.Substring(5);
		}
		if (path.ToUpper().StartsWith("/"))
		{
			path = path.Substring(1);
		}
		if (!isDir && path.EndsWith("/"))
		{
			throw new AdminException(ErrorCodeRes.ResourceInvalidPathError, path);
		}
		return path;
	}

	public T Execute<T>(Func<T> target, string errorCode)
	{
		try
		{
			return target();
		}
		catch (Exception ex)
		{
			if (ex is AdminException)
			{
				throw ex;
			}
			throw new AdminException(errorCode, ex);
		}
	}

	public void Execute(Action target, string errorCode)
	{
		try
		{
			target();
		}
		catch (Exception ex)
		{
			if (ex is AdminException)
			{
				throw ex;
			}
			throw new AdminException(errorCode, ex);
		}
	}
}
