using System;
using System.Collections.Concurrent;
using System.IO;

namespace AbsBlobStore;

internal class AbsBlobInfo
{
	public string AbsId => null;

	public MemoryStream AbsInfoStream
	{
		get
		{
			ThrowIfOperationFailed();
			return null;
		}
	}

	public byte[] AbsInfoBytes => null;

	public Stream Data { get; private set; }

	public DateTime TimeStamp { get; private set; }

	public string Etag => null;

	public BlobOperationResult Result { get; internal set; }

	public ConcurrentBag<Tuple<string, string>> UriBag
	{
		get
		{
			ThrowIfOperationFailed();
			return new ConcurrentBag<Tuple<string, string>>();
		}
	}

	private AbsBlobInfo()
	{
	}

	public static AbsBlobInfo ForGet(string absId, Stream absInfoStream, Stream data)
	{
		throw new NotImplementedException("Not Implemented in this version");
	}

	public static AbsBlobInfo ForWrite(Stream data)
	{
		throw new NotImplementedException("Not Implemented in this version");
	}

	public static AbsBlobInfo ForDelete(string absId, Stream absInfoStream, DateTime timeStamp)
	{
		throw new NotImplementedException("Not Implemented in this version");
	}

	private void ThrowIfOperationFailed()
	{
		if (Result.ErrorCode == ErrorCodes.Nil)
		{
			return;
		}
		throw new NotImplementedException("Not Implemented in this version");
	}
}
