using System;
using System.Collections.Generic;
using System.IO;
using System.Web;
using Microsoft.Office.Web.Common;
using Microsoft.Office.Web.Common.EnvironmentAdapters;

namespace Microsoft.Office.ConversionServices.Local.Environment;

internal sealed class MainStorageAdapter : IMainStorage
{
	internal MainStorageAdapter()
	{
	}

	IAsyncResult IMainStorage.BeginDocumentWrite(BaseDocument doc, Stream inputStream, string expectedLockId, AsyncCallback callback, object state)
	{
		Log.ShipAssertTag(1832021099u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	IAsyncResult IMainStorage.BeginDocumentWrite(BaseDocument doc, Stream inputStream, AsyncCallback callback, object state)
	{
		Log.ShipAssertTag(1832021100u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	public IAsyncResult BeginUncheckedDocumentWrite(BaseDocument doc, Stream inputStream, AsyncCallback callback, object state)
	{
		Log.ShipAssertTag(1832021101u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	IAsyncResult IMainStorage.BeginPutRelativeFile(BaseDocument doc, Stream inputStream, long streamLength, bool createRelativeName, bool requireExactName, bool overwriteExactName, string extension, string suggestedBaseName, AsyncCallback callback, object state)
	{
		Log.ShipAssertTag(1832021102u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	IAsyncResult IMainStorage.BeginReadRange(BaseDocument doc, Stream outputStream, long startOfRange, int bytesToRead, AsyncCallback callback, object state)
	{
		Log.ShipAssertTag(1832021103u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	void IMainStorage.CheckDocumentInfo(BaseDocument baseDocument)
	{
		Log.ShipAssertTag(1832021104u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	public LicenseInfo CheckLicenseStatus(OfficeApplicationId applicationId, HttpContextBase context, BaseDocument baseDoc)
	{
		Log.ShipAssertTag(8758855u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	BaseDocument IMainStorage.CreateBaseDocumentFromContext(HttpContext context)
	{
		Log.ShipAssertTag(1832021106u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	BaseDocument IMainStorage.CreateBaseDocumentFromContextAndRelativeId(HttpContext context, string rawHostDocumentId)
	{
		Log.ShipAssertTag(1832021107u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	BaseDocument IMainStorage.CreateBaseDocumentFromQuerySignature(string querySignature)
	{
		Log.ShipAssertTag(1832021108u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	BaseDocument IMainStorage.CreateBroadcastBaseDocument(HttpContext context, string rawHostDocumentId)
	{
		Log.ShipAssertTag(1832021109u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	void IMainStorage.CreateRestObjectsFromPath(string path, out BaseDocument doc, out string postDocumentPathSuffix)
	{
		Log.ShipAssertTag(1832021110u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	void IMainStorage.DeleteFile(BaseDocument doc)
	{
		Log.ShipAssertTag(1832021111u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	IAsyncResult IMainStorage.BeginExecuteCobaltRequest(BaseDocument doc, Stream inputStream, Stream outputStream, string rootOperation, AsyncCallback callback, object state)
	{
		Log.ShipAssertTag(1835624755u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	void IMainStorage.EndExecuteCobaltRequest(IAsyncResult result)
	{
		Log.ShipAssertTag(1835624756u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	SuppressAccessDeniedRedirectScope IMainStorage.CreateSuppressAccessDeniedRedirectScope()
	{
		return new SuppressAccessDeniedRedirectScope(null);
	}

	BaseDocument IMainStorage.DeserializeBaseDocument(byte[] serializedBaseDoc)
	{
		Log.ShipAssertTag(1832021112u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	public bool IsDocumentUserLicensed(BaseDocument doc, BaseUser user, out DateTime licenseExpirationDateTime)
	{
		Log.ShipAssertTag(7443347u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	DoesRelativeFileExistResult IMainStorage.DoesRelativeFileExist(BaseDocument doc, string extension)
	{
		Log.ShipAssertTag(1832021113u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	void IMainStorage.EndDocumentWrite(IAsyncResult asyncResult)
	{
		Log.ShipAssertTag(1832021114u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	PutRelativeFileResult IMainStorage.EndPutRelativeFile(IAsyncResult asyncResult)
	{
		Log.ShipAssertTag(1832021296u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	ReadRangeResult IMainStorage.EndReadRange(IAsyncResult asyncResult)
	{
		Log.ShipAssertTag(1832021297u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	List<Type> IMainStorage.GetWCFKnownTypes()
	{
		Log.ShipAssertTag(1832021298u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	string IMainStorage.Lock(BaseDocument doc, string newLock)
	{
		Log.ShipAssertTag(1832021299u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	void IMainStorage.PinUser(BaseDocument baseDocument, BaseUser baseUser)
	{
		Log.ShipAssertTag(1832021300u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	void IMainStorage.RefreshLock(BaseDocument doc, string expectedLock)
	{
		Log.ShipAssertTag(1832021301u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	void IMainStorage.Unlock(BaseDocument doc, string expectedLock)
	{
		Log.ShipAssertTag(1832021302u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	void IMainStorage.UnlockAndRelock(BaseDocument doc, string expectedLock, string newLock)
	{
		Log.ShipAssertTag(1832021303u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	public BaseDocument CreateTargetBaseDocumentFromContext(HttpContext context)
	{
		Log.ShipAssertTag(1832021304u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	void IMainStorage.CheckDocumentInfo(BaseDocument doc, string canary)
	{
		Log.ShipAssertTag(1832021305u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	void IMainStorage.ValidateCanary(BaseDocument doc, string canary)
	{
		Log.ShipAssertTag(1832021345u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	string IMainStorage.GetCanary(HttpContext context)
	{
		Log.ShipAssertTag(1832021346u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	public BaseDocument CopyAndReduceCheckedBaseDocumentToMiniChecked(BaseDocument baseDoc)
	{
		Log.ShipAssertTag(5022293u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}
}
