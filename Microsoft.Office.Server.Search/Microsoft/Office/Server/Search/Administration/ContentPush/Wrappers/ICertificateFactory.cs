using System;
using System.Security;

namespace Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers;

internal interface ICertificateFactory
{
	Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper Import(byte[] certificate, SecureString certificatePassword);

	Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper IssueSelfSigned(Guid tenant, string farmLabel);
}
