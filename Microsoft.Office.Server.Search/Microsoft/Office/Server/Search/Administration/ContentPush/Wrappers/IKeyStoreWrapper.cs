using System.Security.Cryptography.X509Certificates;

namespace Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers;

internal interface IKeyStoreWrapper
{
	Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateCollectionWrapper Certificates { get; }

	void Open(OpenFlags flags);

	void Close();

	void Add(Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper cert);

	void Remove(Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper cert);
}
