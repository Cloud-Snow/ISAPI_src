using System;
using Microsoft.Ceres.External.ContentApi;

namespace Microsoft.Office.Server.Search.DocumentPreview;

internal interface IDocumentFeeder : IDisposable
{
	event EventHandler<Microsoft.Office.Server.Search.DocumentPreview.DocumentFeederEventArgs> DocumentCompleted;

	event EventHandler<Microsoft.Office.Server.Search.DocumentPreview.DocumentFeederEventArgs> DocumentFailed;

	void SubmitDocument(Document document);
}
