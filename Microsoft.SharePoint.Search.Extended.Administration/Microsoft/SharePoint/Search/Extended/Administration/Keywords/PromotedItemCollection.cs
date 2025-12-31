using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface PromotedItemCollection : ICollection<PromotedItem>, IEnumerable<PromotedItem>, IEnumerable
{
	PromotedLocation AddPromotedLocation(Uri uri);

	PromotedDocument AddPromotedDocument(string documentId);

	PromotedExpression AddPromotedExpression(string fqlExpression);

	IEnumerator<PromotedLocation> GetPromotedLocationEnumerator();

	IEnumerator<PromotedDocument> GetPromotedDocumentEnumerator();

	IEnumerator<PromotedExpression> GetPromotedExpressionEnumerator();
}
