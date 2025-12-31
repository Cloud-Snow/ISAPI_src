namespace Microsoft.Office.Server.Search.EmailDigest;

internal interface IProfilePictureSource
{
	Microsoft.Office.Server.Search.EmailDigest.UserPicture GetDocumentProfilePicture(string userEmail);
}
