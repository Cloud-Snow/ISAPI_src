namespace Microsoft.Office.Client.TranslationServices;

public enum TranslationResult
{
	UnknownFailure = -1,
	Succeeded,
	InputFileNotFound,
	UnauthorizedAccessToInputFile,
	InputFileUserTokenExpired,
	UnauthorizedAccessToOutputFile,
	OutputFileUserTokenExpired,
	InputFileReadError,
	OutputFileWriteError,
	NotAssignedToWorker,
	WorkerFailed,
	Timeout,
	SyncTranslationLimitExceeded,
	SyncTranslationDisabled,
	OutputFileReadOnly,
	InputFileTooLarge,
	InputFileTooLong,
	InputFileCorrupt,
	InputFileIRMProtected,
	InputFileEncrypted,
	InputFileTypeBlocked,
	InputFileTypeNotSupported,
	InputFileHasActiveXControls,
	InputFileCannotBeTranslated,
	TranslationServiceUnavailable
}
