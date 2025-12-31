using System;

namespace Microsoft.Office.Workflow.Actions;

[Serializable]
internal class ExceptionEventArgs : EventArgs
{
	private Exception _exception;

	public Exception TheException => _exception;

	public ExceptionEventArgs(Exception e)
	{
		_exception = e;
	}
}
