using System.Runtime.Remoting.Contexts;

namespace Microsoft.SharePoint.ApplicationServices;

internal class SPIncomingApplicationContext : IContextProperty
{
	public const string SPIncomingApplicationContextPropertyName = "SPIncomingApplicationContext";

	private string _context;

	public string Name => "SPIncomingApplicationContext";

	public string Context
	{
		get
		{
			return _context;
		}
		private set
		{
			_context = value;
		}
	}

	public SPIncomingApplicationContext(string context)
	{
		Context = context;
	}

	public void Freeze(Context newContext)
	{
	}

	public bool IsNewContextOK(Context newCtx)
	{
		return false;
	}
}
