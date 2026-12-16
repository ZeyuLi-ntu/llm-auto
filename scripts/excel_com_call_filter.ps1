# Thread-local COM retries: retry only calls Excel rejected before execution.
# Never replay a whole mutation block (inserts/deletes may already have run).
if(-not ('RateExcel.CallFilter' -as [type])){
 Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Threading;
namespace RateExcel {
 [ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
 public interface IMessageFilter {
  [PreserveSig] int HandleInComingCall(int type, IntPtr caller, int tick, IntPtr info);
  [PreserveSig] int RetryRejectedCall(IntPtr callee, int elapsed, int rejectType);
  [PreserveSig] int MessagePending(IntPtr callee, int tick, int pendingType);
 }
 [ComVisible(true), ClassInterface(ClassInterfaceType.None)]
 public sealed class CallFilter : IMessageFilter {
  [DllImport("ole32.dll")] static extern int CoRegisterMessageFilter(IMessageFilter filter, out IMessageFilter old);
  [ThreadStatic] static CallFilter current;
  IMessageFilter previous;
  public static void Install() {
   if(current != null) return;
   if(Thread.CurrentThread.GetApartmentState() != ApartmentState.STA)
    throw new InvalidOperationException("Excel automation requires PowerShell -STA");
   var filter = new CallFilter();
   Marshal.ThrowExceptionForHR(CoRegisterMessageFilter(filter, out filter.previous));
   current = filter;
  }
  public static void Restore() {
   if(current == null) return;
   IMessageFilter discarded;
   Marshal.ThrowExceptionForHR(CoRegisterMessageFilter(current.previous, out discarded));
   current = null;
  }
  public int HandleInComingCall(int type, IntPtr caller, int tick, IntPtr info) {return 0;}
  public int RetryRejectedCall(IntPtr callee, int elapsed, int rejectType) {
   return (rejectType == 1 || rejectType == 2) && elapsed >= 0 && elapsed < 30000 ? 250 : -1;
  }
  public int MessagePending(IntPtr callee, int tick, int pendingType) {return 2;}
 }
}
'@
}
[RateExcel.CallFilter]::Install()
