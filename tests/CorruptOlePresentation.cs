// Development fixture only: retain valid Equation Native while replacing its cached presentation.
using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
[ComImport,Guid("0000000B-0000-0000-C000-000000000046"),InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
interface ITestStorage {
 void CreateStream([MarshalAs(UnmanagedType.LPWStr)] string name,uint mode,uint reserved1,uint reserved2,out IStream stream);
 void OpenStream([MarshalAs(UnmanagedType.LPWStr)] string name,IntPtr reserved,uint mode,uint reserved2,out IStream stream);
 void CreateStorage(IntPtr a,uint b,uint c,uint d,IntPtr e);
 void OpenStorage(IntPtr a,IntPtr b,uint c,IntPtr d,uint e,IntPtr f);
 void CopyTo(uint a,IntPtr b,IntPtr c,IntPtr d);
 void MoveElementTo(IntPtr a,IntPtr b,IntPtr c,uint d);
 void Commit(uint flags);
}
public static class CorruptOlePresentation {
 [DllImport("ole32.dll",CharSet=CharSet.Unicode)] static extern int StgOpenStorage(string file,IntPtr priority,uint mode,IntPtr exclude,uint reserved,out ITestStorage storage);
 public static void Replace(string file,string streamName,byte[] data) {
  ITestStorage storage;int code=StgOpenStorage(file,IntPtr.Zero,0x12,IntPtr.Zero,0,out storage);
  if(code!=0) Marshal.ThrowExceptionForHR(code);
  IStream stream=null;
  try {storage.OpenStream(streamName,IntPtr.Zero,0x12,0,out stream);stream.SetSize(data.Length);stream.Write(data,data.Length,IntPtr.Zero);stream.Commit(0);storage.Commit(0);}
  finally {if(stream!=null)Marshal.FinalReleaseComObject(stream);Marshal.FinalReleaseComObject(storage);}
 }
}
