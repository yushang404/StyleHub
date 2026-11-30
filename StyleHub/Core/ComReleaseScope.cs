using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace StyleHub.Core
{
    /// <summary>
    /// 管理 Word COM 对象生命周期，确保作用域退出时按逆序释放 RCW，避免残留 WINWORD.EXE 进程。
    /// </summary>
    public sealed class ComReleaseScope : IDisposable
    {
        private readonly Stack<object> _tracked = new Stack<object>();
        private bool _disposed;

        public T Track<T>(T comObject) where T : class
        {
            if (comObject != null && Marshal.IsComObject(comObject))
            {
                _tracked.Push(comObject);
            }
            return comObject;
        }

        public static void SafeRelease(object comObject)
        {
            if (comObject == null) return;
            try
            {
                if (Marshal.IsComObject(comObject))
                {
                    Marshal.ReleaseComObject(comObject);
                }
            }
            catch
            {
                // 忽略已断开或已被 Word 释放的 COM 对象异常
            }
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;

            while (_tracked.Count > 0)
            {
                var obj = _tracked.Pop();
                SafeRelease(obj);
            }
        }
    }
}
