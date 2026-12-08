using System;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ZOfit.CadHost.Acad;

/// <summary>
/// Marshals background TCP RPC delegates onto AutoCAD's main STA UI thread using a hidden
/// WinForms <see cref="Control"/> created during <c>IExtensionApplication.Initialize()</c>.
/// </summary>
public sealed class UiThreadDispatcher : IDisposable
{
    private readonly Control _marshalControl;
    private readonly int _uiThreadId;

    public UiThreadDispatcher()
    {
        _uiThreadId = Thread.CurrentThread.ManagedThreadId;
        _marshalControl = new Control();
        _marshalControl.CreateControl();
        _ = _marshalControl.Handle;
    }

    public object? Invoke(Func<object?> action, int timeoutMs = 15000)
    {
        if (Thread.CurrentThread.ManagedThreadId == _uiThreadId)
            return action();

        if (!_marshalControl.IsHandleCreated)
            throw new InvalidOperationException("AutoCAD UI thread dispatcher handle is not initialized.");

        var tcs = new TaskCompletionSource<object?>(TaskCreationOptions.RunContinuationsAsynchronously);
        _marshalControl.BeginInvoke(new Action(() =>
        {
            try
            {
                tcs.TrySetResult(action());
            }
            catch (Exception ex)
            {
                tcs.TrySetException(ex);
            }
        }));

        if (!tcs.Task.Wait(timeoutMs))
            throw new TimeoutException($"AutoCAD UI thread operation timed out after {timeoutMs} ms.");

        return tcs.Task.GetAwaiter().GetResult();
    }

    public void Dispose()
    {
        if (!_marshalControl.IsDisposed)
            _marshalControl.Dispose();
    }
}
