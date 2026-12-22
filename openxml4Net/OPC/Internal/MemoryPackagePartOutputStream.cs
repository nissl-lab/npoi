using System;
using System.Collections.Generic;
using System.Text;
using System.IO;

namespace NPOI.OpenXml4Net.OPC.Internal
{
    public class MemoryPackagePartOutputStream : Stream
    {
        private readonly MemoryPackagePart _part;

        private MemoryStream _buff;

        private bool _written;

        public MemoryPackagePartOutputStream(MemoryPackagePart part)
        {
            this._part = part;
            if(this._part.data == null)
            {
                this._part.data = new MemoryStream();
            }
            _buff = this._part.data;
        }

        // On the first write, swap in a new stream; the old one stays intact.
        // No seeking: later writes continue at the current Position.
        private void PrepareWrite()
        {
            if(!_written)
            {
                _part.data = new MemoryStream();
                _buff = _part.data;
                _written = true;
            }
        }

        public override int Read(byte[] buffer, int offset, int count)
        {
            throw new NotImplementedException();
        }

        public override bool CanRead
        {
            get { return false; }
        }
        public override bool CanWrite
        {
            get { return true; }
        }
        public override bool CanSeek
        {
            get { return false; }
        }

        public override long Length
        {
            get { return _buff.Length; }
        }

        public void Write(int b)
        {
            PrepareWrite();
            _buff.WriteByte((byte) b);
        }
        public override void SetLength(long value)
        {
            _buff.SetLength(value);
        }
        public override long Seek(long offset, SeekOrigin origin)
        {
            return _buff.Seek(offset, origin);
        }
        public override long Position
        {
            get
            {
                return _buff.Position;
            }
            set
            {
                _buff.Position = value;
            }
        }

        /**
         * Close this stream and flush the content.
         * @see #flush()
         */
        public override void Close()
        {
            this.Flush();
        }

        /**
         * Flush this output stream. This method is called by the close() method.
         * Warning : don't call this method for output consistency.
         * @see #close()
         */
        public override void Flush()
        {
            _buff.Flush();
        }


        public override void Write(byte[] b, int off, int len)
        {
            // Validate first, so an invalid call never discards the old content
            if(b == null) throw new ArgumentNullException(nameof(b));
            if(off < 0) throw new ArgumentOutOfRangeException(nameof(off));
            if(len < 0) throw new ArgumentOutOfRangeException(nameof(len));
            if(b.Length - off < len) throw new ArgumentException("offset and length exceed the array");
            if(len == 0) return; // zero-length write is a no-op

            PrepareWrite();
            _buff.Write(b, off, len);
        }


        public void Write(byte[] b)
        {
            Write(b, 0, b.Length);
        }
    }
}