using System;
using System.IO;

namespace NPOI.OpenXml4Net.OPC.Internal
{
    public class MemoryPackagePartOutputStream : Stream
    {
        private readonly MemoryPackagePart _part;

        // Each stream has its own initially empty buffer.
        // The part's data stays untouched until Publish() is called.
        private readonly MemoryStream _buff = new MemoryStream();

        private bool _published;

        public MemoryPackagePartOutputStream(MemoryPackagePart part)
        {
            this._part = part;
        }

        // Make this stream's buffer the _part's data (once)
        private void Publish()
        {
            if(!_published)
            {
                _part.data = _buff;
                _published = true;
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
            Publish();
            _buff.WriteByte((byte) b);
        }
        public override void SetLength(long value)
        {
            _buff.SetLength(value);
            Publish(); // only after SetLength succeeded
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

            Publish();
            _buff.Write(b, off, len);
        }


        public void Write(byte[] b)
        {
            Write(b, 0, b.Length);
        }
    }
}