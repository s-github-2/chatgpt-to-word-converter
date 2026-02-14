import sys
import json
import struct
import os
import traceback

# Add current directory to path so we can import our module
current_dir = os.path.dirname(os.path.abspath(__file__))
sys.path.append(current_dir)

from chatgpt_converter import ChatGPTConverter

def get_message():
    """Read a message from stdin and decode it."""
    raw_length = sys.stdin.buffer.read(4)
    if len(raw_length) == 0:
        sys.exit(0)
    message_length = struct.unpack('@I', raw_length)[0]
    message = sys.stdin.buffer.read(message_length).decode('utf-8')
    return json.loads(message)

def send_message(message_content):
    """Encode a message and send it to stdout."""
    encoded_content = json.dumps(message_content).encode('utf-8')
    encoded_length = struct.pack('@I', len(encoded_content))
    sys.stdout.buffer.write(encoded_length)
    sys.stdout.buffer.write(encoded_content)
    sys.stdout.buffer.flush()

def main():
    try:
        while True:
            message = get_message()
            url = message.get('url')
            
            if not url:
                send_message({"status": "error", "message": "No URL provided"})
                continue

            # Setup output path
            downloads_path = os.path.join(os.path.expanduser('~'), 'Downloads')
            output_filename = "chatgpt_export.docx"
            output_path = os.path.join(downloads_path, output_filename)
            
            converter = ChatGPTConverter()
            
            # Redirect logs to a file for debugging, since stdout is used for communication
            log_file = os.path.join(current_dir, 'native_host.log')
            def file_logger(msg):
                with open(log_file, 'a', encoding='utf-8') as f:
                    f.write(msg + '\n')
            
            converter.set_logger(file_logger)
            file_logger(f"Received request for URL: {url}")
            
            # Get unique filename
            final_output_path = converter.get_unique_filename(output_path)
            file_logger(f"Output path: {final_output_path}")

            success, msg = converter.convert(url, final_output_path)
            
            if success:
                send_message({"status": "success", "message": f"Successfully converted!\nSaved to: {final_output_path}", "path": final_output_path})
            else:
                send_message({"status": "error", "message": f"Conversion failed: {msg}"})
                
    except Exception as e:
        send_message({"status": "error", "message": str(e)})
        with open(os.path.join(current_dir, 'native_host_error.log'), 'a') as f:
            f.write(traceback.format_exc())

if __name__ == '__main__':
    main()
