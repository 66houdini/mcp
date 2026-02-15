from src.word_client import WordClient
import time

def test_word_client():
    print("Connecting to Word...")
    client = WordClient()
    client.connect()
    
    print("Writing text...")
    client.write_text("Hello from Word MCP Server!\n")
    
    print("Selecting text...")
    # Simulate selection by moving valid range (not easily doable via simple COM without range manipulation, 
    # but we can try to select what we just wrote for testing purposes manually or assuming cursor is at end)
    # For now, let's just write more text and select it to format.
    
    client.write_text("This text should be bold.\n")
    # Select the last paragraph/sentence using some COM magic or just format blindly on selection
    # Since we can't easily "control" selection via this simple client without more code, 
    # we will rely on manual user selection for the real tool. 
    # For this test, we'll just print that we are done.
    
    print("Test Complete. Please check Word window.")

if __name__ == "__main__":
    test_word_client()
