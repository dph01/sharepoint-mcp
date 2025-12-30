import pytest
from unittest.mock import patch, MagicMock
from datetime import datetime, timedelta

from auth.sharepoint_auth import SharePointContext
from utils.graph_client import GraphClient


@pytest.fixture
def mock_context():
    """Create a mock SharePoint context for testing."""
    return SharePointContext(
        access_token="test_token", token_expiry=datetime.now() + timedelta(hours=1)
    )


@pytest.fixture
def graph_client(mock_context):
    """Create a GraphClient instance with mock context."""
    return GraphClient(mock_context)


@patch("requests.get")
async def test_get(mock_get, graph_client):
    """Test the GET method of GraphClient."""
    # Setup mock response
    mock_response = MagicMock()
    mock_response.status_code = 200
    mock_response.json.return_value = {"value": "test_data"}
    mock_get.return_value = mock_response

    # Test successful request
    result = await graph_client.get("endpoint/test")
    assert result == {"value": "test_data"}
    mock_get.assert_called_once_with(
        "https://graph.microsoft.com/v1.0/endpoint/test",
        headers=graph_client.context.headers,
    )

    # Test error response
    mock_get.reset_mock()
    mock_response.status_code = 404
    mock_response.text = "Not Found"

    with pytest.raises(Exception) as excinfo:
        await graph_client.get("endpoint/error")
    assert "Graph API error: 404" in str(excinfo.value)


@patch("requests.post")
async def test_post(mock_post, graph_client):
    """Test the POST method of GraphClient."""
    # Setup mock response
    mock_response = MagicMock()
    mock_response.status_code = 201
    mock_response.json.return_value = {"id": "new_item_id"}
    mock_post.return_value = mock_response

    # Test data
    test_data = {"name": "test_item"}

    # Test successful request
    result = await graph_client.post("endpoint/create", test_data)
    assert result == {"id": "new_item_id"}
    mock_post.assert_called_once_with(
        "https://graph.microsoft.com/v1.0/endpoint/create",
        headers=graph_client.context.headers,
        json=test_data,
    )

    # Test error response
    mock_post.reset_mock()
    mock_response.status_code = 400
    mock_response.text = "Bad Request"

    with pytest.raises(Exception) as excinfo:
        await graph_client.post("endpoint/error", test_data)
    assert "Graph API error: 400" in str(excinfo.value)


@patch("requests.get")
async def test_get_document_content_by_path(mock_get, graph_client):
    """Test getting document content by path."""
    # Setup mock response
    mock_response = MagicMock()
    mock_response.status_code = 200
    mock_response.content = b"Test document content"
    mock_get.return_value = mock_response

    # Test successful request
    result = await graph_client.get_document_content_by_path(
        site_id="site123", drive_id="drive456", file_path="Folder1/document.docx"
    )
    assert result == b"Test document content"

    # Verify the correct URL was called
    call_args = mock_get.call_args
    expected_url = "https://graph.microsoft.com/v1.0/sites/site123/drives/drive456/root:/Folder1/document.docx:/content"
    assert call_args[0][0] == expected_url

    # Test error response
    mock_get.reset_mock()
    mock_response.status_code = 404
    mock_response.text = "Not Found"

    with pytest.raises(Exception) as excinfo:
        await graph_client.get_document_content_by_path(
            site_id="site123", drive_id="drive456", file_path="nonexistent.docx"
        )
    assert "Graph API error: 404" in str(excinfo.value)


@patch("requests.get")
async def test_list_folder_children(mock_get, graph_client):
    """Test listing folder children."""
    # Setup mock response
    mock_response = MagicMock()
    mock_response.status_code = 200
    mock_response.json.return_value = {
        "value": [
            {"name": "file1.docx", "id": "id1", "file": {}},
            {"name": "subfolder", "id": "id2", "folder": {"childCount": 3}},
        ]
    }
    mock_get.return_value = mock_response

    # Test listing subfolder
    result = await graph_client.list_folder_children(
        site_id="site123", drive_id="drive456", folder_path="Documents/Projects"
    )
    assert "value" in result
    assert len(result["value"]) == 2

    # Verify the correct URL was called for subfolder
    call_args = mock_get.call_args
    expected_url = "https://graph.microsoft.com/v1.0/sites/site123/drives/drive456/root:/Documents/Projects:/children"
    assert call_args[0][0] == expected_url

    # Test listing root folder
    mock_get.reset_mock()
    await graph_client.list_folder_children(
        site_id="site123", drive_id="drive456", folder_path=""
    )
    call_args = mock_get.call_args
    expected_url = (
        "https://graph.microsoft.com/v1.0/sites/site123/drives/drive456/root/children"
    )
    assert call_args[0][0] == expected_url


@patch("requests.get")
async def test_get_item_by_path(mock_get, graph_client):
    """Test getting item metadata by path."""
    # Setup mock response
    mock_response = MagicMock()
    mock_response.status_code = 200
    mock_response.json.return_value = {
        "id": "item123",
        "name": "document.docx",
        "size": 12345,
        "file": {
            "mimeType": "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        },
    }
    mock_get.return_value = mock_response

    # Test successful request
    result = await graph_client.get_item_by_path(
        site_id="site123", drive_id="drive456", item_path="Folder1/document.docx"
    )
    assert result["id"] == "item123"
    assert result["name"] == "document.docx"
    assert result["size"] == 12345

    # Verify the correct URL was called
    call_args = mock_get.call_args
    expected_url = "https://graph.microsoft.com/v1.0/sites/site123/drives/drive456/root:/Folder1/document.docx"
    assert call_args[0][0] == expected_url

    # Test error response
    mock_get.reset_mock()
    mock_response.status_code = 404
    mock_response.text = "Not Found"

    with pytest.raises(Exception) as excinfo:
        await graph_client.get_item_by_path(
            site_id="site123", drive_id="drive456", item_path="nonexistent.docx"
        )
    assert "Graph API error: 404" in str(excinfo.value)
