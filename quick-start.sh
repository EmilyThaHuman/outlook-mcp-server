#!/bin/bash

# Quick start script for Outlook MCP Server

echo "🚀 Outlook MCP Server - Quick Start"
echo "===================================="
echo ""

# Check if .env exists
if [ ! -f .env ]; then
    echo "⚠️  No .env file found. Copying from env.example..."
    cp env.example .env
    echo "✅ Created .env file"
    echo "⚠️  Please edit .env with your Microsoft Azure credentials before continuing."
    echo ""
    echo "Required values:"
    echo "  - MICROSOFT_CLIENT_ID"
    echo "  - MICROSOFT_CLIENT_SECRET"
    echo "  - MICROSOFT_TENANT_ID (default: common)"
    echo ""
    echo "See README.md for setup instructions."
    exit 0
fi

# Check if node_modules exists
if [ ! -d node_modules ]; then
    echo "📦 Installing dependencies..."
    npm install
    echo "✅ Dependencies installed"
    echo ""
fi

# Source .env file to check variables
export $(cat .env | grep -v '^#' | xargs)

# Validate required environment variables
MISSING_VARS=()

if [ -z "$MICROSOFT_CLIENT_ID" ] || [ "$MICROSOFT_CLIENT_ID" = "your_microsoft_client_id_here" ]; then
    MISSING_VARS+=("MICROSOFT_CLIENT_ID")
fi

if [ -z "$MICROSOFT_CLIENT_SECRET" ] || [ "$MICROSOFT_CLIENT_SECRET" = "your_microsoft_client_secret_here" ]; then
    MISSING_VARS+=("MICROSOFT_CLIENT_SECRET")
fi

if [ ${#MISSING_VARS[@]} -gt 0 ]; then
    echo "❌ Missing or invalid environment variables:"
    for var in "${MISSING_VARS[@]}"; do
        echo "   - $var"
    done
    echo ""
    echo "Please edit .env and add your Microsoft Azure credentials."
    echo "See INTEGRATION.md for setup instructions."
    exit 1
fi

echo "✅ Environment variables configured"
echo ""

# Start the server
echo "🎯 Starting Outlook MCP Server..."
echo "   URL: http://localhost:${PORT:-3003}"
echo "   Health: http://localhost:${PORT:-3003}/health"
echo ""
echo "Press Ctrl+C to stop"
echo ""

npm run dev







