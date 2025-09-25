#!/bin/bash

# init.sh - Environment setup script for vibe-coding-excel project
# This script installs and configures the complete Python development environment

set -e  # Exit on any error

echo "🚀 Starting environment setup for vibe-coding-excel project..."

# Colors for output
RED='\033[0;31m'
GREEN='\033[0;32m'
YELLOW='\033[1;33m'
BLUE='\033[0;34m'
NC='\033[0m' # No Color

# Function to print colored output
print_status() {
    echo -e "${BLUE}[INFO]${NC} $1"
}

print_success() {
    echo -e "${GREEN}[SUCCESS]${NC} $1"
}

print_warning() {
    echo -e "${YELLOW}[WARNING]${NC} $1"
}

print_error() {
    echo -e "${RED}[ERROR]${NC} $1"
}

# Check if running on Linux
if [[ "$OSTYPE" != "linux-gnu"* ]]; then
    print_warning "This script is optimized for Linux. Proceeding anyway..."
fi

# Update system packages
print_status "Updating system packages..."
if command -v apt-get >/dev/null 2>&1; then
    sudo apt-get update -qq
    sudo apt-get install -y curl wget build-essential python3-dev python3-pip
elif command -v yum >/dev/null 2>&1; then
    sudo yum update -y
    sudo yum groupinstall -y "Development Tools"
    sudo yum install -y curl wget python3-devel python3-pip
elif command -v pacman >/dev/null 2>&1; then
    sudo pacman -Syu --noconfirm
    sudo pacman -S --noconfirm curl wget base-devel python python-pip
else
    print_warning "Package manager not detected. Please ensure curl, wget, and build tools are installed."
fi

# Check if Python is installed
if ! command -v python3 >/dev/null 2>&1; then
    print_error "Python 3 is not installed. Please install Python 3 first."
    exit 1
fi

print_success "Python $(python3 --version) detected"

# Install uv if not already installed
if ! command -v uv >/dev/null 2>&1; then
    print_status "Installing uv (fast Python package manager)..."
    curl -LsSf https://astral.sh/uv/install.sh | sh
    
    # Add uv to PATH for current session
    export PATH="$HOME/.cargo/bin:$PATH"
    
    # Add to shell profile
    if [[ -f "$HOME/.bashrc" ]]; then
        echo 'export PATH="$HOME/.cargo/bin:$PATH"' >> "$HOME/.bashrc"
    fi
    if [[ -f "$HOME/.zshrc" ]]; then
        echo 'export PATH="$HOME/.cargo/bin:$PATH"' >> "$HOME/.zshrc"
    fi
    
    print_success "uv installed successfully"
else
    print_success "uv is already installed"
fi

# Ensure uv is in PATH
if ! command -v uv >/dev/null 2>&1; then
    export PATH="$HOME/.cargo/bin:$PATH"
fi

# Create project directory if not exists (should already exist)
PROJECT_DIR="/home/anh/dev/vibe-coding-excel"
if [[ ! -d "$PROJECT_DIR" ]]; then
    print_status "Creating project directory..."
    mkdir -p "$PROJECT_DIR"
fi

cd "$PROJECT_DIR"

# Check if pyproject.toml exists
if [[ ! -f "pyproject.toml" ]]; then
    print_status "Creating pyproject.toml..."
    cat > pyproject.toml << EOF
[project]
name = "vibe-coding-excel"
version = "0.1.0"
description = "Excel data analysis and manipulation tools"
authors = [
    { name = "Anh Nguyen", email = "anh@example.com" }
]
readme = "README.md"
requires-python = ">=3.8"
dependencies = [
    "openpyxl>=3.1.0",
    "pandas>=2.0.0",
    "numpy>=1.20.0",
    "xlsxwriter>=3.0.0",
    "matplotlib>=3.5.0",
    "seaborn>=0.11.0",
]

[project.optional-dependencies]
dev = [
    "pytest>=7.0.0",
    "black>=22.0.0",
    "flake8>=5.0.0",
    "mypy>=1.0.0",
    "pre-commit>=2.20.0",
]

[build-system]
requires = ["hatchling"]
build-backend = "hatchling.build"

[tool.black]
line-length = 88
target-version = ['py38']

[tool.mypy]
python_version = "3.8"
warn_return_any = true
warn_unused_configs = true
disallow_untyped_defs = true
EOF
    print_success "Created pyproject.toml"
fi

# Initialize uv project and sync dependencies
print_status "Initializing uv project and installing dependencies..."
uv sync

# Create virtual environment if not exists
if [[ ! -d ".venv" ]]; then
    print_status "Creating virtual environment..."
    uv venv
fi

print_success "Virtual environment created/verified"

# Install development dependencies
print_status "Installing development dependencies..."
uv add --dev pytest black flake8 mypy pre-commit

# Create .env file for environment variables
if [[ ! -f ".env" ]]; then
    print_status "Creating .env file for environment variables..."
    cat > .env << EOF
# Python Environment Configuration
PYTHONPATH=.
PYTHONDONTWRITEBYTECODE=1
PYTHONUNBUFFERED=1

# Project Configuration
PROJECT_NAME=vibe-coding-excel
PROJECT_VERSION=0.1.0

# Excel Configuration
EXCEL_FILE_PATH=./sale-data.xlsx
OUTPUT_DIR=./outputs

# Development Configuration
DEVELOPMENT=true
DEBUG=true
EOF
    print_success "Created .env file"
fi

# Create outputs directory
if [[ ! -d "outputs" ]]; then
    mkdir -p outputs
    print_success "Created outputs directory"
fi

# Create scripts directory for utility scripts
if [[ ! -d "scripts" ]]; then
    mkdir -p scripts
    print_success "Created scripts directory"
fi

# Create tests directory
if [[ ! -d "tests" ]]; then
    mkdir -p tests
    cat > tests/__init__.py << EOF
# Test package initialization
EOF
    cat > tests/test_excel_operations.py << EOF
"""
Test cases for Excel operations
"""
import pytest
import os
from pathlib import Path

def test_excel_file_exists():
    """Test that the Excel data file exists"""
    excel_path = Path("sale-data.xlsx")
    assert excel_path.exists(), "Excel data file should exist"

def test_project_structure():
    """Test that required project files exist"""
    required_files = ["pyproject.toml", "README.md", ".gitignore"]
    for file in required_files:
        assert Path(file).exists(), f"{file} should exist"
EOF
    print_success "Created tests directory with sample tests"
fi

# Install pre-commit hooks if .git exists
if [[ -d ".git" ]]; then
    print_status "Setting up pre-commit hooks..."
    uv run pre-commit install
    print_success "Pre-commit hooks installed"
fi

# Create a run script for easy execution
cat > run.sh << 'EOF'
#!/bin/bash
# Quick run script for Python files

if [[ $# -eq 0 ]]; then
    echo "Usage: ./run.sh <python_file>"
    echo "Example: ./run.sh main.py"
    exit 1
fi

# Activate virtual environment and run the file
uv run python "$1"
EOF

chmod +x run.sh
print_success "Created executable run.sh script"

# Create development utilities
cat > dev.sh << 'EOF'
#!/bin/bash
# Development utilities script

case "$1" in
    "test")
        echo "Running tests..."
        uv run pytest tests/ -v
        ;;
    "format")
        echo "Formatting code..."
        uv run black .
        ;;
    "lint")
        echo "Linting code..."
        uv run flake8 .
        ;;
    "type-check")
        echo "Type checking..."
        uv run mypy .
        ;;
    "install")
        echo "Installing/updating dependencies..."
        uv sync
        ;;
    "clean")
        echo "Cleaning cache files..."
        find . -type d -name "__pycache__" -exec rm -rf {} + 2>/dev/null || true
        find . -type f -name "*.pyc" -delete
        ;;
    *)
        echo "Development utilities for vibe-coding-excel"
        echo "Usage: ./dev.sh [command]"
        echo "Commands:"
        echo "  test       - Run tests"
        echo "  format     - Format code with black"
        echo "  lint       - Lint code with flake8"
        echo "  type-check - Type check with mypy"
        echo "  install    - Install/update dependencies"
        echo "  clean      - Clean cache files"
        ;;
esac
EOF

chmod +x dev.sh
print_success "Created executable dev.sh script"

# Verify installation
print_status "Verifying installation..."

# Check uv
if uv --version >/dev/null 2>&1; then
    print_success "✓ uv: $(uv --version)"
else
    print_error "✗ uv installation failed"
fi

# Check Python in virtual environment
if uv run python --version >/dev/null 2>&1; then
    print_success "✓ Python in venv: $(uv run python --version)"
else
    print_error "✗ Python virtual environment setup failed"
fi

# Check key packages
packages=("openpyxl" "pandas" "numpy")
for package in "${packages[@]}"; do
    if uv run python -c "import $package; print(f'$package version: {$package.__version__}')" 2>/dev/null; then
        print_success "✓ $package installed"
    else
        print_error "✗ $package installation failed"
    fi
done

# Final status
echo
echo "=========================================="
echo -e "${GREEN}🎉 Environment setup completed!${NC}"
echo "=========================================="
echo
echo "Next steps:"
echo "1. Activate the environment: source .venv/bin/activate"
echo "2. Or use uv directly: uv run python <script.py>"
echo "3. Run existing scripts:"
echo "   - ./run.sh main.py"
echo "   - ./run.sh excel_formula_calculator.py"
echo "   - ./run.sh improved_excel_calculator.py"
echo
echo "Development commands:"
echo "   - ./dev.sh test       # Run tests"
echo "   - ./dev.sh format     # Format code"
echo "   - ./dev.sh lint       # Lint code"
echo "   - ./dev.sh clean      # Clean cache"
echo
echo "Environment ready! 🚀"