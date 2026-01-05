# Contributing to HLTV Scraper & PrizePicks Integration

Thank you for your interest in contributing to this project! We welcome contributions from the community.

## 🚀 Getting Started

### Prerequisites
- Python 3.8 or higher
- Git
- Chrome browser
- Basic knowledge of web scraping and Python

### Development Setup
1. Fork the repository
2. Clone your fork:
   ```bash
   git clone https://github.com/yourusername/hltv-scraper-prizepicks.git
   cd hltv-scraper-prizepicks
   ```
3. Create a virtual environment:
   ```bash
   python -m venv venv
   source venv/bin/activate  # On Windows: venv\Scripts\activate
   ```
4. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```

## 📋 How to Contribute

### Reporting Bugs
1. Check existing issues to avoid duplicates
2. Use the bug report template
3. Include:
   - Python version
   - Operating system
   - Steps to reproduce
   - Expected vs actual behavior
   - Screenshots if applicable

### Suggesting Features
1. Check existing feature requests
2. Use the feature request template
3. Explain the use case and benefits
4. Provide mockups or examples if possible

### Code Contributions

#### Branch Naming
- `feature/description` - New features
- `bugfix/description` - Bug fixes
- `hotfix/description` - Critical fixes
- `docs/description` - Documentation updates

#### Coding Standards
- Follow PEP 8 style guidelines
- Use meaningful variable and function names
- Add docstrings for functions and classes
- Keep functions focused and small
- Use type hints where appropriate

#### Example Code Style
```python
def scrape_player_stats(player_name: str, team_name: str) -> dict:
    """
    Scrape player statistics from HLTV.
    
    Args:
        player_name: The player's nickname
        team_name: The player's current team
        
    Returns:
        Dictionary containing player statistics
        
    Raises:
        PlayerNotFoundError: If player cannot be found
    """
    # Implementation here
    pass
```

#### Testing
- Write tests for new features
- Ensure existing tests pass
- Test with different scenarios:
  - Different player names and teams
  - Various match counts
  - Edge cases (missing data, network issues)

#### Pull Request Process
1. Create a feature branch from `main`
2. Make your changes
3. Test thoroughly
4. Update documentation if needed
5. Submit a pull request with:
   - Clear description of changes
   - Link to related issues
   - Screenshots for UI changes
   - Test results

## 🔧 Development Guidelines

### Code Organization
- Keep scraping logic separate from UI
- Use dependency injection for testability
- Handle errors gracefully
- Log important events

### Performance Considerations
- Minimize web requests
- Use appropriate delays between requests
- Implement caching where beneficial
- Monitor memory usage

### Security Best Practices
- Never commit credentials or API keys
- Validate all user inputs
- Use secure HTTP requests
- Respect rate limits

## 🧪 Testing

### Manual Testing Checklist
- [ ] Application launches without errors
- [ ] HTML parsing works with sample data
- [ ] Player search finds correct players
- [ ] Statistics scraping completes successfully
- [ ] Excel export generates valid files
- [ ] Monte Carlo analysis produces reasonable results
- [ ] Multi-threading works without conflicts
- [ ] Error handling works for network issues

### Automated Testing
```bash
# Run tests (when implemented)
python -m pytest tests/
```

## 📚 Documentation

### Code Documentation
- Add docstrings to all public functions
- Include type hints
- Document complex algorithms
- Explain business logic

### User Documentation
- Update README.md for new features
- Add usage examples
- Document configuration options
- Include troubleshooting guides

## 🐛 Debugging

### Common Issues
1. **Selenium WebDriver Issues**
   - Ensure Chrome is updated
   - Check chromedriver compatibility
   - Verify network connectivity

2. **HLTV Access Problems**
   - Implement proper delays
   - Use headless mode if blocked
   - Check for CAPTCHA requirements

3. **Data Parsing Errors**
   - Validate HTML structure changes
   - Handle missing elements gracefully
   - Log parsing failures

### Debug Tools
- Use browser developer tools
- Enable verbose logging
- Monitor network requests
- Check element selectors

## 📊 Performance Optimization

### Scraping Efficiency
- Batch similar requests
- Use connection pooling
- Implement smart retries
- Cache frequently accessed data

### Memory Management
- Clean up WebDriver instances
- Limit concurrent operations
- Process data in chunks
- Monitor memory usage

## 🔒 Security Considerations

### Web Scraping Ethics
- Respect robots.txt
- Implement reasonable delays
- Don't overload servers
- Follow terms of service

### Data Privacy
- Don't store personal information
- Anonymize logs
- Secure temporary files
- Clear sensitive data

## 📝 Commit Guidelines

### Commit Message Format
```
type(scope): description

[optional body]

[optional footer]
```

### Types
- `feat`: New feature
- `fix`: Bug fix
- `docs`: Documentation changes
- `style`: Code style changes
- `refactor`: Code refactoring
- `test`: Adding tests
- `chore`: Maintenance tasks

### Examples
```
feat(scraper): add support for team statistics

fix(ui): resolve thread synchronization issue

docs(readme): update installation instructions
```

## 🎯 Project Roadmap

### Short Term
- [ ] Improve error handling
- [ ] Add unit tests
- [ ] Optimize performance
- [ ] Enhanced logging

### Medium Term
- [ ] Support for other games
- [ ] API integration
- [ ] Advanced analytics
- [ ] Mobile compatibility

### Long Term
- [ ] Machine learning predictions
- [ ] Real-time data streaming
- [ ] Web-based interface
- [ ] Cloud deployment

## 💬 Community

### Communication Channels
- GitHub Issues: Bug reports and feature requests
- GitHub Discussions: General questions and ideas
- Pull Requests: Code contributions

### Code of Conduct
- Be respectful and inclusive
- Provide constructive feedback
- Help newcomers
- Follow project guidelines

## 🏆 Recognition

Contributors will be recognized in:
- README.md contributors section
- Release notes
- Project documentation

Thank you for contributing to the HLTV Scraper & PrizePicks Integration project!