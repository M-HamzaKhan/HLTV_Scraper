# HLTV Scraper & PrizePicks Integration

A comprehensive tool for scraping CS2 player statistics from HLTV.org and performing Monte Carlo analysis for betting predictions on PrizePicks.

## 🚀 Features

- **Web Scraping**: Automated extraction of CS2 player statistics from HLTV.org
- **PrizePicks Integration**: Parse HTML snippets from PrizePicks to extract player props
- **Monte Carlo Analysis**: Advanced statistical modeling for betting predictions
- **Multi-threaded Processing**: Concurrent scraping with up to 3 worker threads
- **Excel Export**: Comprehensive data export with formatted Excel files
- **Real-time Monitoring**: Live progress tracking and worker management
- **Headless Operation**: Optional headless browser mode for faster processing

## 📊 Analysis Capabilities

### Monte Carlo Simulation
- **10,000 simulations** per player analysis
- **Role-based adjustments** (Entry, Support, Star, AWP, IGL)
- **Contextual performance modeling** based on match outcomes
- **Variance modeling** with daily performance fluctuations
- **Confidence scoring** with diamond indicators for high-confidence bets

### Player Role Detection
- **Automatic role assignment** based on KPR and ADR statistics
- **Opening kill analysis** for entry fraggers identification
- **Support player detection** through statistical patterns
- **AWP player identification** via damage-to-kill ratios

### Betting Recommendations
- **BET OVER**: Probability ≥ 57%
- **BET UNDER**: Probability ≤ 43%
- **PASS**: Probability between 43-57%
- **💎 Diamond Indicator**: Confidence > 65%

## 🛠️ Installation

### Prerequisites
- Python 3.8 or higher
- Chrome browser installed
- Windows OS (current version)

### Dependencies
```bash
pip install -r requirements.txt
```

### Chrome Driver
The application uses `undetected-chromedriver` which automatically manages Chrome driver installation.

## 📋 Usage

### 1. Basic Scraping
1. Launch the application
2. Paste PrizePicks HTML snippet in the input box
3. Click "Extract Players & Props"
4. Select output folder
5. Configure settings (matches per player, headless mode)
6. Click "START SCRAPING"

### 2. PrizePicks HTML Format
The tool expects HTML containing elements with these IDs:
- `test-projection-li`: Container for each player projection
- `test-player-name`: Player nickname
- `test-team-position`: Team name and position
- `heading-md`: Prop value

### 3. Analysis Features
- **Prediction Analysis**: Toggle to enable Monte Carlo analysis
- **Existing File Analysis**: Analyze previously scraped data
- **Custom Prop Lines**: Manual prop line input for analysis

### 4. Output Files
Each player generates an Excel file with multiple sheets:
- **Individual Stats**: Last 30 days performance metrics
- **Match Stats**: Detailed match-by-match statistics
- **Summary**: Consolidated player performance data
- **Prediction Analysis**: Monte Carlo simulation results (if enabled)

## 🔧 Configuration

### Settings
- **Matches per Player**: 5-50 matches (default: 10)
- **Headless Mode**: Faster processing without browser UI
- **Worker Threads**: Automatic scaling (1-3 workers)
- **Analysis Toggle**: Enable/disable prediction analysis

### Monte Carlo Parameters
```python
SIMULATIONS = 10000          # Number of simulations per analysis
VARIANCE_FLOOR = 0.85        # Minimum daily variance multiplier
VARIANCE_CEILING = 1.15      # Maximum daily variance multiplier
STOMP_THRESHOLD = 5          # Round difference for "stomp" classification
AVG_ROUNDS_PER_MAP = 22      # Expected rounds per map for KPR calculation
```

## 📁 Project Structure

```
HLTV_Scraper/
├── hltv_scraper.py         # Main application file
├── install.bat             # Windows installation script
├── run.bat                 # Easy execution script
├── README.md               # This file
├── requirements.txt        # Python dependencies
├── setup.py                # Package setup
├── CONTRIBUTING.md         # Contribution guidelines
├── .gitignore             # Git ignore rules
└── LICENSE                # MIT License
```

## 🧮 Statistical Models

### KPR Calculation
```
KPR = Total Kills / (Total Maps × Average Rounds Per Map)
```

### Role-Based Adjustments
- **Entry Fraggers**: +25% opening ratio, -15% in team stomps
- **Star Players**: +15% in close losses, +25% in team stomps
- **Support Players**: -20% base opening ratio, -25% in team stomps
- **AWP Players**: +10% in team stomps, -30% in team losses

### Contextual Modifiers
- **Team Wins**: +5% base performance
- **Team Losses**: Role-specific adjustments
- **Stomp Games**: Significant role-based variance
- **Close Games**: Reduced variance, skill-based outcomes

## 🚨 Error Handling

### Robust Retry Logic
- **3 retry attempts** for failed web requests
- **Exponential backoff** with 2-second base delay
- **Graceful degradation** for missing data
- **Worker restart capability** for failed threads

### Data Validation
- **Nickname matching** with exact case sensitivity
- **Team verification** for player disambiguation
- **Statistical outlier detection**
- **Missing data interpolation**

## 🔒 Security & Privacy

- **No credential storage**: All authentication handled by browser
- **Local data processing**: No external API calls for analysis
- **Headless operation**: Reduced fingerprinting in stealth mode
- **Rate limiting**: Built-in delays to respect HLTV.org

## 🐛 Troubleshooting

### Common Issues
1. **Chrome Driver Errors**: Ensure Chrome browser is updated
2. **HLTV Access Issues**: Check internet connection and try headless mode
3. **Player Not Found**: Verify exact nickname spelling and team name
4. **Analysis Errors**: Ensure sufficient match history (minimum 5 matches)

### Debug Mode
Enable detailed logging by monitoring individual worker logs in the application interface.

## 📈 Performance

### Benchmarks
- **Single Player**: ~30-60 seconds (10 matches)
- **Concurrent Processing**: 3x speed improvement with multiple workers
- **Memory Usage**: ~200-500MB depending on data volume
- **Analysis Speed**: ~1-2 seconds per Monte Carlo simulation

## 🤝 Contributing

1. Fork the repository
2. Create a feature branch (`git checkout -b feature/amazing-feature`)
3. Commit your changes (`git commit -m 'Add amazing feature'`)
4. Push to the branch (`git push origin feature/amazing-feature`)
5. Open a Pull Request

## 📄 License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

## ⚠️ Disclaimer

This tool is for educational and research purposes only. Users are responsible for:
- Complying with HLTV.org's terms of service
- Following applicable gambling laws and regulations
- Using betting predictions responsibly
- Understanding that past performance doesn't guarantee future results

## 🔗 Links

- [HLTV.org](https://www.hltv.org) - Source of CS2 statistics
- [PrizePicks](https://prizepicks.com) - Fantasy sports platform
- [Selenium Documentation](https://selenium-python.readthedocs.io/) - Web automation framework

## 📞 Support

For issues, questions, or contributions, please open an issue on GitHub.

---

**Developed by [M-HamzaKhan](https://github.com/M-HamzaKhan)**

**Made with ❤️ for the CS2 community**