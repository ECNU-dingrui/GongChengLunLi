PYTHON ?= python3
PYTHONPATH := src
export PYTHONPATH

BUILD_DIR := build
ASSETS_DIR := $(BUILD_DIR)/assets
ASSETS := $(ASSETS_DIR)/timeline.png $(ASSETS_DIR)/adoption.png
PPT := $(BUILD_DIR)/AIGC工程伦理思考.pptx

.PHONY: all clean assets ppt

all: $(PPT)

$(ASSETS_DIR):
	mkdir -p $(ASSETS_DIR)

$(ASSETS): $(ASSETS_DIR)
	$(PYTHON) src/build_assets.py

$(PPT): src/build_ppt.py $(ASSETS) | $(BUILD_DIR)
	$(PYTHON) src/build_ppt.py

$(BUILD_DIR):
	mkdir -p $(BUILD_DIR)

assets: $(ASSETS)

ppt: $(PPT)

clean:
	rm -rf $(BUILD_DIR)
