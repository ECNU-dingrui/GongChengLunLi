XELATEX ?= xelatex
LATEXMK ?= latexmk
BUILD_DIR := build
OUT := $(BUILD_DIR)/main.pdf

.PHONY: all clean

all: $(OUT)

$(BUILD_DIR):
	mkdir -p $(BUILD_DIR)

$(OUT): src/main.tex | $(BUILD_DIR)
	$(LATEXMK) -xelatex -interaction=nonstopmode -halt-on-error -outdir=../$(BUILD_DIR) -cd src/main.tex

clean:
	rm -rf $(BUILD_DIR)
