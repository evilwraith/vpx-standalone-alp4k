# Spider-Man Vault Edition: the DMD inside the frame picture dmdframe.png, which lies beside this file.
# VPX 10.9 (Nixie plugin). Rect is X, Y, width, height in pixels of the picture, from its top left corner.

- ScoreView
	Width: 1920
	Height: 1080
	Fit: Contain

	Visuals:
		- Picture:
			Rect: [0,0,1920,1080]
			Image: ./dmdframe.png

		- DMD:
			Rect: [60,542,1800,450]
			Style: Auto
			Size: [128, 32]
