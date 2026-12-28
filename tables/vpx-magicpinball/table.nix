# Magic Pinball: the DMD inside the frame picture dmdframe.png, which lies beside this file.
# VPX 10.9 (Nixie plugin). Rect is X, Y, width, height in pixels of the picture, from its top left corner.

- ScoreView
	Width: 1920
	Height: 1080
	Fit: Contain

	Visuals:
		- Picture:
			Rect: [0,0,1920,1080]
			Image: ./dmdframe.png

		- Screen:
			Rect: [450,621,1038,288]
			Style: LCD
			Size: [768, 192]
