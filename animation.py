from manim import *


class PremiereScene(Scene):
    def construct(self):
        circle = Circle()
        self.play(Create(circle))
        self.play(circle.animate.shift(RIGHT))
        self.play(circle.animate.set_fill(BLUE))
        self.play(circle.animate.scale(0.5))
