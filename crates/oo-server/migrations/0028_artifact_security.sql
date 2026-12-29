-- File-level sharing policy is independent of content revisions and space watermarks.
CREATE TABLE artifact_security (
    artifact_id TEXT PRIMARY KEY REFERENCES artifacts(id) ON DELETE CASCADE,
    version INTEGER NOT NULL CHECK (version > 0),
    allow_copy INTEGER NOT NULL CHECK (allow_copy IN (0,1)),
    allow_comments INTEGER NOT NULL CHECK (allow_comments IN (0,1)),
    watermark INTEGER NOT NULL CHECK (watermark IN (0,1)),
    caption TEXT NOT NULL,
    opacity INTEGER NOT NULL CHECK (opacity BETWEEN 8 AND 35),
    font_size INTEGER NOT NULL CHECK (font_size BETWEEN 12 AND 26),
    angle INTEGER NOT NULL CHECK (angle IN (-45,-24,0)),
    color TEXT NOT NULL CHECK (color IN ('gray','blue','red'))
);
