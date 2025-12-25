class Course:
    LINEBREAK = "-" * 50
    def __init__(self, code=None, value=None, name=None, description=None, prerequisites=None, exclusions=None):
        self.code = code
        self.value = value
        self.name = name
        self.description = description
        self.prerequisites = prerequisites
        self.exclusions = exclusions
    def __str__(self):
        return f"Name: {self.name}\nCode: {self.code}\nValue: {self.value}\nDescription: {self.description}\nPrerequisites: {self.prerequisites}\nExclusions: {self.exclusions}\n{self.LINEBREAK}"