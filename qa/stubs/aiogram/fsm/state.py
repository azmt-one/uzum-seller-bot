class State:
    def __set_name__(self, owner, name):
        self.state = f"{owner.__name__}:{name}"


class StatesGroup:
    pass
